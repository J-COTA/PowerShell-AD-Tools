# 1. Connect to Microsoft Graph and Exchange Online
Connect-MgGraph -Scopes "User.Read.All", "Organization.Read.All", "AuditLog.Read.All", "Reports.Read.All"
Connect-ExchangeOnline -ShowBanner:$false

Write-Host "Fetching SKU details..." -ForegroundColor Cyan

# 2. Identify Microsoft 365 E3 SKU ID (SPE_E3) and overlapping SKUs
$AllSkus = Get-MgSubscribedSku
$E3Sku = $AllSkus | Where-Object { $_.SkuPartNumber -eq "SPE_E3" }
$F3Sku = $AllSkus | Where-Object { $_.SkuPartNumber -eq "SPE_F1" }
$ExoP1Sku = $AllSkus | Where-Object { $_.SkuPartNumber -eq "EXCHANGESTANDARD" }
$ExoP2Sku = $AllSkus | Where-Object { $_.SkuPartNumber -eq "EXCHANGEENTERPRISE" }
$AppsBizSku = $AllSkus | Where-Object { $_.SkuPartNumber -eq "O365_BUSINESS" }

if (-not $E3Sku) {
    Write-Warning "Microsoft 365 E3 SKU (SPE_E3) not found in tenant."
    return
}

# 3. Get all users assigned the E3 license
Write-Host "Retrieving users with Microsoft 365 E3 assigned..." -ForegroundColor Cyan
$Users = Get-MgUser -Filter "assignedLicenses/any(x:x/skuId eq $($E3Sku.SkuId))" -All `
    -Property Id, DisplayName, UserPrincipalName, AccountEnabled, Department, JobTitle, SignInActivity, AssignedLicenses

# 4. Fetch all Shared Mailboxes from Exchange Online
Write-Host "Checking Exchange Online for Shared Mailboxes..." -ForegroundColor Cyan
$SharedMailboxes = Get-ExoMailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited | Select-Object -ExpandProperty ExternalDirectoryObjectId
$SharedMailboxSet = [System.Collections.Generic.HashSet[string]]::new([string]$SharedMailboxes)

# 5. Fetch M365 Office Activation report to see who actually uses Desktop Office Apps
Write-Host "Fetching Microsoft 365 Apps activation data..." -ForegroundColor Cyan
$TempActivationFile = ".\temp_activations.csv"
Get-MgReportOffice365ActivationUserDetail -Period "D90" -OutFile $TempActivationFile
$ActivationData = Import-Csv $TempActivationFile
Remove-Item $TempActivationFile -Force

# Map UPN to Desktop App activation status
$DesktopAppUsers = @{}
foreach ($Row in $ActivationData) {
    $HasDesktop = ($Row.'Windows' -gt 0 -or $Row.'Mac' -gt 0)
    $DesktopAppUsers[$Row.'User Principal Name'] = $HasDesktop
}

# 6. Process and compile audit data
$AuditResults = foreach ($User in $Users) {
    $IsShared = $SharedMailboxSet.Contains($User.Id)
    $LastSignIn = $User.SignInActivity.LastSignInDateTime
    $UserSkuIds = $User.AssignedLicenses.SkuId

    # Check for redundant licenses alongside E3
    $Overlaps = @()
    if ($F3Sku -and ($UserSkuIds -contains $F3Sku.SkuId)) { $Overlaps += "M365 F3" }
    if ($ExoP1Sku -and ($UserSkuIds -contains $ExoP1Sku.SkuId)) { $Overlaps += "Exchange Online P1" }
    if ($ExoP2Sku -and ($UserSkuIds -contains $ExoP2Sku.SkuId)) { $Overlaps += "Exchange Online P2" }
    if ($AppsBizSku -and ($UserSkuIds -contains $AppsBizSku.SkuId)) { $Overlaps += "M365 Apps for Business" }
    $OverlapString = if ($Overlaps.Count -gt 0) { $Overlaps -join ", " } else { "None" }

    # Check if user has activated Desktop Office apps
    $UsesDesktopApps = if ($DesktopAppUsers.ContainsKey($User.UserPrincipalName)) {
        $DesktopAppUsers[$User.UserPrincipalName]
    } else {
        $false
    }

    # Calculate days inactive
    $DaysInactive = if ($LastSignIn) {
        [math]::Round(((Get-Date) - [datetime]$LastSignIn).TotalDays)
    } else {
        "Never / No Data"
    }

    # Determine recommended action
    $Action = if (-not $User.AccountEnabled) {
        "RECLAIM: Account Disabled"
    } elseif ($IsShared) {
        "RECLAIM: Shared Mailbox (Check if < 50GB)"
    } elseif ($OverlapString -ne "None") {
        "CLEANUP: Remove redundant license ($OverlapString)"
    } elseif ($DaysInactive -is [double] -and $DaysInactive -gt 90) {
        "REVIEW: Inactive > 90 Days"
    } elseif (-not $UsesDesktopApps) {
        "DOWNGRADE CANDIDATE: No Desktop Office Apps activated (Consider F3)"
    } else {
        "Keep"
    }

    [PSCustomObject]@{
        DisplayName       = $User.DisplayName
        UserPrincipalName = $User.UserPrincipalName
        AccountEnabled    = $User.AccountEnabled
        IsSharedMailbox   = $IsShared
        OverlappingSKUs   = $OverlapString
        UsesDesktopApps   = $UsesDesktopApps
        LastSignIn        = $LastSignIn
        DaysInactive      = $DaysInactive
        Department        = $User.Department
        JobTitle          = $User.JobTitle
        RecommendedAction = $Action
    }
}

# 7. Output Summary to Console
$TotalE3 = $AuditResults.Count
$DisabledCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $false }).Count
$SharedCount = ($AuditResults | Where-Object { $_.IsSharedMailbox -eq $true }).Count
$OverlapCount = ($AuditResults | Where-Object { $_.OverlappingSKUs -ne "None" }).Count
$Inactive90Count = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.IsSharedMailbox -eq $false -and $_.DaysInactive -is [double] -and $_.DaysInactive -gt 90 }).Count
$DowngradeCount = ($AuditResults | Where-Object { $_.RecommendedAction -like "DOWNGRADE CANDIDATE*" }).Count

Write-Host "`n--- MICROSOFT 365 E3 AUDIT SUMMARY ---" -ForegroundColor Green
Write-Host "Total E3 Licenses Assigned : $TotalE3"
Write-Host "Disabled User Accounts     : $DisabledCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Shared Mailboxes           : $SharedCount (Immediate Reclaim if < 50GB)" -ForegroundColor Yellow
Write-Host "Redundant/Overlapping SKUs : $OverlapCount (Strip duplicate add-ons)" -ForegroundColor Yellow
Write-Host "Active but Inactive >90d   : $Inactive90Count (Review with HR)" -ForegroundColor Cyan
Write-Host "No Desktop App Activations : $DowngradeCount (Potential E3 -> F3 Downgrade)" -ForegroundColor Cyan

# 8. Export detailed report to current directory
$ExportPath = ".\M365_E3_Audit_$(Get-Date -Format 'yyyyMMdd').csv"
$AuditResults | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nFull report exported to: $ExportPath" -ForegroundColor Green

# Clean up sessions
Disconnect-ExchangeOnline -Confirm:$false
Disconnect-MgGraph
