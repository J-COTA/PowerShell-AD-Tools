# 1. Connect to Microsoft Graph and Exchange Online
Connect-MgGraph -Scopes "User.Read.All", "Organization.Read.All", "AuditLog.Read.All"
Connect-ExchangeOnline -UserPrincipalName "user.name@domain.com" -ShowBanner:$false

Write-Host "Fetching Exchange Online Plan 1 (EXCHANGESTANDARD) SKU details..." -ForegroundColor Cyan

# 2. Identify the Exchange Online Plan 1 SKU ID (EXCHANGESTANDARD)
$AllSkus = Get-MgSubscribedSku
$ExoP1Sku = $AllSkus | Where-Object { $_.SkuPartNumber -eq "EXCHANGESTANDARD" }

if (-not $ExoP1Sku) {
    Write-Warning "Exchange Online Plan 1 SKU (EXCHANGESTANDARD) not found in tenant."
    return
}

# Grab E3 and F3 SKU IDs to detect redundant license assignments
$RedundantSkuIds = ($AllSkus | Where-Object { $_.SkuPartNumber -in @("SPE_E3", "SPE_F1") }).SkuId

# 3. Get all users assigned the Exchange Plan 1 license
Write-Host "Retrieving users with Exchange Online Plan 1 assigned..." -ForegroundColor Cyan
$Users = Get-MgUser -Filter "assignedLicenses/any(x:x/skuId eq $($ExoP1Sku.SkuId))" -All `
    -Property Id, DisplayName, UserPrincipalName, AccountEnabled, Department, JobTitle, SignInActivity, AssignedLicenses

# 4. Fetch all Shared Mailboxes from Exchange Online for fast lookup
Write-Host "Checking Exchange Online for Shared Mailboxes..." -ForegroundColor Cyan
$SharedMailboxes = Get-ExoMailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited | Select-Object -ExpandProperty ExternalDirectoryObjectId
$SharedMailboxSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$SharedMailboxes)

# 5. Process and compile audit data
$AuditResults = foreach ($User in $Users) {
    $IsShared = $SharedMailboxSet.Contains($User.Id)
    $LastSignIn = $User.SignInActivity.LastSignInDateTime
    
    # Check if user also holds E3 or F3
    $HasRedundantLicense = $false
    foreach ($License in $User.AssignedLicenses) {
        if ($RedundantSkuIds -contains $License.SkuId) {
            $HasRedundantLicense = $true
            break
        }
    }

    # Calculate days since last sign-in
    $DaysInactive = if ($LastSignIn) {
        [math]::Round(((Get-Date) - [datetime]$LastSignIn).TotalDays)
    } else {
        "Never / No Data"
    }

    # Determine recommended action
    $Action = if (-not $User.AccountEnabled) {
        "RECLAIM: Account Disabled"
    } elseif ($IsShared) {
        "RECLAIM: Shared Mailbox (No license needed < 50GB)"
    } elseif ($HasRedundantLicense) {
        "RECLAIM: Redundant (Already has M365 E3/F3)"
    } elseif ($DaysInactive -is [double] -and $DaysInactive -gt 90) {
        "REVIEW: Inactive > 90 Days"
    } else {
        "Keep"
    }

    [PSCustomObject]@{
        DisplayName         = $User.DisplayName
        UserPrincipalName   = $User.UserPrincipalName
        AccountEnabled      = $User.AccountEnabled
        IsSharedMailbox     = $IsShared
        HasRedundantM365    = $HasRedundantLicense
        LastSignIn          = $LastSignIn
        DaysInactive        = $DaysInactive
        Department          = $User.Department
        JobTitle            = $User.JobTitle
        RecommendedAction   = $Action
    }
}

# 6. Output Summary to Console
$TotalExoP1 = $AuditResults.Count
$DisabledCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $false }).Count
$SharedCount = ($AuditResults | Where-Object { $_.IsSharedMailbox -eq $true }).Count
$RedundantCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.HasRedundantM365 -eq $true }).Count
$Inactive90Count = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.IsSharedMailbox -eq $false -and -not $_.HasRedundantM365 -and $_.DaysInactive -is [double] -and $_.DaysInactive -gt 90 }).Count

Write-Host "`n--- EXCHANGE ONLINE PLAN 1 AUDIT SUMMARY ---" -ForegroundColor Green
Write-Host "Total EXO P1 Licenses Assigned : $TotalExoP1"
Write-Host "Disabled User Accounts         : $DisabledCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Shared Mailboxes               : $SharedCount (Immediate Reclaim if < 50GB)" -ForegroundColor Yellow
Write-Host "Redundant (Has E3/F3)          : $RedundantCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Active but Inactive >90d       : $Inactive90Count (Review with HR)" -ForegroundColor Cyan

# 7. Export detailed report to CSV
$ExportPath = ".\EXO_P1_Audit_$(Get-Date -Format 'yyyyMMdd').csv"
$AuditResults | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nFull report exported to: $ExportPath" -ForegroundColor Green

# Clean up sessions
Disconnect-ExchangeOnline -Confirm:$false
Disconnect-MgGraph
