# 1. Connect to Microsoft Graph and Exchange Online
Connect-MgGraph -Scopes "User.Read.All", "Organization.Read.All", "AuditLog.Read.All"
Connect-ExchangeOnline -UserPrincipalName "your.name@domain.com" -ShowBanner:$false

Write-Host "Fetching Exchange Online Plan 2 (EXCHANGEENTERPRISE) SKU details..." -ForegroundColor Cyan

# 2. Identify the Exchange Online Plan 2 SKU ID (EXCHANGEENTERPRISE)
$AllSkus = Get-MgSubscribedSku
$ExoP2Sku = $AllSkus | Where-Object { $_.SkuPartNumber -eq "EXCHANGEENTERPRISE" }

if (-not $ExoP2Sku) {
    Write-Warning "Exchange Online Plan 2 SKU (EXCHANGEENTERPRISE) not found in tenant."
    return
}

# Grab E3 SKU ID to detect redundant license assignments (E3 already includes EXO P2)
$E3SkuId = ($AllSkus | Where-Object { $_.SkuPartNumber -eq "SPE_E3" }).SkuId

# 3. Get all users assigned the Exchange Plan 2 license
Write-Host "Retrieving users with Exchange Online Plan 2 assigned..." -ForegroundColor Cyan
$Users = Get-MgUser -Filter "assignedLicenses/any(x:x/skuId eq $($ExoP2Sku.SkuId))" -All `
    -Property Id, DisplayName, UserPrincipalName, AccountEnabled, Department, JobTitle, SignInActivity, AssignedLicenses

# 4. Fetch all Shared Mailboxes from Exchange Online for fast lookup
Write-Host "Checking Exchange Online for Shared Mailboxes..." -ForegroundColor Cyan
$SharedMailboxes = Get-ExoMailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited | Select-Object -ExpandProperty ExternalDirectoryObjectId
$SharedMailboxSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$SharedMailboxes)

# 5. Process and compile audit data
$AuditResults = foreach ($User in $Users) {
    $IsShared = $SharedMailboxSet.Contains($User.Id)
    $LastSignIn = $User.SignInActivity.LastSignInDateTime
    
    # Check if user also holds M365 E3
    $HasE3 = $false
    foreach ($License in $User.AssignedLicenses) {
        if ($E3SkuId -and $License.SkuId -eq $E3SkuId) {
            $HasE3 = $true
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
        "REVIEW: Shared Mailbox (Reclaim if < 50GB & no Archive)"
    } elseif ($HasE3) {
        "RECLAIM: Redundant (Already has M365 E3)"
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
        HasRedundantE3      = $HasE3
        LastSignIn          = $LastSignIn
        DaysInactive        = $DaysInactive
        Department          = $User.Department
        JobTitle            = $User.JobTitle
        RecommendedAction   = $Action
    }
}

# 6. Output Summary to Console
$TotalExoP2 = $AuditResults.Count
$DisabledCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $false }).Count
$SharedCount = ($AuditResults | Where-Object { $_.IsSharedMailbox -eq $true }).Count
$RedundantCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.HasRedundantE3 -eq $true }).Count
$Inactive90Count = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.IsSharedMailbox -eq $false -and -not $_.HasRedundantE3 -and $_.DaysInactive -is [double] -and $_.DaysInactive -gt 90 }).Count

Write-Host "`n--- EXCHANGE ONLINE PLAN 2 AUDIT SUMMARY ---" -ForegroundColor Green
Write-Host "Total EXO P2 Licenses Assigned : $TotalExoP2"
Write-Host "Disabled User Accounts         : $DisabledCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Shared Mailboxes               : $SharedCount (Review size/archive)" -ForegroundColor Yellow
Write-Host "Redundant (Has M365 E3)        : $RedundantCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Active but Inactive >90d       : $Inactive90Count (Review with HR)" -ForegroundColor Cyan

# 7. Export detailed report to CSV
$ExportPath = ".\EXO_P2_Audit_$(Get-Date -Format 'yyyyMMdd').csv"
$AuditResults | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nFull report exported to: $ExportPath" -ForegroundColor Green

# Clean up sessions
Disconnect-ExchangeOnline -Confirm:$false
Disconnect-MgGraph
