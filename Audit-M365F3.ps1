# 1. Connect to Microsoft Graph and Exchange Online
# Note: AuditLog.Read.All requires Entra ID P1/P2 for SignInActivity; if you lack P1/P2, remove 'AuditLog.Read.All' from Scopes.
Connect-MgGraph -Scopes "User.Read.All", "Organization.Read.All", "AuditLog.Read.All"
Connect-ExchangeOnline -ShowBanner:$false

Write-Host "Fetching Microsoft 365 F3 SKU details..." -ForegroundColor Cyan

# 2. Identify the Microsoft 365 F3 SKU ID (SPE_F1 is Microsoft's internal SKU Part Number for M365 F3)
$F3Sku = Get-MgSubscribedSku | Where-Object { $_.SkuPartNumber -eq "SPE_F1" }

if (-not $F3Sku) {
    Write-Warning "Microsoft 365 F3 SKU (SPE_F1) not found in tenant."
    return
}

# 3. Get all users assigned the F3 license
Write-Host "Retrieving users with Microsoft 365 F3 assigned..." -ForegroundColor Cyan
$Users = Get-MgUser -Filter "assignedLicenses/any(x:x/skuId eq $($F3Sku.SkuId))" -All `
    -Property Id, DisplayName, UserPrincipalName, AccountEnabled, Department, JobTitle, SignInActivity, CreatedDateTime

# 4. Fetch all Shared Mailboxes from Exchange Online for fast lookup
Write-Host "Checking Exchange Online for Shared Mailboxes..." -ForegroundColor Cyan
$SharedMailboxes = Get-ExoMailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited | Select-Object -ExpandProperty ExternalDirectoryObjectId

# Create a HashSet for fast O(1) lookup
$SharedMailboxSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$SharedMailboxes)

# 5. Process and compile audit data
$AuditResults = foreach ($User in $Users) {
    $IsShared = $SharedMailboxSet.Contains($User.Id)
    $LastSignIn = $User.SignInActivity.LastSignInDateTime
    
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
    } elseif ($DaysInactive -is [double] -and $DaysInactive -gt 90) {
        "REVIEW: Inactive > 90 Days"
    } else {
        "Keep"
    }

    [PSCustomObject]@{
        DisplayName       = $User.DisplayName
        UserPrincipalName = $User.UserPrincipalName
        AccountEnabled    = $User.AccountEnabled
        IsSharedMailbox   = $IsShared
        LastSignIn        = $LastSignIn
        DaysInactive      = $DaysInactive
        Department        = $User.Department
        JobTitle          = $User.JobTitle
        RecommendedAction = $Action
    }
}

# 6. Output Summary to Console
$TotalF3 = $AuditResults.Count
$DisabledCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $false }).Count
$SharedCount = ($AuditResults | Where-Object { $_.IsSharedMailbox -eq $true }).Count
$Inactive90Count = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.IsSharedMailbox -eq $false -and $_.DaysInactive -is [double] -and $_.DaysInactive -gt 90 }).Count

Write-Host "`n--- MICROSOFT 365 F3 AUDIT SUMMARY ---" -ForegroundColor Green
Write-Host "Total F3 Licenses Assigned : $TotalF3"
Write-Host "Disabled User Accounts     : $DisabledCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Shared Mailboxes           : $SharedCount (Immediate Reclaim if < 50GB)" -ForegroundColor Yellow
Write-Host "Active but Inactive >90d   : $Inactive90Count (Review with HR)" -ForegroundColor Cyan

# 7. Export detailed report to CSV
$ExportPath = ".\M365_F3_Audit_$(Get-Date -Format 'yyyyMMdd').csv"
$AuditResults | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nFull report exported to: $ExportPath" -ForegroundColor Green

# Clean up sessions
Disconnect-ExchangeOnline -Confirm:$false
Disconnect-MgGraph
