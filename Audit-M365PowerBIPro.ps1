# 1. Connect to Microsoft Graph
Connect-MgGraph -Scopes "User.Read.All", "Organization.Read.All", "AuditLog.Read.All"

Write-Host "Fetching Power BI Pro (POWER_BI_PRO) SKU details..." -ForegroundColor Cyan

# 2. Identify the Power BI Pro SKU ID (POWER_BI_PRO)
$PbiProSku = Get-MgSubscribedSku | Where-Object { $_.SkuPartNumber -eq "POWER_BI_PRO" }

if (-not $PbiProSku) {
    Write-Warning "Power BI Pro SKU (POWER_BI_PRO) not found in tenant."
    return
}

# 3. Get all users assigned the Power BI Pro license
Write-Host "Retrieving users with Power BI Pro assigned..." -ForegroundColor Cyan
$Users = Get-MgUser -Filter "assignedLicenses/any(x:x/skuId eq $($PbiProSku.SkuId))" -All `
    -Property Id, DisplayName, UserPrincipalName, AccountEnabled, Department, JobTitle, SignInActivity

# 4. Process and compile audit data
$AuditResults = foreach ($User in $Users) {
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
    } elseif ($DaysInactive -is [double] -and $DaysInactive -gt 60) {
        "REVIEW: Inactive > 60 Days"
    } else {
        "Keep"
    }

    [PSCustomObject]@{
        DisplayName       = $User.DisplayName
        UserPrincipalName = $User.UserPrincipalName
        AccountEnabled    = $User.AccountEnabled
        LastSignIn        = $LastSignIn
        DaysInactive      = $DaysInactive
        Department        = $User.Department
        JobTitle          = $User.JobTitle
        RecommendedAction = $Action
    }
}

# 5. Output Summary to Console
$TotalPbiPro = $AuditResults.Count
$DisabledCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $false }).Count
$Inactive60Count = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.DaysInactive -is [double] -and $_.DaysInactive -gt 60 }).Count

Write-Host "`n--- POWER BI PRO AUDIT SUMMARY ---" -ForegroundColor Green
Write-Host "Total Power BI Pro Licenses Assigned : $TotalPbiPro"
Write-Host "Disabled User Accounts               : $DisabledCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Active but Inactive >60d             : $Inactive60Count (Review Usage)" -ForegroundColor Cyan

# 6. Export detailed report to CSV
$ExportPath = ".\PowerBI_Pro_Audit_$(Get-Date -Format 'yyyyMMdd').csv"
$AuditResults | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nFull report exported to: $ExportPath" -ForegroundColor Green

# Clean up session
Disconnect-MgGraph
