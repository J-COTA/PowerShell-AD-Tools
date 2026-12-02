# 1. Connect to Microsoft Graph
Connect-MgGraph -Scopes "User.Read.All", "Organization.Read.All", "AuditLog.Read.All"

Write-Host "Fetching Visio Plan 2 (VISIOCLIENT) SKU details..." -ForegroundColor Cyan

# 2. Identify the Visio Plan 2 SKU ID (VISIOCLIENT)
$VisioSku = Get-MgSubscribedSku | Where-Object { $_.SkuPartNumber -eq "VISIOCLIENT" }

if (-not $VisioSku) {
    Write-Warning "Visio Plan 2 SKU (VISIOCLIENT) not found in tenant."
    return
}

# 3. Get all users assigned the Visio Plan 2 license
Write-Host "Retrieving users with Visio Plan 2 assigned..." -ForegroundColor Cyan
$Users = Get-MgUser -Filter "assignedLicenses/any(x:x/skuId eq $($VisioSku.SkuId))" -All `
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
        "Keep (Confirm desktop app usage)"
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
$TotalVisio = $AuditResults.Count
$DisabledCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $false }).Count
$Inactive60Count = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.DaysInactive -is [double] -and $_.DaysInactive -gt 60 }).Count

Write-Host "`n--- VISIO PLAN 2 (VISIOCLIENT) AUDIT SUMMARY ---" -ForegroundColor Green
Write-Host "Total Visio Licenses Assigned : $TotalVisio"
Write-Host "Disabled User Accounts        : $DisabledCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Active but Inactive >60d      : $Inactive60Count (Review Usage)" -ForegroundColor Cyan

# 6. Export detailed report to CSV
$ExportPath = ".\Visio_Client_Audit_$(Get-Date -Format 'yyyyMMdd').csv"
$AuditResults | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nFull report exported to: $ExportPath" -ForegroundColor Green

# Clean up session
Disconnect-MgGraph
