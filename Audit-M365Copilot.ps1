# 1. Connect to Microsoft Graph (Exchange Online not required for Copilot)
Connect-MgGraph -Scopes "User.Read.All", "Organization.Read.All", "AuditLog.Read.All"

Write-Host "Fetching Microsoft 365 Copilot SKU details..." -ForegroundColor Cyan

# 2. Identify the Microsoft 365 Copilot SKU ID
$AllSkus = Get-MgSubscribedSku
$CopilotSku = $AllSkus | Where-Object { $_.SkuPartNumber -eq "Microsoft_365_Copilot" }

if (-not $CopilotSku) {
    Write-Warning "Microsoft 365 Copilot SKU (Microsoft_365_Copilot) not found in tenant."
    return
}

# Grab eligible base license SKU IDs in your tenant (M365 E3 and M365 F3)
$EligibleBaseSkuIds = ($AllSkus | Where-Object { $_.SkuPartNumber -in @("SPE_E3", "SPE_F1") }).SkuId

# 3. Get all users assigned the Copilot license
Write-Host "Retrieving users with Microsoft 365 Copilot assigned..." -ForegroundColor Cyan
$Users = Get-MgUser -Filter "assignedLicenses/any(x:x/skuId eq $($CopilotSku.SkuId))" -All `
    -Property Id, DisplayName, UserPrincipalName, AccountEnabled, Department, JobTitle, SignInActivity, AssignedLicenses

# 4. Process and compile audit data
$AuditResults = foreach ($User in $Users) {
    $LastSignIn = $User.SignInActivity.LastSignInDateTime
    
    # Verify user holds an eligible base license (E3 or F3)
    $HasBaseLicense = $false
    foreach ($License in $User.AssignedLicenses) {
        if ($EligibleBaseSkuIds -contains $License.SkuId) {
            $HasBaseLicense = $true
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
    } elseif (-not $HasBaseLicense) {
        "RECLAIM: Missing Eligible Base License (Needs E3/F3)"
    } elseif ($DaysInactive -is [double] -and $DaysInactive -gt 30) {
        "REVIEW: Inactive > 30 Days"
    } else {
        "Keep"
    }

    [PSCustomObject]@{
        DisplayName         = $User.DisplayName
        UserPrincipalName   = $User.UserPrincipalName
        AccountEnabled      = $User.AccountEnabled
        HasBaseLicense      = $HasBaseLicense
        LastSignIn          = $LastSignIn
        DaysInactive        = $DaysInactive
        Department          = $User.Department
        JobTitle            = $User.JobTitle
        RecommendedAction   = $Action
    }
}

# 5. Output Summary to Console
$TotalCopilot = $AuditResults.Count
$DisabledCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $false }).Count
$NoBaseCount = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and -not $_.HasBaseLicense }).Count
$Inactive30Count = ($AuditResults | Where-Object { $_.AccountEnabled -eq $true -and $_.HasBaseLicense -and $_.DaysInactive -is [double] -and $_.DaysInactive -gt 30 }).Count

Write-Host "`n--- MICROSOFT 365 COPILOT AUDIT SUMMARY ---" -ForegroundColor Green
Write-Host "Total Copilot Licenses Assigned : $TotalCopilot"
Write-Host "Disabled User Accounts          : $DisabledCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Missing Base License (E3/F3)    : $NoBaseCount (Immediate Reclaim)" -ForegroundColor Yellow
Write-Host "Active but Inactive >30d        : $Inactive30Count (Review Adoption)" -ForegroundColor Cyan

# 6. Export detailed report to CSV
$ExportPath = ".\M365_Copilot_Audit_$(Get-Date -Format 'yyyyMMdd').csv"
$AuditResults | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nFull report exported to: $ExportPath" -ForegroundColor Green

# Clean up session
Disconnect-MgGraph
