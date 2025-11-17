<#
.SYNOPSIS
    Checks and updates the tenant authorization policy to allow or block viral or trial sign-ups (e.g., Copilot Studio).

.DESCRIPTION
    This script reads the current Microsoft 365 tenant authorization policy setting 
    that controls whether users can sign up for self-service or trial subscriptions 
    using their organizational accounts.

    It then asks whether you want to enable or disable this capability, 
    and updates the setting accordingly.

.REQUIREMENTS
    - Microsoft Graph PowerShell SDK installed
      Install-Module Microsoft.Graph -Scope CurrentUser
    - Global Administrator or Privileged Role Administrator role
    - Internet connectivity

.Testing link 
    - https://copilotstudio.microsoft.com/
#>

# --- Step 0: Ensure Microsoft.Graph module is available ---
# --- Step 0: Ensure Microsoft.Graph module is available ---
$requiredModules = @("Microsoft.Graph.Authentication", "Microsoft.Graph.Identity.SignIns")

Write-Host "`nChecking for required Microsoft Graph modules..." -ForegroundColor Cyan

foreach ($module in $requiredModules) {
    if (-not (Get-Module -ListAvailable -Name $module)) {
        Write-Host "$module not found. Installing now..." -ForegroundColor Yellow
        try {
            Install-Module $module -Scope CurrentUser -Force -ErrorAction Stop
            Write-Host "Successfully installed $module." -ForegroundColor Green
        } catch {
            Write-Host "Failed to install $module. Please check your internet connection or permissions." -ForegroundColor Red
            exit
        }
    } else {
        Write-Host "$module is already installed." -ForegroundColor Green
    }

    # Import only the specific module
    try {
        Import-Module $module -ErrorAction Stop
        Write-Host "$module imported successfully." -ForegroundColor Green
    } catch {
        Write-Host "Failed to import $module." -ForegroundColor Red
        exit
    }
}

# --- Step 1: Connect to Microsoft Graph ---
Write-Host "`nConnecting to Microsoft Graph..." -ForegroundColor Cyan
Connect-MgGraph -Scopes "Policy.ReadWrite.Authorization"

# --- Step 2: Retrieve the current policy ---
Write-Host "`nChecking current authorization policy settings..." -ForegroundColor Cyan
$currentPolicy = Get-MgPolicyAuthorizationPolicy

$currentStatus = $currentPolicy.AllowedToSignUpEmailBasedSubscriptions
Write-Host "`nCurrent setting:" -ForegroundColor Yellow
if ($currentStatus -eq $true) {
    Write-Host "Viral/trial sign-ups are currently ENABLED." -ForegroundColor Green
} else {
    Write-Host "Viral/trial sign-ups are currently DISABLED." -ForegroundColor Red
}

# --- Step 3: Ask user what they want to do ---
$action = Read-Host "`nDo you want to ENABLE or DISABLE viral/trial sign-ups? (Type 'enable' or 'disable')"

switch ($action.ToLower()) {
    'enable' {
        Write-Host "`nEnabling viral/trial sign-ups..." -ForegroundColor Yellow
        #Update-MgPolicyAuthorizationPolicy -AuthorizationPolicyId $currentPolicy.Id -AllowedToSignUpEmailBasedSubscriptions:$true
        Update-MgPolicyAuthorizationPolicy -Id "authorizationPolicy" -AllowedToSignUpEmailBasedSubscriptions:$True
    }
    'disable' {
        Write-Host "`nDisabling viral/trial sign-ups..." -ForegroundColor Yellow
        #Update-MgPolicyAuthorizationPolicy -AuthorizationPolicyId $currentPolicy.Id -AllowedToSignUpEmailBasedSubscriptions:$false
        Update-MgPolicyAuthorizationPolicy -Id "authorizationPolicy" -AllowedToSignUpEmailBasedSubscriptions:$false
    }
    default {
        Write-Host "`nInvalid input. No changes were made." -ForegroundColor Red
        return
    }
}

# --- Step 4: Verify the updated policy ---
Write-Host "`nVerifying updated policy setting..." -ForegroundColor Cyan
$updatedPolicy = Get-MgPolicyAuthorizationPolicy
$newStatus = $updatedPolicy.AllowedToSignUpEmailBasedSubscriptions

if ($newStatus -eq $true) {
    Write-Host "Viral/trial sign-ups are now ENABLED." -ForegroundColor Green
} else {
    Write-Host "Viral/trial sign-ups are now DISABLED." -ForegroundColor Red
}

# --- Step 5: Completion ---
Write-Host "`nOperation complete!" -ForegroundColor Cyan
