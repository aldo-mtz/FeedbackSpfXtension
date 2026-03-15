# CleanDeployAppCatalog.ps1
#
# Use this script when switching from the old "react-application-injectcss.sppkg"
# to the new "sovereignsp-stickynote-uat.sppkg".
# It removes both packages from the App Catalog (and recycle bin), then
# uploads and deploys the new package fresh to avoid component-ID conflicts.
#
# Prerequisites: PnP.PowerShell module installed
#   Install-Module PnP.PowerShell -Scope CurrentUser

$tenantUrl    = "https://<your-tenant>.sharepoint.com"
$appCatalogUrl = "https://<your-tenant>.sharepoint.com/sites/<your-appcatalog>"
$clientId     = "<your-entra-id-app-client-id>"
$sppkgPath    = "$PSScriptRoot\..\sharepoint\solution\sovereignsp-stickynote-uat.sppkg"

# ── Connect to App Catalog ────────────────────────────────────────────────────
Connect-PnPOnline $appCatalogUrl -Interactive -ClientId $clientId

# ── Remove old package (original filename) if still present ──────────────────
$oldApp = Get-PnPApp -Scope Tenant | Where-Object { $_.Title -like "*react-application-injectcss*" -or $_.Title -like "*InjectCss*" }
if ($oldApp) {
    Write-Host "Retracting old package: $($oldApp.Title)"
    $oldApp | ForEach-Object { Unpublish-PnPApp -Identity $_.Id -Scope Tenant -ErrorAction SilentlyContinue }
    $oldApp | ForEach-Object { Remove-PnPApp -Identity $_.Id -Scope Tenant -Force -ErrorAction SilentlyContinue }
    Write-Host "Old package removed."
} else {
    Write-Host "Old package not found, skipping."
}

# ── Remove new package if already present (start fresh) ──────────────────────
$existingApp = Get-PnPApp -Scope Tenant | Where-Object { $_.Title -like "*SovereignSp*" -or $_.Title -like "*sovereignsp*" -or $_.Title -like "*Feedback*" }
if ($existingApp) {
    Write-Host "Removing existing new package: $($existingApp.Title)"
    $existingApp | ForEach-Object { Unpublish-PnPApp -Identity $_.Id -Scope Tenant -ErrorAction SilentlyContinue }
    $existingApp | ForEach-Object { Remove-PnPApp -Identity $_.Id -Scope Tenant -Force -ErrorAction SilentlyContinue }
    Write-Host "Existing package removed."
}

# ── Empty App Catalog recycle bin ─────────────────────────────────────────────
Write-Host "Clearing App Catalog recycle bin..."
Clear-PnPRecycleBinItem -Force -ErrorAction SilentlyContinue

# ── Wait briefly for propagation ─────────────────────────────────────────────
Write-Host "Waiting 10 seconds for App Catalog to settle..."
Start-Sleep -Seconds 10

# ── Upload and deploy new package ────────────────────────────────────────────
Write-Host "Deploying $sppkgPath..."
Add-PnPApp -Path $sppkgPath -Scope Tenant -Publish -SkipFeatureDeployment -Overwrite
Write-Host "Done! sovereignsp-stickynote-uat.sppkg deployed successfully."
Write-Host ""
Write-Host "Next: go to the target site > Site Contents > Add an app > install StickyNote UAT."
