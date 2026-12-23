$ErrorActionPreference = 'Stop'
# Exact version also appears in the workflow cache key/path. Update together.
$version = '3.3.0'
for ($attempt = 1; $attempt -le 5; $attempt++) {
    try {
        if (-not (Get-Module -ListAvailable -Name PnP.PowerShell |
            Where-Object Version -EQ ([version]$version))) {
            if (-not (Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue)) {
                Register-PSRepository -Default -ErrorAction Stop
            }
            $gallery = Get-PSRepository -Name PSGallery -ErrorAction Stop
            if ($gallery.SourceLocation.TrimEnd('/') -ne 'https://www.powershellgallery.com/api/v2') {
                throw 'PSGallery does not point to the official PowerShell Gallery.'
            }
            Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction Stop
            Install-Module PnP.PowerShell -RequiredVersion $version -Repository PSGallery -Scope CurrentUser -Force -ErrorAction Stop
        }
        Import-Module PnP.PowerShell -RequiredVersion $version -ErrorAction Stop
        Get-Command Connect-PnPOnline, Get-PnPListItem, Add-PnPListItem -ErrorAction Stop | Out-Null
        Write-Host "Verified PnP.PowerShell $version."
        break
    } catch {
        if ($attempt -eq 5) { throw }
        Write-Warning "PnP setup attempt $attempt failed: $_. Retrying setup only."
        Start-Sleep -Seconds (15 * $attempt)
    }
}
