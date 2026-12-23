$ErrorActionPreference = 'Stop'
$version = '3.10.0'
# Retry setup only: never retry report sending or weaken certificate validation.
for ($attempt = 1; $attempt -le 5; $attempt++) {
    try {
        if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement |
            Where-Object Version -EQ ([version]$version))) {
            if (-not (Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue)) {
                Register-PSRepository -Default -ErrorAction Stop
            }
            $gallery = Get-PSRepository -Name PSGallery -ErrorAction Stop
            if ($gallery.SourceLocation.TrimEnd('/') -ne 'https://www.powershellgallery.com/api/v2') {
                throw 'PSGallery does not point to the official PowerShell Gallery.'
            }
            Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction Stop
            Install-Module ExchangeOnlineManagement -RequiredVersion $version -Repository PSGallery -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        }
        Import-Module ExchangeOnlineManagement -RequiredVersion $version -ErrorAction Stop
        Get-Command Connect-ExchangeOnline -ErrorAction Stop | Out-Null
        Write-Host "Verified ExchangeOnlineManagement $version."
        break
    } catch {
        if ($attempt -eq 5) { throw }
        Write-Warning "Exchange module setup attempt $attempt failed: $_. Retrying setup only."
        Start-Sleep -Seconds (15 * $attempt)
    }
}
