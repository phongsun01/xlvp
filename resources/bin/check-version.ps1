# check-version.ps1
# Script checking officecli version compared to GitHub releases.

$localBin = Join-Path $PSScriptRoot "officecli.exe"
if (-not (Test-Path $localBin)) {
    $localBin = Get-Command officecli -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source
}

if (-not $localBin) {
    Write-Warning "Officecli.exe not found in resources/bin or system PATH."
    exit 1
}

try {
    $localVersionRaw = & $localBin --version
    if ($localVersionRaw -match '(\d+\.\d+\.\d+)') {
        $localVersion = $Matches[1]
    } else {
        $localVersion = $localVersionRaw.Trim()
    }
    Write-Host "Local version: $localVersion"
} catch {
    Write-Warning "Could not get local version: $_"
    exit 1
}

$repo = "iOfficeAI/OfficeCLI"
$apiUrl = "https://api.github.com/repos/$repo/releases/latest"

Write-Host "Checking latest version on GitHub ($repo)..."
try {
    $response = Invoke-RestMethod -Uri $apiUrl -TimeoutSec 5 -ErrorAction Stop
    $latestVersionRaw = $response.tag_name
    if ($latestVersionRaw -match 'v?(\d+\.\d+\.\d+)') {
        $latestVersion = $Matches[1]
    } else {
        $latestVersion = $latestVersionRaw
    }

    Write-Host "Latest version on GitHub: $latestVersion"

    if ($localVersion -ne $latestVersion) {
        Write-Warning "WARNING: Local version ($localVersion) differs from latest GitHub version ($latestVersion)."
        Write-Warning "Please update resources/bin/officecli.exe and references/schemas accordingly to prevent schema drift."
    } else {
        Write-Host "Local version is up to date." -ForegroundColor Green
    }
} catch {
    Write-Warning "Could not connect to GitHub API: $_"
}
