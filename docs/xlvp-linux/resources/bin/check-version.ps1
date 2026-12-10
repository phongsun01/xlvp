# check-version.ps1
# Script to check officecli version compared to GitHub releases, with optional update support.

param(
    [switch]$Update
)

$localBin = Join-Path $PSScriptRoot "officecli.exe"
if (-not (Test-Path $localBin)) {
    $localBin = Get-Command officecli -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source
}

if (-not $localBin) {
    if (-not $Update) {
        Write-Warning "Officecli.exe not found in resources/bin or system PATH."
        exit 1
    } else {
        $localBin = Join-Path $PSScriptRoot "officecli.exe"
    }
}

$localVersion = "Unknown"
if (Test-Path $localBin) {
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
    }
}

$repo = "iOfficeAI/OfficeCLI"
$apiUrl = "https://api.github.com/repos/$repo/releases/latest"

Write-Host "Checking latest version on GitHub ($repo)..."
try {
    $response = Invoke-RestMethod -Uri $apiUrl -TimeoutSec 10 -ErrorAction Stop
    $latestVersionRaw = $response.tag_name
    if ($latestVersionRaw -match 'v?(\d+\.\d+\.\d+)') {
        $latestVersion = $Matches[1]
    } else {
        $latestVersion = $latestVersionRaw
    }

    Write-Host "Latest version on GitHub: $latestVersion"

    if ($localVersion -ne $latestVersion) {
        Write-Warning "WARNING: Local version ($localVersion) differs from latest GitHub version ($latestVersion)."
        
        if ($Update) {
            Write-Host "Proceeding with update..." -ForegroundColor Cyan
        } else {
            Write-Host "Tip: Run this script with '-Update' parameter to automatically update binary and schemas." -ForegroundColor Yellow
        }
    } else {
        Write-Host "Local version is up to date." -ForegroundColor Green
        if ($Update) {
            Write-Host "No update needed."
            exit 0
        }
    }

    if ($Update) {
        # Find the win-x64 asset
        $asset = $response.assets | Where-Object { $_.name -eq "officecli-win-x64.exe" }
        if (-not $asset) {
            Write-Warning "Could not find officecli-win-x64.exe asset on GitHub."
            exit 1
        }

        $downloadUrl = $asset.browser_download_url
        $destPath = Join-Path $PSScriptRoot "officecli.exe"

        Write-Host "Downloading $downloadUrl to $destPath ..."
        Invoke-WebRequest -Uri $downloadUrl -OutFile $destPath -TimeoutSec 30 -ErrorAction Stop
        Write-Host "Download complete!" -ForegroundColor Green

        $newVersion = & $destPath --version
        Write-Host "Updated local version: $newVersion"

        # Update schemas
        $schemasRoot = Join-Path $PSScriptRoot "..\..\references\schemas"
        if (Test-Path $schemasRoot) {
            Write-Host "Updating schema files in $schemasRoot ..."
            $formats = @("docx", "xlsx", "pptx")
            foreach ($format in $formats) {
                $formatDir = Join-Path $schemasRoot $format
                if (Test-Path $formatDir) {
                    $files = Get-ChildItem -Path $formatDir -Filter "*.json"
                    foreach ($file in $files) {
                        $elementName = $file.BaseName
                        Write-Host "Generating schema for $format/$elementName ..."
                        try {
                            $schemaJson = & $destPath help $format $elementName --json
                            if ($schemaJson) {
                                $schemaJson | Out-File -FilePath $file.FullName -Encoding utf8 -Force
                            }
                        } catch {
                            Write-Warning "Failed to generate schema for $format/$elementName : $_"
                        }
                    }
                }
            }
            Write-Host "Schemas update complete!" -ForegroundColor Green
        }
    }
} catch {
    Write-Warning "Could not connect to GitHub API: $_"
}
