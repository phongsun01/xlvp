# update-officecli.ps1
# Script to download latest officecli and update schemas.

$repo = "iOfficeAI/OfficeCLI"
$apiUrl = "https://api.github.com/repos/$repo/releases/latest"

Write-Host "Fetching latest release info from GitHub..."
try {
    $release = Invoke-RestMethod -Uri $apiUrl -TimeoutSec 10 -ErrorAction Stop
    $version = $release.tag_name
    Write-Host "Latest release version: $version"

    # Find the win-x64 asset
    $asset = $release.assets | Where-Object { $_.name -eq "officecli-win-x64.exe" }
    if (-not $asset) {
        Write-Warning "Could not find officecli-win-x64.exe asset."
        exit 1
    }

    $downloadUrl = $asset.browser_download_url
    $destPath = Join-Path $PSScriptRoot "officecli.exe"

    Write-Host "Downloading $downloadUrl to $destPath ..."
    Invoke-WebRequest -Uri $downloadUrl -OutFile $destPath -TimeoutSec 30 -ErrorAction Stop
    Write-Host "Download complete!" -ForegroundColor Green

    # Run version check
    $localVersion = & $destPath --version
    Write-Host "New local version: $localVersion"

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

} catch {
    Write-Error "Failed to update officecli: $_"
    exit 1
}
