# ==============================
# Vulnerability Scanner Report Automation
# Pulls a CSV report via scanner API
# ==============================

# --- Load config from .env file ---
$envFile = Join-Path -Path (Split-Path $PSScriptRoot -Parent) -ChildPath ".env"
if (Test-Path $envFile) {
    Get-Content $envFile | ForEach-Object {
        if ($_ -match '^\s*([^#][^=]+)=(.*)$') {
            [System.Environment]::SetEnvironmentVariable($matches[1].Trim(), $matches[2].Trim(), "Process")
        }
    }
}

# --- CONFIG (from environment variables) ---
$scannerUser = $env:SCANNER_USERNAME
$scannerPass = $env:SCANNER_PASSWORD
$apiURL = $env:SCANNER_API_URL
$templateId = $env:TEMPLATE_ID
$outputBase = Join-Path -Path $PSScriptRoot -ChildPath "Reports"

if (-not $scannerUser -or -not $scannerPass) {
    Write-Host "ERROR: SCANNER_USERNAME and SCANNER_PASSWORD must be set in .env file"
    exit 1
}

# --- Ensure Reports folder exists ---
if (-not (Test-Path $outputBase)) {
    New-Item -ItemType Directory -Path $outputBase | Out-Null
    Write-Host "Created folder: $outputBase"
}

# --- Report Configuration ---
$reportTitle = "sample"
$outputPath = Join-Path $outputBase "$reportTitle.csv"

Write-Host "`n==============================="
Write-Host "Launching vulnerability report..."
Write-Host "==============================="

# --- STEP 1: Launch Report ---
$launchBody = "action=launch&template_id=$templateId&report_title=$reportTitle&output_format=csv"
$response = curl.exe -u "$scannerUser`:$scannerPass" -H "X-Requested-With: Curl" -X POST -d $launchBody $apiURL

$reportId = [regex]::Match($response, "<VALUE>(\d+)</VALUE>").Groups[1].Value

if (-not $reportId) {
    Write-Host "[ERROR] Failed to extract report ID. Response:"
    Write-Host $response
    exit 1
}

Write-Host "[OK] Report launched successfully. ID: $reportId"

# --- STEP 2: Wait until report is ready ---
Write-Host "[WAIT] Waiting for report to finish..."

do {
    Start-Sleep -Seconds 30
    $statusResponse = curl.exe -u "$scannerUser`:$scannerPass" -H "X-Requested-With: Curl" -X POST -d "action=list&id=$reportId" $apiURL
    $status = [regex]::Match($statusResponse, "<STATE>(.*?)</STATE>").Groups[1].Value
    Write-Host "Report status: $status"
} while ($status -ne "Finished")

# --- STEP 3: Download the report ---
Write-Host "[OK] Report is ready! Downloading..."
curl.exe -u "$scannerUser`:$scannerPass" -H "X-Requested-With: Curl" -X POST -d "action=fetch&id=$reportId" $apiURL -o $outputPath

if (Test-Path $outputPath) {
    Write-Host "[OK] Report downloaded successfully to $outputPath"
} else {
    Write-Host "[ERROR] Download failed."
    exit 1
}

Write-Host "`n[DONE] Report completed successfully!"
