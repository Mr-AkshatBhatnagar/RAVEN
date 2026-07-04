# ==============================
# Monthly Ticketing Workflow
# Pull Report -> Format CSV -> Send Email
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
$reportTitle = "Monthly_Report"
$outputPath = Join-Path $outputBase "$reportTitle.csv"

Write-Host "`n==============================="
Write-Host "Launching monthly vulnerability report..."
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

if (-not (Test-Path $outputPath)) {
    Write-Host "[ERROR] Download failed."
    exit 1
}

Write-Host "[OK] Report downloaded successfully to $outputPath"

# --- STEP 4: Format CSV (Remove header rows) ---
Write-Host "`n==============================="
Write-Host "Formatting CSV..."
Write-Host "==============================="

$csvContent = Get-Content $outputPath -Encoding UTF8
$headerIdx = -1

for ($i = 0; $i -lt $csvContent.Length; $i++) {
    $line = $csvContent[$i].Trim().Replace('"', '').Replace("`t", ',')
    if ($line -like "IP,DNS,NetBIOS*" -or $line -like "IP,Network,DNS,NetBIOS*") {
        $headerIdx = $i
        break
    }
}

if ($headerIdx -eq -1) {
    Write-Host "[ERROR] Could not find data header in CSV"
    exit 1
}

if ($headerIdx -gt 0) {
    Write-Host "Removing $headerIdx header rows..."
    $csvContent[$headerIdx..($csvContent.Length - 1)] | Set-Content $outputPath -Encoding UTF8
    Write-Host "[OK] CSV formatted successfully"
} else {
    Write-Host "[OK] CSV already formatted"
}

# --- STEP 5: Send Email via Outlook ---
Write-Host "`n==============================="
Write-Host "Sending Email..."
Write-Host "==============================="

function Send-OutlookMail {
    param(
        [string]$to,
        [string]$cc = "",
        [string]$subject,
        [string]$body,
        [string[]]$attachments = @()
    )

    try {
        $ol = New-Object -ComObject Outlook.Application
        $mail = $ol.CreateItem(0)  # olMailItem

        $mail.To = $to
        if ($cc -ne "") { $mail.CC = $cc }
        $mail.Subject = $subject
        $mail.Body = $body

        foreach ($f in $attachments) {
            if (Test-Path $f) {
                $mail.Attachments.Add($f) | Out-Null
            } else {
                Write-Host "Warning: attachment not found: $f"
            }
        }

        # Use .Send() to auto-send, or .Display() to open the draft
        $mail.Send()
        Write-Host "[OK] Email sent to $to"
    }
    catch {
        Write-Host "[ERROR] Failed to send email via Outlook COM:" $_.Exception.Message
    }
}

# --- EMAIL CONFIGURATION (from .env) ---
$reportPath = Join-Path -Path $PSScriptRoot -ChildPath "Reports\Monthly_Report.csv"

$to = $env:EMAIL_TO
$cc = $env:EMAIL_CC
$subject = $env:EMAIL_SUBJECT
if (-not $subject) { $subject = "Monthly Vulnerability Report" }

$body = @"
Hi Team,

Please find this month's vulnerability report attached and begin the remediation process for Critical and High severity findings.

Regards
"@

if ($to) {
    Send-OutlookMail -to $to -cc $cc -subject $subject -body $body -attachments @($reportPath)
} else {
    Write-Host "[SKIP] EMAIL_TO not configured in .env, skipping email send"
    Write-Host "[INFO] Report is available at: $reportPath"
}

Write-Host "`n[DONE] Monthly ticketing workflow completed!"
