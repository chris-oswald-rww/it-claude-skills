param(
    [Parameter(Mandatory)]
    [ValidateSet("Maintenance","Outage","Update")]
    [string]$Type,

    # Maintenance + Outage
    [string[]]$AffectedSystems  = @(),

    # Maintenance
    [string]$OutageDate          = "N/A",
    [string]$OutageTime          = "N/A",
    [string]$Duration            = "N/A",
    [string]$Purpose             = "N/A",

    # Outage
    [string]$ETA                 = "N/A",

    # Update
    [string]$AppName             = "Application",
    [string]$Version             = "N/A",
    [string[]]$Changes           = @(),
    [string[]]$UpdateSteps       = @(),
    [switch]$IsRPS,

    # RPS defaults (applied automatically when -IsRPS is set)
    [string[]]$RpsUpdateSteps    = @(
        "Exit all versions of RPS",
        "Press Windows key + R",
        "Paste into the Run box: file://\\svazdfs001\rrpapps\RPS\updaterps.vbs",
        "Click OK",
        "Follow the on-screen instructions"
    ),

    [string]$ImagePath           = "",
    [string]$RpsScreenshotPath   = "",
    [string]$OutputDir           = ""
)

if (-not $ImagePath)         { $ImagePath         = Join-Path $PSScriptRoot "..\..\resources\randys_header.jpg" }
if (-not $RpsScreenshotPath) { $RpsScreenshotPath = Join-Path $PSScriptRoot "..\..\resources\update_rps.png" }
if (-not $OutputDir)         { $OutputDir         = Join-Path $PSScriptRoot "notices" }
New-Item -Path $OutputDir -ItemType Directory -Force | Out-Null

if ($IsRPS) {
    $AppName     = "RPS"
    $UpdateSteps = $RpsUpdateSteps
}

$imageBytes       = [System.IO.File]::ReadAllBytes($ImagePath)
$base64Image      = [Convert]::ToBase64String($imageBytes)
$base64Screenshot = ""
if ($IsRPS -and (Test-Path $RpsScreenshotPath)) {
    $base64Screenshot = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($RpsScreenshotPath))
}

switch ($Type) {
    "Maintenance" {
        $badgeLabel = "Scheduled Maintenance"
        $safeStamp  = $OutageDate -replace "[\\/:*?`"<>|]", ""
        $subject    = "Scheduled Maintenance Notice - $safeStamp"
        $outputPath = Join-Path $OutputDir "Scheduled Maintenance Notice - $safeStamp.eml"
    }
    "Outage" {
        $badgeLabel = "System Outage"
        $safeStamp  = (Get-Date -Format "yyyy-MM-dd")
        $subject    = "System Outage Notice - $safeStamp"
        $outputPath = Join-Path $OutputDir "System Outage Notice - $safeStamp.eml"
    }
    "Update" {
        $badgeLabel = "System Update"
        $safeVer    = $Version -replace "[\\/:*?`"<>|]", ""
        $subject    = "$AppName Update - Version $safeVer"
        $outputPath = Join-Path $OutputDir "$AppName Update - $safeVer.eml"
    }
}

# Affected systems rows (Maintenance + Outage)
$systemRowsHtml = ""
if ($AffectedSystems.Count -gt 0) {
    for ($i = 0; $i -lt $AffectedSystems.Count; $i++) {
        $bg = if ($i % 2 -eq 1) { ' style="background-color:#f5f5f5;"' } else { "" }
        $systemRowsHtml += "<tr$bg><td style=`"padding:9px 0;font-size:12pt;color:#111111;`">&#9656;&nbsp; $($AffectedSystems[$i])</td></tr>`n              "
    }
} else {
    $systemRowsHtml = "<tr><td style=`"padding:9px 0;font-size:12pt;color:#888888;font-style:italic;`">N/A</td></tr>"
}

# Changes rows (Update)
$changesHtml = ""
if ($Changes.Count -gt 0) {
    for ($i = 0; $i -lt $Changes.Count; $i++) {
        $bg = if ($i % 2 -eq 1) { ' style="background-color:#f5f5f5;"' } else { "" }
        $changesHtml += "<tr$bg><td style=`"padding:9px 0;font-size:12pt;color:#111111;`">&#8226;&nbsp; $($Changes[$i])</td></tr>`n              "
    }
} else {
    $changesHtml = "<tr><td style=`"padding:9px 0;font-size:12pt;color:#888888;font-style:italic;`">No changes listed.</td></tr>"
}

# Update steps rows (Update)
$stepsHtml = ""
if ($UpdateSteps.Count -gt 0) {
    for ($i = 0; $i -lt $UpdateSteps.Count; $i++) {
        $num = $i + 1
        $bg  = if ($i % 2 -eq 1) { ' style="background-color:#f5f5f5;"' } else { "" }
        $stepsHtml += "<tr$bg><td style=`"padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;`"><strong>$num.</strong>&nbsp; $($UpdateSteps[$i])</td></tr>`n              "
    }
} else {
    $stepsHtml = "<tr><td style=`"padding:9px 0;font-size:12pt;color:#888888;font-style:italic;`">No update steps provided. Please contact the Helpdesk for assistance.</td></tr>"
}

# Type-specific HTML sections
switch ($Type) {
    "Maintenance" {
        $typeSectionsHtml = @"

        <!-- MAINTENANCE DETAILS -->
        <tr>
          <td style="padding:28px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Maintenance Details</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Date</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$OutageDate</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Time</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$OutageTime</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Expected Duration</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$Duration</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Purpose</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$Purpose</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- AFFECTED SYSTEMS -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Affected Systems / Services</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              $systemRowsHtml
            </table>
          </td>
        </tr>

        <!-- NOTICE BOX -->
        <tr>
          <td style="padding:24px 32px 28px 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#f5f5f5;border-radius:3px;border-left:4px solid #F26522;">
              <tr>
                <td style="padding:14px 16px;">
                  <p style="margin:0 0 10px 0;font-size:11pt;color:#111111;">During this time, you will not be able to access the above systems/services. <strong>All work must be saved and you must be logged out.</strong> Once the maintenance is completed IT will inform you the system/service is restored and accessible.</p>
                  <p style="margin:0;font-size:11pt;color:#111111;">For more information, or if you have any questions, please contact the Helpdesk at <strong>1-800-347-1188 x5799</strong> or <a href="mailto:helpdesk@randysww.com" style="color:#F26522;text-decoration:none;">helpdesk@randysww.com</a>.</p>
                </td>
              </tr>
            </table>
          </td>
        </tr>
"@
    }

    "Outage" {
        $typeSectionsHtml = @"

        <!-- OUTAGE DETAILS -->
        <tr>
          <td style="padding:28px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Outage Details</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Estimated Restoration</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$ETA</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- AFFECTED SYSTEMS -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Affected Systems / Services</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              $systemRowsHtml
            </table>
          </td>
        </tr>

        <!-- NOTICE BOX -->
        <tr>
          <td style="padding:24px 32px 28px 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#f5f5f5;border-radius:3px;border-left:4px solid #F26522;">
              <tr>
                <td style="padding:14px 16px;">
                  <p style="margin:0 0 10px 0;font-size:11pt;color:#111111;">The above systems/services are currently experiencing an outage. IT is actively working to restore service. <strong>You will be notified as soon as the systems are back online.</strong></p>
                  <p style="margin:0;font-size:11pt;color:#111111;">For more information, or if you have any questions, please contact the Helpdesk at <strong>1-800-347-1188 x5799</strong> or <a href="mailto:helpdesk@randysww.com" style="color:#F26522;text-decoration:none;">helpdesk@randysww.com</a>.</p>
                </td>
              </tr>
            </table>
          </td>
        </tr>
"@
    }

    "Update" {
        $remoteLauncherHtml = ""
        if ($IsRPS) {
            $screenshotHtml = ""
            if ($base64Screenshot) {
                $screenshotHtml = @"

        <!-- RPS UPDATE SCREENSHOT -->
        <tr>
          <td style="padding:12px 32px 0 32px;text-align:center;">
            <img src="data:image/png;base64,$base64Screenshot" style="display:inline-block;max-width:100%;border:1px solid #dddddd;border-radius:3px;" alt="Run dialog - RPS update path">
          </td>
        </tr>
"@
            }

            $remoteLauncherHtml = @"
$screenshotHtml

        <!-- RPS REMOTE LAUNCHER NOTE -->
        <tr>
          <td style="padding:16px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#f5f5f5;border-radius:3px;border-left:4px solid #F26522;">
              <tr>
                <td style="padding:14px 16px;">
                  <p style="margin:0;font-size:11pt;color:#111111;"><strong>If your RPS shortcut is labeled "RPS - SVAZTSS001", you do not need to manually update.</strong> The update has already been applied for you.</p>
                </td>
              </tr>
            </table>
          </td>
        </tr>
"@
        }

        $typeSectionsHtml = @"

        <!-- UPDATE DETAILS -->
        <tr>
          <td style="padding:28px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Update Details</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Application</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$AppName</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">New Version</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$Version</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- WHAT'S NEW -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">What's New</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              $changesHtml
            </table>
          </td>
        </tr>

        <!-- HOW TO UPDATE -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">How to Update</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              $stepsHtml
            </table>
          </td>
        </tr>
$remoteLauncherHtml
        <!-- HELPDESK BOX -->
        <tr>
          <td style="padding:24px 32px 28px 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#f5f5f5;border-radius:3px;border-left:4px solid #F26522;">
              <tr>
                <td style="padding:14px 16px;">
                  <p style="margin:0;font-size:11pt;color:#111111;">For more information, or if you have any questions, please contact the Helpdesk at <strong>1-800-347-1188 x5799</strong> or <a href="mailto:helpdesk@randysww.com" style="color:#F26522;text-decoration:none;">helpdesk@randysww.com</a>.</p>
                </td>
              </tr>
            </table>
          </td>
        </tr>
"@
    }
}

$html = @"
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
</head>
<body style="margin:0;padding:0;background-color:#e8e8e8;font-family:Arial,Helvetica,sans-serif;">
<table width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#e8e8e8;">
  <tr>
    <td align="center" style="padding:24px 16px;">
      <table width="600" cellpadding="0" cellspacing="0" border="0" style="background-color:#ffffff;border-radius:4px;border-collapse:collapse;">

        <!-- HEADER IMAGE -->
        <tr>
          <td style="padding:0;border-radius:4px 4px 0 0;overflow:hidden;line-height:0;font-size:0;">
            <img src="data:image/jpeg;base64,$base64Image" width="600" style="display:block;width:600px;max-width:100%;" alt="Randy's Worldwide">
          </td>
        </tr>

        <!-- SUB-HEADER -->
        <tr>
          <td style="background-color:#111111;padding:0;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="padding:14px 32px;">
                  <table width="100%" cellpadding="0" cellspacing="0" border="0">
                    <tr>
                      <td>
                        <p style="margin:0;padding:0;font-size:9pt;color:#aaaaaa;letter-spacing:2px;text-transform:uppercase;">Information Technology</p>
                      </td>
                      <td align="right">
                        <table cellpadding="0" cellspacing="0" border="0">
                          <tr>
                            <td style="background-color:#F26522;border-radius:3px;padding:7px 16px;">
                              <p style="margin:0;padding:0;font-size:9pt;font-weight:bold;color:#ffffff;letter-spacing:1.5px;text-transform:uppercase;">$badgeLabel</p>
                            </td>
                          </tr>
                        </table>
                      </td>
                    </tr>
                  </table>
                </td>
              </tr>
            </table>
          </td>
        </tr>
$typeSectionsHtml
      </table>
    </td>
  </tr>
</table>
</body>
</html>
"@

$header  = "MIME-Version: 1.0`r`nDate:`r`nFrom:`r`nTo:`r`nX-Unsent: 1`r`nSubject: $subject`r`nContent-Type: text/html; charset=UTF-8`r`n`r`n"
$content = $header + $html
[System.IO.File]::WriteAllText($outputPath, $content, [System.Text.Encoding]::UTF8)
Write-Host "Exported: $outputPath"
Start-Process $outputPath
