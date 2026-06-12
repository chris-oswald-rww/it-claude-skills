param(
    [Parameter(Mandatory)][string[]]$AffectedSystems,
    [Parameter(Mandatory)][string]$OutageDate,
    [Parameter(Mandatory)][string]$OutageTime,
    [Parameter(Mandatory)][string]$Duration,
    [Parameter(Mandatory)][string]$Purpose,
    [string]$ImagePath = "",
    [string]$OutputDir = ""
)

if (-not $ImagePath) { $ImagePath = Join-Path $PSScriptRoot "..\..\resources\randys_header.jpg" }
if (-not $OutputDir) { $OutputDir = Join-Path $PSScriptRoot "notices" }
New-Item -Path $OutputDir -ItemType Directory -Force | Out-Null

$imageBytes  = [System.IO.File]::ReadAllBytes($ImagePath)
$base64Image = [Convert]::ToBase64String($imageBytes)
$safeDate    = $OutageDate -replace "[\\/:*?`"<>|]", ""
$outputPath  = Join-Path $OutputDir "Scheduled Maintenance Notice - $safeDate.eml"

# Build affected systems rows
$systemRows = ""
for ($i = 0; $i -lt $AffectedSystems.Count; $i++) {
    $bg = if ($i % 2 -eq 1) { ' style="background-color:#f5f5f5;"' } else { "" }
    $systemRows += "<tr$bg><td style=`"padding:9px 0;font-size:12pt;color:#111111;`">&#9656;&nbsp; $($AffectedSystems[$i])</td></tr>`n"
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
      <table width="600" cellpadding="0" cellspacing="0" border="0" style="background-color:#ffffff;border-radius:4px;">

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
                              <p style="margin:0;padding:0;font-size:9pt;font-weight:bold;color:#ffffff;letter-spacing:1.5px;text-transform:uppercase;">Scheduled Maintenance</p>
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

        <!-- AFFECTED SYSTEMS/SERVICES -->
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
              $systemRows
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

        <!-- FOOTER -->
        <tr>
          <td style="background-color:#111111;border-radius:0 0 4px 4px;padding:0;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="padding:12px 32px;text-align:center;">
                  <p style="margin:0;padding:0;font-size:10pt;color:#888888;letter-spacing:1px;">RANDYS Worldwide &nbsp;&mdash;&nbsp; Information Technology Department</p>
                </td>
              </tr>
              <tr>
                <td style="background-color:#F26522;height:4px;font-size:1px;line-height:1px;border-radius:0 0 4px 4px;">&nbsp;</td>
              </tr>
            </table>
          </td>
        </tr>

      </table>
    </td>
  </tr>
</table>
</body>
</html>
"@

$subject = "Scheduled Maintenance Notice - $OutageDate"
$header  = "MIME-Version: 1.0`r`nDate:`r`nFrom:`r`nTo:`r`nX-Unsent: 1`r`nSubject: $subject`r`nContent-Type: text/html; charset=UTF-8`r`n`r`n"
$content = $header + $html
[System.IO.File]::WriteAllText($outputPath, $content, [System.Text.Encoding]::UTF8)
Write-Host "Exported: $outputPath"
Start-Process $outputPath
