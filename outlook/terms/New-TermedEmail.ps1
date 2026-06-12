param(
    [Parameter(Mandatory)][string]$EmployeeName,
    [string]$Position        = "N/A",
    [string]$OfficeLocation  = "N/A",
    [string]$TermedDate      = "N/A",
    [string]$EmailDelegate   = "N/A",
    [string]$PhoneForward    = "N/A",
    [string]$VoicemailPin    = "N/A",
    [string]$Badge           = "N/A",
    [string]$Keys            = "N/A",
    [string]$ComputerEquip   = "N/A",
    [string]$AccountDeleted  = "N/A",
    [string[]]$Accounts      = @(),
    [switch]$HasM365,
    [string]$ImagePath       = "",
    [string]$OutputDir       = ""
)

if (-not $ImagePath) { $ImagePath = Join-Path $PSScriptRoot "..\..\resources\randys_header.jpg" }
if (-not $OutputDir) { $OutputDir = Join-Path $PSScriptRoot "users" }
New-Item -Path $OutputDir -ItemType Directory -Force | Out-Null

$imageBytes   = [System.IO.File]::ReadAllBytes($ImagePath)
$base64Image  = [Convert]::ToBase64String($imageBytes)
$safeName     = $EmployeeName -replace "[\\/:*?`"<>|]", ""
$outputPath   = Join-Path $OutputDir "Termed Account Information - $safeName.eml"

# Build accounts list — M365/AD always first if the user exists in O365/AD
$accountList = [System.Collections.Generic.List[string]]::new()
if ($HasM365) { $accountList.Add("Microsoft 365 / Active Directory") }
foreach ($acct in $Accounts) { if ($acct) { $accountList.Add($acct) } }

# Generate 2-column rows
$accountRowsHtml = ""
if ($accountList.Count -eq 0) {
    $accountRowsHtml = "              <tr>`n                <td colspan=`"2`" style=`"padding:7px 0;font-size:12pt;color:#888888;font-style:italic;`">None</td>`n              </tr>"
} else {
    for ($i = 0; $i -lt $accountList.Count; $i += 2) {
        $left         = $accountList[$i]
        $right        = if ($i + 1 -lt $accountList.Count) { $accountList[$i + 1] } else { "" }
        $bg           = if ((($i / 2) % 2) -eq 1) { ' style="background-color:#f5f5f5;"' } else { '' }
        $rightContent = if ($right) { "&#10003;&nbsp; $right" } else { "" }
        $accountRowsHtml += "              <tr$bg>`n"
        $accountRowsHtml += "                <td width=`"50%`" style=`"padding:7px 0;font-size:12pt;color:#111111;`">&#10003;&nbsp; $left</td>`n"
        $accountRowsHtml += "                <td width=`"50%`" style=`"padding:7px 0;font-size:12pt;color:#111111;`">$rightContent</td>`n"
        $accountRowsHtml += "              </tr>`n"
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
                              <p style="margin:0;padding:0;font-size:9pt;font-weight:bold;color:#ffffff;letter-spacing:1.5px;text-transform:uppercase;">Termed Account</p>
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

        <!-- EMPLOYEE INFORMATION -->
        <tr>
          <td style="padding:28px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Employee Information</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Name</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$EmployeeName</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Position</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$Position</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Office Location</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$OfficeLocation</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Termed Date</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$TermedDate</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Email Delegated To</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$EmailDelegate</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Phone Extension Forwarded To</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$PhoneForward</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Voicemail PIN</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$VoicemailPin</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- PROPERTY RETURNED -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Property Returned</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;">Badge</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;">$Badge</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;">Keys</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;">$Keys</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;">Computer &amp; Equipment</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;">$ComputerEquip</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- ACCOUNTS DEACTIVATED -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Accounts Deactivated</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:4px;">
$accountRowsHtml
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:8px;border-top:1px solid #dddddd;">
              <tr>
                <td width="210" style="padding:10px 0;font-size:12pt;font-weight:bold;color:#555555;">Account Deleted On</td>
                <td style="padding:10px 0;font-size:12pt;color:#111111;">$AccountDeleted</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- INFO BOX -->
        <tr>
          <td style="padding:20px 32px 28px 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#f5f5f5;border-radius:3px;border-left:4px solid #F26522;">
              <tr>
                <td style="padding:14px 16px;">
                  <table width="100%" cellpadding="0" cellspacing="0" border="0">
                    <tr>
                      <td width="130" style="font-size:11pt;font-weight:bold;color:#555555;padding-bottom:5px;">Intranet</td>
                      <td style="font-size:11pt;padding-bottom:5px;"><a href="http://randysworldwide.sharepoint.com" style="color:#F26522;text-decoration:none;">randysworldwide.sharepoint.com</a></td>
                    </tr>
                    <tr>
                      <td width="130" style="font-size:11pt;font-weight:bold;color:#555555;padding-bottom:5px;">Help Desk</td>
                      <td style="font-size:11pt;color:#111111;padding-bottom:5px;">888-905-5030</td>
                    </tr>
                    <tr>
                      <td width="130" style="font-size:11pt;font-weight:bold;color:#555555;">Tickets</td>
                      <td style="font-size:11pt;"><a href="https://helpdesk.randysww.com" style="color:#F26522;text-decoration:none;">helpdesk.randysww.com</a></td>
                    </tr>
                  </table>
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

$header = "MIME-Version: 1.0`r`nDate:`r`nFrom:`r`nTo:`r`nX-Unsent: 1`r`nSubject: Termed Account Information - $safeName`r`nContent-Type: text/html; charset=UTF-8`r`n`r`n"
$content = $header + $html
[System.IO.File]::WriteAllText($outputPath, $content, [System.Text.Encoding]::UTF8)
Write-Host "Exported: $outputPath"
Start-Process $outputPath
