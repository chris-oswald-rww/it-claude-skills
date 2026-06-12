param(
    [Parameter(Mandatory)][string]$EmployeeName,
    [string]$Position        = "N/A",
    [string]$OfficeLocation  = "N/A",
    [string]$StartDate       = "N/A",
    [string]$PhoneExtension  = "N/A",
    [string]$VoicemailPin    = "N/A",
    [string]$Badge           = "N/A",
    [string]$Keys            = "N/A",
    [string]$ComputerEquip   = "N/A",
    [string]$Username        = "",
    [string]$TempPassword    = "",
    [switch]$HasZAC,
    [string]$ZACExtension    = "N/A",
    [string]$ImagePath       = "",
    [string]$OutputDir       = ""
)

if (-not $ImagePath) { $ImagePath = Join-Path $PSScriptRoot "..\..\resources\randys_header.jpg" }
if (-not $OutputDir) { $OutputDir = Join-Path $PSScriptRoot "users" }
New-Item -Path $OutputDir -ItemType Directory -Force | Out-Null

$imageBytes   = [System.IO.File]::ReadAllBytes($ImagePath)
$base64Image  = [Convert]::ToBase64String($imageBytes)
$safeName     = $EmployeeName -replace "[\\/:*?`"<>|]", ""
$outputPath   = Join-Path $OutputDir "New Account Information - $safeName.eml"

# Derive username from name if not explicitly provided
if (-not $Username) {
    $parts    = $EmployeeName.Trim() -split '\s+'
    $Username = ("$($parts[0]).$($parts[-1])".ToLower() -replace "[^a-z0-9.]", "")
}
$o365Username = "$Username@rpsinc.ringpinion.com"

# Temporary password: use the one supplied via -TempPassword, otherwise generate a
# random one that satisfies the password policy below (12 chars, 3 of 4 character types).
# Do NOT hardcode a predictable value here — it ends up in source control.
if (-not $TempPassword) {
    $upper   = -join ((65..90)  | Get-Random -Count 3 | ForEach-Object { [char]$_ })
    $lower   = -join ((97..122) | Get-Random -Count 5 | ForEach-Object { [char]$_ })
    $digits  = -join ((0..9)    | Get-Random -Count 3)
    $special = ('!','#','$','%','&','*','?') | Get-Random
    $TempPassword = "$upper$lower$digits$special"
}
$tempPassword = $TempPassword

# Build ZAC section conditionally
$zacSectionHtml = ""
if ($HasZAC) {
    $zacSectionHtml = @"

        <!-- ZAC / ZULTYS -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">ZAC / Zultys</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Username</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$o365Username</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Extension</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$ZACExtension</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Temporary Password</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$tempPassword</td>
              </tr>
            </table>
          </td>
        </tr>
"@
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
                              <p style="margin:0;padding:0;font-size:9pt;font-weight:bold;color:#ffffff;letter-spacing:1.5px;text-transform:uppercase;">New Account</p>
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
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Start Date</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$StartDate</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Phone Extension</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$PhoneExtension</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Voicemail PIN</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$VoicemailPin</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- EQUIPMENT ISSUED -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Equipment Issued</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;">Computer &amp; Equipment</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;">$ComputerEquip</td>
              </tr>
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;">Badge</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;">$Badge</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;">Keys</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;">$Keys</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- WINDOWS / NETWORK CREDENTIALS -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Windows / Network Credentials</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Username</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$Username</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Temporary Password</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$tempPassword</td>
              </tr>
            </table>
          </td>
        </tr>

        <!-- O365 / OUTLOOK -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="border-bottom:3px solid #F26522;padding-bottom:8px;">
                  <p style="margin:0;padding:0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">O365 / Outlook</p>
                </td>
              </tr>
            </table>
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:2px;">
              <tr style="background-color:#f5f5f5;">
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Username</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$o365Username</td>
              </tr>
              <tr>
                <td width="210" style="padding:9px 0;font-size:12pt;font-weight:bold;color:#555555;vertical-align:top;">Temporary Password</td>
                <td style="padding:9px 0;font-size:12pt;color:#111111;vertical-align:top;">$tempPassword</td>
              </tr>
            </table>
          </td>
        </tr>
$zacSectionHtml
        <!-- PASSWORD POLICY -->
        <tr>
          <td style="padding:24px 32px 0 32px;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#f5f5f5;border-radius:3px;border-left:4px solid #F26522;">
              <tr>
                <td style="padding:14px 16px;">
                  <p style="margin:0 0 10px 0;font-size:10pt;font-weight:bold;color:#111111;letter-spacing:1.5px;text-transform:uppercase;">Password Policy</p>
                  <p style="margin:0 0 5px 0;font-size:11pt;color:#111111;">&#8226;&nbsp; Cannot contain all or part of your first, last, or account name.</p>
                  <p style="margin:0 0 5px 0;font-size:11pt;color:#111111;">&#8226;&nbsp; Be at least 12 characters in length.</p>
                  <p style="margin:0 0 4px 0;font-size:11pt;color:#111111;">&#8226;&nbsp; Must contain three of the four following character types:</p>
                  <p style="margin:0 0 3px 20px;font-size:11pt;color:#111111;">&#8211;&nbsp; English Uppercase (A &ndash; Z)</p>
                  <p style="margin:0 0 3px 20px;font-size:11pt;color:#111111;">&#8211;&nbsp; English Lowercase (a &ndash; z)</p>
                  <p style="margin:0 0 3px 20px;font-size:11pt;color:#111111;">&#8211;&nbsp; Numeric numbers (0, 1, 2, 3, etc.)</p>
                  <p style="margin:0 0 8px 20px;font-size:11pt;color:#111111;">&#8211;&nbsp; Non-alphabetic character (!, #, &amp;, etc.)</p>
                  <p style="margin:0;font-size:11pt;color:#111111;">&#8226;&nbsp; If you use a phrase, substitute letters for numbers or numbers for letters: S=5, I=1, O=0, E=3, B=8, etc.</p>
                </td>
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

$header = "MIME-Version: 1.0`r`nDate:`r`nFrom:`r`nTo:`r`nX-Unsent: 1`r`nSubject: New Account Information - $safeName`r`nContent-Type: text/html; charset=UTF-8`r`n`r`n"
$content = $header + $html
[System.IO.File]::WriteAllText($outputPath, $content, [System.Text.Encoding]::UTF8)
Write-Host "Exported: $outputPath"
Start-Process $outputPath
