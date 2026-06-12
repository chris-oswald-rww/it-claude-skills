Fill out a termination template for $ARGUMENTS.

**Path resolution:** All paths below are relative to the `claude_skills` root folder. Ask the user for the location of `claude_skills` if not already known, then substitute it for `<claude_skills>` throughout.

Steps:
1. Check SWSD MCP tickets for an account deactivation/termination ticket for this user. If none exists, stop and notify the user.
2. Look up the user's AD profile via PowerShell to get job title, office location, and department. Run both lookups in a single session — try the email from the ticket first, then fall back to `firstname.lastname@rpsinc.ringpinion.com` (derived from the employee name) if the first returns no result. `@rpsinc.ringpinion.com` is the primary SMTP/UPN domain; other addresses (e.g. `@iconvehicledynamics.com`) may be proxy aliases that Graph won't resolve by UPN lookup.
   ```powershell
   Connect-MgGraph -Scopes "User.Read.All" -NoWelcome
   $u = Get-MgUser -UserId "<email from ticket>" -Property "DisplayName,JobTitle,OfficeLocation,Department" -ErrorAction SilentlyContinue
   if (-not $u) {
       $u = Get-MgUser -UserId "firstname.lastname@rpsinc.ringpinion.com" -Property "DisplayName,JobTitle,OfficeLocation,Department" -ErrorAction SilentlyContinue
   }
   Write-Host "DisplayName: $($u.DisplayName)"
   Write-Host "JobTitle: $($u.JobTitle)"
   Write-Host "OfficeLocation: $($u.OfficeLocation)"
   Write-Host "Department: $($u.Department)"
   ```
   If the module is not installed: `Install-Module Microsoft.Graph.Users -Scope CurrentUser -Force` before connecting.
   Use the returned `JobTitle` for Position and `OfficeLocation`/`Department` to confirm or fill the office location field.
3. Fill in the template using the ticket info and AD profile data. Use the generation script located at `<claude_skills>\outlook\terms\New-TermedEmail.ps1`
   - If both AD lookups fail (account already deleted, not found, or auth error), fall back to searching for emails sent by the user using `mcp__claude_ai_Microsoft_365__outlook_email_search` (query: `from:<name>` or their email address). Scan results for an email signature to extract job title, office location, phone extension, or other fields. Use any data found to populate template fields.
4. If a field cannot be filled, write in N/A. Always leave Deactivated Accounts table blank, unless a service or account is specified in ticket body by requestor.
   - If no profile enrichment data is found (no job title, office location, or email — from M365, Active Directory, or email signature search), treat them as a non-computer-using employee (e.g. warehouse/floor worker). Set Position and Office Location to N/A, leave email-related fields (Email Delegation To, Phone Extension Forwarded To, Voicemail PIN) as N/A, and proceed to generate the email normally. A valid termination or deactivation ticket in SWSD is still required regardless.
5. Export the completed file to `<claude_skills>\outlook\terms\users\`.
6. The generation script automatically opens the .eml in an Outlook Compose window via Start-Process. Do NOT run a separate Start-Process or any other open command after the script — doing so opens a second window.

## Generation Script Parameters

The script signature is:
  New-TermedEmail.ps1 -EmployeeName -Position -OfficeLocation -TermedDate -EmailDelegate -PhoneForward -VoicemailPin -Badge -Keys -ComputerEquip -AccountDeleted [-Accounts <string[]>] [-HasM365]

- `-Accounts` — pass a string array of any accounts explicitly mentioned in the ticket body (e.g. `-Accounts "Wrike","QuickBooks"`). Omit entirely if no accounts are listed in the ticket. Do NOT pass the full default list.
- `-HasM365` — pass this switch if the user was found in O365 or Active Directory. This automatically prepends "Microsoft 365 / Active Directory" to the accounts list regardless of what else is passed.

Template Requirements:

- Name
- Position
- Office Location
- Termination / Deactivation Date
- Email Delegation To
- Phone Extension Forwarded To
- Voicemail PIN
- Badge Returned? 
- Keys Returned?
- Computer & Equipment Returned?
- Accounts to deactivate (if listed).

## Office Location Formatting

Format as `[Brand] ([Code])` using the table below. If the site code is not in the table (e.g. TX1, KY1), use only the shorthand code.

| Code | Brand |
|------|-------|
| AB1  | NAPC |
| CA1  | Campus |
| CA3  | ICON |
| CA4  | LaserTech |
| CA5  | Carli HQ |
| CA6  | Cognito |
| FL1  | BulletProof Hitches |
| IA1  | Evolution Driveline |
| MN1  | Zumbrota Drivetrain |
| MN2  | Zumbrota Drivetrain |
| MN3  | Zumbrota Drivetrain |
| NC1  | ECGS |
| NV1  | Adams Driveshaft |
| WA1  | RANDYS |