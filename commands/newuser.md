Fill out a new account template for $ARGUMENTS.

**Path resolution:** All paths below are relative to the `claude_skills` root folder. Ask the user for the location of `claude_skills` if not already known, then substitute it for `<claude_skills>` throughout.

Steps:
1. Check SWSD MCP tickets for a new hire or new account setup ticket for this user. If none exists, stop and notify the user.
2. Extract the employee name from the ticket's First Name and Last Name custom fields. Trim any surrounding whitespace from both fields and concatenate them. Use this name exactly as-is — do NOT correct spelling, normalize casing, or substitute the name provided as the argument.
3. Fill in the template using the ticket info. Pull any missing fields (job title, location, email address, etc.) from Microsoft 365 data. Use the generation script at `<claude_skills>\outlook\newhire\New-NewHireEmail.ps1`.
4. If a field cannot be filled, write in N/A. Always leave Accounts Created table blank unless a service or account is specified in the ticket by the requestor.
5. Export the completed file to `<claude_skills>\outlook\newhire\users\`.
6. The generation script automatically opens the .eml in an Outlook Compose window via Start-Process. Do NOT run a separate Start-Process or any other open command after the script — doing so opens a second window.
7. Address the email to the requestor of the new hire ticket.

## Generation Script Parameters

The script signature is:
  New-NewHireEmail.ps1 -EmployeeName -Position -OfficeLocation -StartDate -PhoneExtension -VoicemailPin -Badge -Keys -ComputerEquip [-Username <string>] [-TempPassword <string>] [-HasZAC] [-ZACExtension <string>]

- `-Username` — pass the first.last username derived from the ticket name (lowercase, letters/numbers/dots only, e.g. "tayna.garcia"). If omitted, the script auto-derives it from EmployeeName.
- `-TempPassword` — optional. Pass the temporary password to display in the email. If omitted, the script generates a random policy-compliant password at runtime. Never hardcode a shared/predictable password.
- `-HasZAC` — pass this switch if the ticket requests ZAC, Zultys, or phone/softphone setup. Adds a ZAC / Zultys credentials section to the email.
- `-ZACExtension` — pass the phone extension if one is specified in the ticket. Defaults to N/A.

## Template Requirements

- Name (from ticket First Name + Last Name fields, trimmed)
- Position
- Office Location
- Start Date
- Phone Extension
- Voicemail PIN
- Computer & Equipment Issued
- Badge Issued
- Keys Issued
- Username (first.last, lowercase — auto-derived if not passed)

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
