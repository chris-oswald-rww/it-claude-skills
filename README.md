# RANDYS Worldwide — IT Email Skills

A set of Claude Code slash-command skills and PowerShell generation scripts that produce
branded, ready-to-send IT notification emails (`.eml` files) for the RANDYS Worldwide
Information Technology department.

Each **command** (in [commands/](commands/)) is the Claude-facing skill: it collects the
required fields and invokes the matching **script** (in [outlook/](outlook/)), which builds
the HTML email, writes a `.eml` file, and opens it in an Outlook Compose window.

> **Path note:** every command resolves paths relative to the `claude_skills` root. When you
> invoke a command, Claude will ask for the location of `claude_skills` if it isn't already
> known, then substitute it for `<claude_skills>` throughout.

---

## At a glance

| Skill (command)        | Purpose                                          | Script                                                                      | Output folder                         |
|------------------------|--------------------------------------------------|-----------------------------------------------------------------------------|---------------------------------------|
| `/alert`               | Maintenance / Outage / Update notices (unified)  | [New-AlertEmail.ps1](outlook/alerts/New-AlertEmail.ps1)                      | `outlook/alerts/notices/`             |
| `/maintenancealert`    | Scheduled maintenance notice (standalone)        | [New-MaintenanceEmail.ps1](outlook/maintenance/New-MaintenanceEmail.ps1)    | `outlook/maintenance/notices/`        |
| `/newuser`             | New-account onboarding email                     | [New-NewHireEmail.ps1](outlook/newhire/New-NewHireEmail.ps1)                 | `outlook/newhire/users/`              |
| `/terms`               | Account termination / deactivation email         | [New-TermedEmail.ps1](outlook/terms/New-TermedEmail.ps1)                     | `outlook/terms/users/`                |

**Shared behavior of every script**
- Reads the brand header from [resources/randys_header.jpg](resources/) and embeds it as base64.
- Writes a `.eml` file to its output folder, then calls `Start-Process` to open it in Outlook.
  Do **not** run a separate open command afterward — that opens a second window.
- All file/path parameters (`-ImagePath`, `-OutputDir`) default sensibly; you normally don't pass them.

---

## `/alert` — Maintenance, Outage, or Update notice

The all-in-one alert skill. Claude determines the alert **type** from your request, collects
the required fields for that type, and asks if any are missing.

**Command:** [commands/alert.md](commands/alert.md) · **Script:** [outlook/alerts/New-AlertEmail.ps1](outlook/alerts/New-AlertEmail.ps1)

### Type: Maintenance
Required: `-AffectedSystems`, `-OutageDate`, `-OutageTime`, `-Duration`, `-Purpose`

```powershell
& "<claude_skills>\outlook\alerts\New-AlertEmail.ps1" `
    -Type Maintenance `
    -AffectedSystems "GP","RPS" `
    -OutageDate "Saturday, June 14, 2026" `
    -OutageTime "10:00 PM – 12:00 AM PST" `
    -Duration "2 hours" `
    -Purpose "Scheduled server patching and security updates"
```

### Type: Outage
Required: `-AffectedSystems`, `-ETA` (use `"TBD"` if unknown)

```powershell
& "<claude_skills>\outlook\alerts\New-AlertEmail.ps1" `
    -Type Outage `
    -AffectedSystems "RPS","VPN" `
    -ETA "TBD"
```

### Type: Update
Required: `-Version`, `-Changes`. For non-RPS apps also `-AppName` and `-UpdateSteps`.

- `-IsRPS` — shortcut for RPS updates. Sets the app name to "RPS", fills in the standard
  RPS update steps, embeds the Run-dialog screenshot ([resources/update_rps.png](resources/)),
  and adds the remote-launcher notice. Only `-Version` and `-Changes` are then needed.

```powershell
# RPS update (only version + changes needed)
& "<claude_skills>\outlook\alerts\New-AlertEmail.ps1" `
    -Type Update `
    -Version "4.72.2.0" `
    -Changes "LTL Freight Rate Call API - updated TRUCK FREIGHT values","Fallback to LTL Freight table lookup on rating failure" `
    -IsRPS

# Non-RPS app
& "<claude_skills>\outlook\alerts\New-AlertEmail.ps1" `
    -Type Update `
    -AppName "Great Plains" `
    -Version "18.5" `
    -Changes "Fixed payroll calculation rounding issue" `
    -UpdateSteps "Close Great Plains","Contact IT to schedule the update"
```

---

## `/maintenancealert` — Scheduled maintenance notice

A standalone maintenance notice (same output as `/alert -Type Maintenance`). Use whichever
you prefer; this one is dedicated to maintenance only.

**Command:** [commands/maintenancealert.md](commands/maintenancealert.md) · **Script:** [outlook/maintenance/New-MaintenanceEmail.ps1](outlook/maintenance/New-MaintenanceEmail.ps1)

Required (all mandatory): `-AffectedSystems`, `-OutageDate`, `-OutageTime`, `-Duration`, `-Purpose`

```powershell
& "<claude_skills>\outlook\maintenance\New-MaintenanceEmail.ps1" `
    -AffectedSystems "GP","RPS" `
    -OutageDate "Saturday, June 14, 2026" `
    -OutageTime "10:00 PM – 12:00 AM PST" `
    -Duration "2 hours" `
    -Purpose "Scheduled server patching and security updates"
```

---

## `/newuser` — New-account onboarding email

Generates the new-hire account email. The skill first checks **SWSD tickets** for a new-hire /
new-account setup ticket; if none exists it stops. It pulls the employee name from the ticket's
First/Last name fields (used exactly as-is, no spelling/casing correction) and fills missing
fields (title, location, email) from **Microsoft 365**.

**Command:** [commands/newuser.md](commands/newuser.md) · **Script:** [outlook/newhire/New-NewHireEmail.ps1](outlook/newhire/New-NewHireEmail.ps1)

**Signature**

```
New-NewHireEmail.ps1 -EmployeeName [-Position] [-OfficeLocation] [-StartDate]
    [-PhoneExtension] [-VoicemailPin] [-Badge] [-Keys] [-ComputerEquip]
    [-Username <string>] [-TempPassword <string>] [-HasZAC] [-ZACExtension <string>]
```

| Parameter        | Notes                                                                                                  |
|------------------|--------------------------------------------------------------------------------------------------------|
| `-EmployeeName`  | **Required.** Name exactly as it appears on the ticket.                                                 |
| `-Username`      | `first.last`, lowercase, letters/numbers/dots only (e.g. `tayna.garcia`). Auto-derived if omitted.      |
| `-TempPassword`  | Temporary password shown in the email. **If omitted, a random policy-compliant password is generated.** |
| `-HasZAC`        | Switch. Adds a ZAC / Zultys credentials section. Use when the ticket requests ZAC/Zultys/softphone.     |
| `-ZACExtension`  | Phone extension for the ZAC section. Defaults to `N/A`.                                                 |
| others           | Any field that can't be filled should be `N/A`. Leave the Accounts Created table blank unless specified.|

```powershell
& "<claude_skills>\outlook\newhire\New-NewHireEmail.ps1" `
    -EmployeeName "Tayna Garcia" `
    -Position "Warehouse Associate" `
    -OfficeLocation "RANDYS (WA1)" `
    -StartDate "Monday, June 16, 2026" `
    -PhoneExtension "5123" `
    -VoicemailPin "1234" `
    -ComputerEquip "Dell Latitude laptop, dock, 2x monitors" `
    -Badge "Issued" -Keys "N/A" `
    -Username "tayna.garcia" `
    -HasZAC -ZACExtension "5123"
```

> **Security:** never pass or commit a shared/predictable password. Omit `-TempPassword` to let
> the script generate a unique one, or pass a freshly generated value per user.

**Office location formatting:** `[Brand] ([Code])` using the code→brand table in
[commands/newuser.md](commands/newuser.md). If a code isn't in the table (e.g. `TX1`, `KY1`),
use only the shorthand code.

---

## `/terms` — Account termination / deactivation email

Generates the termination email. The skill first checks **SWSD tickets** for a deactivation /
termination ticket; if none exists it stops. It then enriches the record via:

1. **Active Directory / Microsoft Graph** — `Get-MgUser`, trying the ticket email first, then
   falling back to `firstname.lastname@rpsinc.ringpinion.com`. (See [commands/terms.md](commands/terms.md)
   for the exact lookup; requires the `Microsoft.Graph.Users` module and `User.Read.All` scope.)
2. **Email-signature fallback** — if AD lookups fail, search the user's sent mail via M365 and
   scrape a signature for title/location/extension.
3. If nothing is found, treat them as a non-computer employee: `Position`/`OfficeLocation` = `N/A`,
   email-related fields `N/A`. A valid SWSD ticket is still required.

**Command:** [commands/terms.md](commands/terms.md) · **Script:** [outlook/terms/New-TermedEmail.ps1](outlook/terms/New-TermedEmail.ps1)

**Signature**

```
New-TermedEmail.ps1 -EmployeeName [-Position] [-OfficeLocation] [-TermedDate]
    [-EmailDelegate] [-PhoneForward] [-VoicemailPin] [-Badge] [-Keys] [-ComputerEquip]
    [-AccountDeleted] [-Accounts <string[]>] [-HasM365]
```

| Parameter      | Notes                                                                                                       |
|----------------|-------------------------------------------------------------------------------------------------------------|
| `-EmployeeName`| **Required.**                                                                                               |
| `-Accounts`    | String array of accounts explicitly named in the ticket (e.g. `-Accounts "Wrike","QuickBooks"`). Omit if none. Do **not** pass a full default list. |
| `-HasM365`     | Switch. Prepends "Microsoft 365 / Active Directory" to the accounts list. Set when the user was found in O365/AD. |
| others         | Unfillable fields = `N/A`. Leave the Deactivated Accounts table blank unless the ticket specifies accounts.  |

```powershell
& "<claude_skills>\outlook\terms\New-TermedEmail.ps1" `
    -EmployeeName "Jordan Lee" `
    -Position "Account Manager" `
    -OfficeLocation "ICON (CA3)" `
    -TermedDate "Friday, June 12, 2026" `
    -EmailDelegate "manager@randysww.com" `
    -PhoneForward "5100" `
    -VoicemailPin "N/A" `
    -Badge "Returned" -Keys "Returned" -ComputerEquip "Returned" `
    -AccountDeleted "Friday, June 12, 2026" `
    -Accounts "Wrike","QuickBooks" `
    -HasM365
```

Address the finished email to the **requestor** of the ticket. Office-location formatting is the
same code→brand table as `/newuser`.

---

## Output & sending

1. The script writes a `.eml` to its output folder (see the table above) and opens it in Outlook.
2. Review the draft, set the **To** recipient, and send from Outlook.
3. Output folders are **git-ignored** ([.gitignore](.gitignore)) because the generated `.eml`
   files contain PII (names, extensions, voicemail PINs, temporary passwords). Don't commit them.

## Requirements

- Windows with Outlook installed (handles the `.eml` Compose window).
- PowerShell 5.1+.
- For `/newuser` and `/terms`: access to **SWSD** tickets (via the SWSD MCP) and **Microsoft 365 / Graph**.
  `/terms` AD lookups need the `Microsoft.Graph.Users` module:
  `Install-Module Microsoft.Graph.Users -Scope CurrentUser -Force`.
- The brand assets in [resources/](resources/) (`randys_header.jpg`, `update_rps.png`).
