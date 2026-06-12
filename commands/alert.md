Generate a company alert email for $ARGUMENTS.

Determine the alert type from the user's request — Maintenance, Outage, or Update — then collect the required fields below. If any required field is missing, ask before proceeding.

**Path resolution:** All paths below are relative to the `claude_skills` root folder. Ask the user for the location of `claude_skills` if not already known, then substitute it for `<claude_skills>` throughout.

Use the generation script at: `<claude_skills>\outlook\alerts\New-AlertEmail.ps1`

The script automatically opens the .eml in an Outlook Compose window via Start-Process. Do NOT run a separate Start-Process or any other open command after the script.

---

## Type: Maintenance

**Required fields:**
- `-AffectedSystems` — one or more systems/services (e.g. `"GP","RPS"`)
- `-OutageDate` — date of maintenance window (e.g. `"Saturday, June 7, 2026"`)
- `-OutageTime` — start time and timezone (e.g. `"10:00 PM – 12:00 AM PST"`)
- `-Duration` — expected length (e.g. `"2 hours"`)
- `-Purpose` — reason for maintenance (e.g. `"Scheduled server patching"`)

**Example:**
```powershell
& "<claude_skills>\outlook\alerts\New-AlertEmail.ps1" `
    -Type Maintenance `
    -AffectedSystems "GP","RPS" `
    -OutageDate "Saturday, June 14, 2026" `
    -OutageTime "10:00 PM – 12:00 AM PST" `
    -Duration "2 hours" `
    -Purpose "Scheduled server patching and security updates"
```

---

## Type: Outage

**Required fields:**
- `-AffectedSystems` — one or more systems/services currently down
- `-ETA` — estimated restoration time, or `"TBD"` if unknown

**Example:**
```powershell
& "<claude_skills>\outlook\alerts\New-AlertEmail.ps1" `
    -Type Outage `
    -AffectedSystems "RPS","VPN" `
    -ETA "TBD"
```

---

## Type: Update

**Required fields:**
- `-AppName` — application name (e.g. `"RPS"`)
- `-Version` — new version number (e.g. `"4.72.2.0"`)
- `-Changes` — array of change descriptions (one per item)
- `-UpdateSteps` — array of numbered update steps (one per item)

**Optional flags:**
- `-IsRPS` — use instead of `-AppName` and `-UpdateSteps` when the application is RPS. Automatically sets the app name to "RPS", populates the standard update steps, embeds the Run dialog screenshot, and adds the "RPS - SVAZTSS001" remote launcher notice. Only `-Version` and `-Changes` are needed.

**Example (RPS) — only version and changes required:**
```powershell
& "<claude_skills>\outlook\alerts\New-AlertEmail.ps1" `
    -Type Update `
    -Version "4.72.2.0" `
    -Changes "LTL Freight Rate Call API - updated values for TRUCK FREIGHT rating","In case of rating failure, fall back to LTL Freight table lookup" `
    -IsRPS
```

**Example (non-RPS app):**
```powershell
& "<claude_skills>\outlook\alerts\New-AlertEmail.ps1" `
    -Type Update `
    -AppName "Great Plains" `
    -Version "18.5" `
    -Changes "Fixed payroll calculation rounding issue" `
    -UpdateSteps "Close Great Plains","Contact IT to schedule the update"
```

---

## Output

All files are saved to: `<claude_skills>\outlook\alerts\notices\`
