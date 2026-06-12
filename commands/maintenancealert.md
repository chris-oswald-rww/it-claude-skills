Generate a scheduled maintenance alert email for $ARGUMENTS.

**Path resolution:** All paths below are relative to the `claude_skills` root folder. Ask the user for the location of `claude_skills` if not already known, then substitute it for `<claude_skills>` throughout.

Steps:
1. Extract the following fields from the information provided. If any required field is missing, ask the user before proceeding.
2. Run the generation script at `<claude_skills>\outlook\maintenance\New-MaintenanceEmail.ps1` with the collected fields.
3. Export the completed file to `<claude_skills>\outlook\maintenance\notices\`.
4. The generation script automatically opens the .eml in an Outlook Compose window via Start-Process. Do NOT run a separate Start-Process or any other open command after the script — doing so opens a second window.

Required Fields:

- AffectedSystems — one or more systems/services affected (comma-separated if multiple)
- OutageDate — the date of the maintenance window (e.g. "Saturday, June 7, 2026")
- OutageTime — the start time and time zone (e.g. "10:00 PM – 12:00 AM PST")
- Duration — expected length of the outage (e.g. "2 hours")
- Purpose — reason for the maintenance (e.g. "Scheduled server patching and security updates")

PowerShell Invocation Format:

& "<claude_skills>\outlook\maintenance\New-MaintenanceEmail.ps1" `
    -AffectedSystems "System1","System2" `
    -OutageDate "DATE" `
    -OutageTime "TIME" `
    -Duration "DURATION" `
    -Purpose "PURPOSE"
