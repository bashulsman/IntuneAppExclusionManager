# Intune App Exclusion Manager

A PowerShell **GUI tool** for bulk-managing exclusion assignments on Intune Windows apps.

Select apps in a color-coded grid and add one or more Entra ID groups as **Excluded** for the
`Required`, `Available` and `Uninstall` intents — across dozens of apps in one go, without
clicking through every app in the Intune portal.

![Intune App Exclusion Manager](screenshot.png)

## Why?

Excluding a group (e.g. a "Modern Workplace" pilot group) from *every* app assignment in a
tenant is painful in the Intune portal: each app means opening the assignment blade three
times (Required / Available / Uninstall) and adding the exclusion by hand.

This tool does it in bulk — and it is **strictly additive**: existing assignments, assignment
filters and install settings are always preserved, never replaced or removed.

## Features

- **Connect / Disconnect** buttons — sign in to Microsoft Graph interactively; disconnect to
  switch to another account or tenant (handy for MSPs managing multiple client tenants)
- **Load / Re-check apps** — loads all Windows apps *with their live assignments* in one paged
  call. Press it again at any time to re-check after changes made outside the tool (portal,
  colleagues, other scripts)
- **Exclusion status per app**, color-coded in the grid:
  - 🟩 **Complete** — all exclusions already set
  - 🟨 **Partial** — some set (the *Already set* column shows exactly which, e.g. `UG: req,avail | DA: req`)
  - 🟥 **None** — no exclusions for these groups yet
- **Editable group list** — prefilled with two example groups; add or remove any Entra ID group
- **Intent checkboxes** — choose any combination of Required / Available / Uninstall
- **Preview mode (WhatIf)** — ON by default; logs exactly what *would* be added without writing
  anything
- **Idempotent** — existing exclusions are detected and skipped, never duplicated. Running the
  tool twice is safe
- **Live row refresh** — after every successful update the row is re-checked against Graph, so
  the grid shows reality, not an assumption
- **Filter box** + Select all / Select none (Select all only selects the *filtered* rows — e.g.
  filter on `Partial` and select all of those at once)
- **Timestamped log panel** with a final Updated / Skipped / Failed summary

## Requirements

| Requirement | Details |
|---|---|
| OS | Windows (the GUI uses WPF) |
| PowerShell | Windows PowerShell 5.1 or PowerShell 7+ |
| Module | [`Microsoft.Graph.Authentication`](https://www.powershellgallery.com/packages/Microsoft.Graph.Authentication) |
| Graph permissions | `DeviceManagementApps.ReadWrite.All`, `Group.Read.All` (delegated) |
| Intune role | An account allowed to manage app assignments (e.g. Intune Administrator) |

Install the module:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
```

## Usage

```powershell
.\IntuneAppExclusionManager.ps1
```

1. **Connect** — sign in with an account that can manage Intune app assignments. An existing
   valid Graph session is reused silently (no second login prompt).
2. **Load / Re-check apps** — the grid fills with every Windows app in the tenant
   (Win32, MSI, WinGet, Microsoft Store, M365 Apps, Edge, AppX/MSIX, web apps) and its
   current exclusion status.
3. Adjust the **group list** and **intents** on the left if needed.
4. Tick the **Sel** checkbox on the apps you want to modify (or use *Select all* / the filter).
5. Click **Update selected**.
   - With *Preview only (WhatIf)* checked, the log shows what would be added — nothing is written.
   - Untick it and confirm the dialog to apply for real.

> **Tip:** do a first run with *Preview only* enabled and review the log before writing anything.

## How it works (and why it's safe)

The Microsoft Graph `mobileApps/{id}/assign` action **replaces the full assignment set** of an
app — there is no "add a single assignment" endpoint. Posting only the new exclusions would
wipe every existing assignment.

This tool therefore uses a careful read-modify-write per app:

1. `GET /deviceAppManagement/mobileApps/{id}/assignments` — fetches the **live** assignment
   list immediately before writing (not cached data from the overview)
2. Rebuilds every existing assignment into the payload as-is — same intent, same target
   (including assignment filters) and same settings (install deadlines, notifications,
   delivery optimization, restart grace periods, ...)
3. Appends **only the missing** exclusion assignments
   (`#microsoft.graph.exclusionGroupAssignmentTarget`)
4. `POST .../assign` with existing + new together

Because assignments are re-fetched immediately before each write, the window for overwriting a
concurrent change made by someone else is very small — but for large bulk runs on a production
tenant, prefer a quiet moment.

## Good to know: user vs. device group exclusions

Intune only honors an exclusion when the **excluded group type matches the included group
type** for that assignment:

- A **user group** exclusion only takes effect against **user group** includes
- A **device group** exclusion only takes effect against **device group** includes
- Mixed-type exclusions are accepted by the portal/API but **silently ignored**

That's why the default configuration excludes *both* a user group (`AAD_UG_...`) and a device
group (`AAD_DA_...`) — together they cover the app regardless of how each assignment is
targeted. Adjust the group names in the left panel (or the `$ExcludeGroupNames` prefill in the
script) to match your own naming convention.

## Troubleshooting

**I get a second login prompt after connecting**
The tool validates the session right after sign-in specifically to avoid this. If it still
happens, the most common cause is multiple side-by-side versions of
`Microsoft.Graph.Authentication` (the tool warns about this in the log at startup). Clean up:

```powershell
Get-InstalledModule Microsoft.Graph.Authentication -AllVersions
Uninstall-Module Microsoft.Graph.Authentication -AllVersions
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
```

**"Group 'X' NOT found in Entra ID"**
Group names are matched on exact `displayName`. Check spelling/spaces and that you are
connected to the right tenant.

**Out-of-the-box groups don't apply to some apps**
See *user vs. device group exclusions* above — the exclusion may be present but ignored
because the group type doesn't match the include type of that assignment.

**The session expired mid-run**
The tool detects this on *Load* and *Update*, resets to disconnected state and tells you to
reconnect. Nothing half-written: each app is updated in a single atomic `assign` call.

## Files

| File | Description |
|---|---|
| `IntuneAppExclusionManager.ps1` | The GUI tool (single file, no other dependencies besides the Graph module) |
| `screenshot.png` | Screenshot used in this README |

## Disclaimer

Test in a non-production tenant (or with *Preview only* enabled) before running against
production. Provided as-is, without warranty of any kind — review the code before running it
with write permissions in your tenant.

## License

MIT
