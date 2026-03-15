# Room and Mail Management Scripts

PowerShell scripts for managing Exchange Online room mailboxes, distribution lists, shared mailboxes, forwarding rules, and room analytics.

---

> **⚠️ IMPORTANT SECURITY NOTICE**
>
> This repository is provided as a framework and template. No sensitive information, credentials, API keys, tokens, or company-specific configurations are included. You will need to provide your own values for all authentication and environment-specific parameters before the scripts will function.
>
> The author does not accept responsibility for the handling, storage, or disclosure of any information deemed sensitive or confidential by your organization. For professional consultation and guided implementation, contact **nijelaggs@gmail.com** to schedule a call.

---

## Scripts

| Script | Description |
|--------|-------------|
| `Adding Send on Behalf.ps1` | Grants "Send on Behalf" permissions on a mailbox to a specified user. |
| `Allow room conflicts.ps1` | Configures room mailboxes to allow or disallow booking conflicts with interactive prompts. |
| `Distribuition List Management.ps1` | Full distribution list management tool - create, view, add/remove members, bulk operations, and export membership. |
| `Forwarding Rules` | Checks for auto-forwarding rules on mailboxes to identify potential data exfiltration or misconfiguration. |
| `Get a list of Rooms in your organization.ps1` | Lists all room mailboxes in your Exchange Online organization with details. |
| `Mailbox Manangement.ps1` | Shared mailbox permission management - grant Full Access and Send As permissions to multiple users. |
| `Manage Room Conflicts.ps1` | View and manage conflict settings for room mailboxes. |
| `SetupAndRunAnalysis.ps1` | Room utilization analytics tool - collects booking data and generates an interactive HTML dashboard with usage statistics. |
| `Update Room Finder.ps1` | Updates room finder distribution lists to ensure rooms appear correctly in Outlook's room finder. |

## Prerequisites

- PowerShell 5.1 or later
- **ExchangeOnlineManagement** module
- **Microsoft.Graph.Authentication**, **Microsoft.Graph.Calendar**, **Microsoft.Graph.Users** modules (for `SetupAndRunAnalysis.ps1`)
- Exchange Online admin permissions

## Configuration — Lines to Update

Every line in the scripts requiring customization is marked with an `# UPDATE:` comment. Search for them:

```powershell
Get-ChildItem *.ps1 | ForEach-Object { Select-String -Path $_.FullName -Pattern "# UPDATE:" } | Format-Table Filename, LineNumber, Line
```

### SetupAndRunAnalysis.ps1 — Required Configuration

| Line(s) | What to Configure |
|---------|-------------------|
| 2 | Script header — your location names |
| 70-71 | `$location1Rooms` — your first office's room mailbox emails, names, and capacities |
| 95-115 | `$location2Rooms` — your second office's room mailbox emails, names, and capacities |
| 119-122 | `$allRooms` — map your location names to room arrays |
| 1471 | Output filename prefix — your company name |

All other scripts prompt interactively for mailbox identities, email addresses, and distribution list names.

## Contact

For professional assistance with implementation, customization, or troubleshooting, contact **nijelaggs@gmail.com**. Setup consultations are available via scheduled call.

## License

MIT
