# Room and Mail Management Scripts

PowerShell scripts for managing Exchange Online room mailboxes, distribution lists, shared mailboxes, forwarding rules, and room analytics.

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
- Exchange Online admin permissions

## Configuration

These scripts are designed to be environment-agnostic. You will be prompted for any required values such as:

- Admin email address / UPN
- Room mailbox identities
- Distribution list names
- Target mailbox addresses

No hardcoded API keys, tenant IDs, or domain names are included. Update room definitions in `SetupAndRunAnalysis.ps1` to match your organization's conference rooms.

## License

MIT
