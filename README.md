# Teams Voice Inventory

PowerShell script that exports all **Microsoft Teams Auto Attendants** and **Call Queues** to a single Excel file. At a glance, you can see:

- which resource accounts (and phone numbers) are linked to each Auto Attendant and Call Queue;
- which Auto Attendants forward to a Call Queue (and the reverse: which Auto Attendants call a given Call Queue);
- where each Auto Attendant menu option goes, per call flow (default, after hours, holidays);
- where a Call Queue goes on overflow, timeout and when no agents are available;
- which Auto Attendants or Call Queues have no resource account, and which Call Queues are not used by any Auto Attendant.

The script uses **only the Teams PowerShell module**. No Microsoft Graph API calls are made.

## Requirements

- PowerShell 5.1 or PowerShell 7
- Module [`MicrosoftTeams`](https://www.powershellgallery.com/packages/MicrosoftTeams)
- Module [`ImportExcel`](https://www.powershellgallery.com/packages/ImportExcel) (optional; without it the script falls back to CSV files). Excel does not need to be installed.
- An account with read access to the Teams voice configuration, for example the *Teams Communications Support Specialist* or *Teams Administrator* role

```powershell
Install-Module MicrosoftTeams -Scope CurrentUser
Install-Module ImportExcel    -Scope CurrentUser
```

## Usage

```powershell
# Connects to Teams itself (interactive sign-in) and writes to .\TeamsVoiceExport_<date>
.\Export-TeamsVoiceInventory.ps1

# Custom output folder, and you are already connected via Connect-MicrosoftTeams
.\Export-TeamsVoiceInventory.ps1 -OutputPath C:\Temp\TeamsExport -SkipConnect
```

| Parameter      | Description                                                    |
|----------------|----------------------------------------------------------------|
| `-OutputPath`  | Folder for the result. Defaults to `.\TeamsVoiceExport_<date>` |
| `-SkipConnect` | Skip `Connect-MicrosoftTeams` if you are already connected     |

## Output

The script creates `TeamsVoiceInventory_<date>.xlsx` with four worksheets:

| Worksheet        | Contents                                                                                                   |
|------------------|------------------------------------------------------------------------------------------------------------|
| `Summary`        | Totals and points of attention                                                                             |
| `AutoAttendants` | One row per Auto Attendant: resource account, phone number, linked Call Queues and Auto Attendants         |
| `CallQueues`     | One row per Call Queue: resource account, phone number, calling Auto Attendants, overflow/timeout targets  |
| `AA_Links`       | One row per Auto Attendant menu option, with the target and that target's resource accounts and numbers    |

Without the `ImportExcel` module, the script writes `AutoAttendants.csv`, `CallQueues.csv` and `AA_Links.csv` instead (`;`-separated, UTF-8).

## How it works

- `Get-CsAutoAttendant` and `Get-CsCallQueue` return at most 100 results per call. The script pages through the results with `-First` and `-Skip`, so large tenants are retrieved completely.
- An Auto Attendant menu option points to its target through the ObjectId of the target's resource account. The script looks that ObjectId up among the resource accounts of all Call Queues and Auto Attendants, which makes the link visible.
- Phone numbers are assigned to the resource account in Teams. The script reads them from `Get-CsOnlineApplicationInstance`.

## Notes

- The export contains data from your own tenant (UPNs, phone numbers). **Do not commit export files to GitHub.** The included `.gitignore` excludes them.
- Read-only: the script does not change anything in your tenant.

## License

[MIT](LICENSE)
