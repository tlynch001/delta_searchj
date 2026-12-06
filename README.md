# Delta Arizona price tracker

A PowerShell script that looks up Delta round trips from Jacksonville (JAX) to Tucson (TUS) and appends the ones that fit your rules to a CSV file. Run it by hand, or let Windows Task Scheduler run it several times a day. Each run adds rows. It does not replace the file.

## What gets saved

A fare is saved only when all of these are true:

- The airline on every flight is Delta
- The round trip is under $600
- Each direction stops only once, and that stop is Atlanta
- The Atlanta layover is under 2 hours on the way out and on the way back

The dates are fixed:

| Depart | Return |
| --- | --- |
| February 27, 2027 | March 6, 2027 |
| February 28, 2027 | March 7, 2027 |

The return is seven days after the departure. If nothing qualifies, the CSV is left unchanged and the log says why nearby Delta flights were skipped.

## Where the file goes

`I:\OneDrive\Delta_Arizona_Price_Tracking.csv`

A log is written beside it:

`I:\OneDrive\Delta_Arizona_Price_Tracking.log`

The I: drive has to be available. Times in the flight columns are local to the airport. A Tucson arrival is Arizona time, not Eastern.

## Cabin

You asked for Delta Main. Google Flights, which is where the prices come from, lists these as economy and does not say whether a fare is Main or Basic Economy. The Cabin column says `Economy (confirm Main on delta.com)`. Open the search link in that row, or check the same flights on delta.com, before you buy.

## Run it once

Microsoft Edge or Google Chrome has to be installed. No extra modules.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\path\to\Get-DeltaArizonaFares.ps1
```

Edge opens in the background for a minute or two. You do not sign in. When it finishes, new matching rows are at the bottom of the CSV.

To write somewhere else for a test:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\path\to\Get-DeltaArizonaFares.ps1 -CsvPath C:\Temp\Delta_Arizona_Price_Tracking.csv
```

## Run it on a schedule

From this folder, in PowerShell:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Register-DeltaPriceTask.ps1
```

That creates a task named **Delta Arizona price check**. It runs at 7:30 AM, 12:30 PM, and 6:30 PM every day while you are logged on. The computer has to be awake.

To remove the task:

```powershell
Unregister-ScheduledTask -TaskName 'Delta Arizona price check' -Confirm:$false
```

## What a saved row looks like

On December 6, 2026, the February 27 trip had one match and the February 28 trip did not.

- **$556**, Delta, economy
- Out: DL2720 Jacksonville to Atlanta, DL1251 Atlanta to Tucson. Departs 5:50 PM, arrives Tucson 11:09 PM. Atlanta layover 110 minutes (1 hour 50 minutes).
- Back on March 6: DL775 Tucson to Atlanta, DL2315 Atlanta to Jacksonville. Departs Tucson 1:46 PM, arrives Jacksonville 9:40 PM. Atlanta layover 82 minutes (1 hour 22 minutes).
- February 28 Delta options through Atlanta were $699, $699, and $1,089, so nothing was added for that date.

Prices move. That check is an example of a row, not a fare you can still buy at that price.
