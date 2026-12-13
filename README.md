# Schedule Checker made in Excel VBA

An Excel tool that backs up a project schedule and checks it for common problems.

## What it does

- **Back Up Schedule:** saves a dated copy of the workbook to a Backups folder
- **Run Health Check:** highlights problems in red and adds a note in column G:
  - Missing owner
  - Finish date before start date
  - Overdue tasks that are not marked Done

## How to use it

1. Open `Schedule_Checker.xlsm` and click **Enable Content** if Excel asks.
2. Click **Run Health Check** to scan the schedule.
3. Click **Back Up Schedule** to save a dated copy.

The sample schedule has 5 planted problems so you can see the check work.

## How to restore a backup

1. Open the backup you want from the Backups folder.
2. Copy the schedule data (A1:F16).
3. Paste it into the main workbook and save.

## Files

- `Schedule_Checker.xlsm` – the workbook with the macros
- `ScheduleChecker.bas` – the VBA code as plain text
