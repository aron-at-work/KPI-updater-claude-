# Damac Bay 2 - Weekly KPI Updater

Updates the three weekly KPI workbooks from the Primavera P6 export:

1. `DB2_MEP_1st_2nd_Fix_KPI_Rev03_PerTower_Planned_vs_Actual_<date>.xlsx`
2. `DB2_Rebar_KPI_Rev03_PerTower_Planned_vs_Actual_<date>.xlsx`
3. `DB2_Concrete_Casting_KPI_TypicalFloors_L02-Roof_Rev03_<date>.xlsx`

(The 4th file, "Bay 2 KPIs", is not handled - you do that one manually.)

## Every week

1. In P6: update progress to the Monday cutoff, **F9 schedule** and export the project as **XER**.
2. Start `DB2-KPI-Updater.exe`.
3. Choose the XER (a `.gz` or `.zip` of it also works), and the folder (or zip) with **last week's** three KPI files.
4. Leave *Report date* empty (it uses the Monday of the P6 data date) and press **Update KPI files**.
5. Open the output folder. You get the three updated workbooks, with the new date in the file name, and
   `Changes_and_Warnings_<date>.xlsx`.

> Open the new workbooks in Excel and click **Enable Editing**. Excel recalculates all formulas when
> the file opens, so numbers appear after Enable Editing (a Protected View preview shows blanks).

## What the app does

| Workbook | Update |
|---|---|
| MEP | Activity sheets (1F / 2F) refreshed from P6 (status, actual dates, % complete = 1 - remaining/original duration, earned = weight x %). Weekly sheet: new week's Actual %, Cum. Actual %, Cum. Variance. Monthly sheet: same for the current month. KPI Summary: data date, Planned %, Actual %, SPI. "Current period" yellow highlight moves to the new week / month. |
| Rebar, Concrete | Activities sheet refreshed from P6 (qty, status, actual dates, actual qty, forecast finish). Last week's "New this update" quantities are rolled into **Actual History** (history is locked, never recalculated). All `'Actual History'!$..:$..` formula ranges are extended. Data date and highlights are moved. Hard-typed values in the formula columns are replaced by the standard formula. |

P6 filters used (found by matching the existing files exactly):
* MEP: DB2-08 Type of Work = DB2-11 (MEP Works); DB2-11 MEP Access 02 = 1st Fix, 03 = 2nd Fix; DB2-12 Tower = TA / TB (none = Non-Tower).
* Concrete: resource "Concrete", WBS under *SUPER STRUCTURE FOR TYPICAL FLOORS*.
* Rebar: resource "Steel Reinforcement".

Rows follow **last week's file** (weights, baseline dates, zones stay as they are). New P6 activities that are
not in last week's file are reported in the Warnings sheet and are **not** added automatically, because their weights /
baseline dates are unknown.

## Getting the .exe (no Python needed on your PC)

GitHub builds the .exe for you in the cloud, for free:

1. Create a free account at github.com and press **New repository** (name `db2-kpi-updater`, set **Private**).
2. Unzip `DB2-KPI-Updater-source.zip`. In the new repository press **Add file > Upload files** and drag in **all
   the files and folders** (`app.py`, `db2kpi` folder, `requirements.txt`, `README.md`, ...). Press **Commit changes**.
3. The hidden `.github` folder is often skipped by the upload. Press **Add file > Create new file**, type the name
   `.github/workflows/build.yml` and paste the content of `build.yml` (included next to this README).
   Press **Commit changes**.
4. Open the **Actions** tab. The *Build Windows app* job runs for about 3 minutes. (If it did not start:
   choose it on the left and press **Run workflow**.)
5. Open the finished run, scroll to **Artifacts**, download **DB2-KPI-Updater**, unzip, and copy
   `DB2-KPI-Updater.exe` anywhere (USB stick, desktop). It is portable - nothing to install.

First start of an unsigned .exe may show a Windows SmartScreen message: **More info > Run anyway**.

If you do have Python on a Windows PC you can instead double-click `build_local.bat`.

## Command line

```
DB2-KPI-Updater.exe --xer "DAMAC BAY 2 - Updated Progress 141226.xer" --prev "C:\KPI\07 Dec 2026" --out "C:\KPI\14 Dec 2026"
```
