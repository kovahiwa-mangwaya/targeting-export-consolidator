# Targeting export consolidation

This tool combines targeting Excel exports into one workbook per TA. It keeps
one record per external household code within each TA and creates sheets for
reviewing changes, repeated form codes, and phone-number warnings.

## What you need

- Windows and Python 3.8 or newer. Install Python from
  https://www.python.org/downloads/ and select **Add Python to PATH** during
  installation.
- An internet connection to install the `openpyxl` dependency.
- The `consolidate_targeting.py` and `requirements.txt` files.
- The targeting `.xlsx` exports, organized into one folder per TA inside
  `RAW_DATA`:

  ```text
  EXPORTED FILES\
      consolidate_targeting.py
      requirements.txt
      RAW_DATA\
          TA KAPENI\
              export1.xlsx
              export2.xlsx
          TA LUNDU\
              export3.xlsx
      CONSOLIDATED\  (created when you run the program)
  ```

Share the script and requirements file with your friends. Share household data
only with people authorized to access it; they can also use their own exports.
They do not need a copy of your `.venv` folder.

## First-time setup

### 1. Install Python

If Python is not installed, open PowerShell and run this command to download
and install Python 3.12 using Windows Package Manager:

```powershell
winget install --id Python.Python.3.12 --exact
```

Follow any installation prompts, then close and reopen PowerShell. If `winget`
is not available, download and install Python from
https://www.python.org/downloads/ instead; select **Add Python to PATH**.

Check that Python is available:

```powershell
py -3 --version
```

If `py` is not available, try `python --version`.

### 2. Install the project dependency

Copy the script and `requirements.txt` to your computer. Open PowerShell and
change to the folder containing them. For example:

```powershell
cd "C:\Users\YourName\Downloads\EXPORTED FILES"
```

Create and activate a virtual environment, then download and install the
dependency:

```powershell
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

If `py` is not available, use `python -m venv .venv` instead. If PowerShell
blocks activation, install and run without activation:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe consolidate_targeting.py RAW_DATA -o CONSOLIDATED -d "Blantyre"
```

## Run the consolidation

In the same PowerShell window, from the folder containing the script, run:

```powershell
python consolidate_targeting.py RAW_DATA -o CONSOLIDATED -d "Blantyre"
```

If using a new terminal, first return to the folder and activate the virtual
environment again:

```powershell
cd "C:\Users\YourName\Downloads\EXPORTED FILES"
.\.venv\Scripts\Activate.ps1
```

Replace `Blantyre` with your district name. The program creates a
`CONSOLIDATED` folder with one Excel workbook per TA and a summary workbook.
The source exports are not modified.

**Important:** Running consolidation again overwrites the generated workbooks,
including any review decisions you typed into them. Save a separate copy first.
Close output workbooks in Excel before running the program.

## Review the output

- **Review** lists differing copies of the same external household code. The
  script keeps the copy with the latest export timestamp in its filename.
  Check entries marked for same-day confirmation carefully.
- **Duplicate_formCodes** lists households sharing an original form code.
- **Phone_flags** lists phone or payment account values to check. A warning
  does not necessarily mean a value is wrong.
- The district summary workbook lists totals, cross-TA household codes, and
  files that could not be read.

To remove a household listed in **Duplicate_formCodes**, type `REMOVE` in its
decision cell, save the workbook, close Excel, and run:

```powershell
python consolidate_targeting.py CONSOLIDATED --apply
```

This creates a separate `_clean.xlsx` copy of each workbook with removal
decisions; it does not overwrite the original workbook or update the summary.
Apply decisions before running consolidation again.

To leave the virtual environment when finished, run `deactivate`.
