# Universal ERP Data Migration Assistant

A Streamlit application for migrating and verifying Excel/CSV data between an old ERP and ERPNext.
It contains three independent engines that share one performance engine:

| Model | Purpose | Output files |
|---|---|---|
| **1. General Migration** | Map old columns into the ERPNext template | `ERPNext_Migration_Output.xlsx`, `ERPNext_Migration_Errors.xlsx` |
| **2. VLOOKUP Migration** | Retrieve values from the old file into the new ERP file | `VLOOKUP_Migration_Output.xlsx`, `VLOOKUP_Migration_Errors.xlsx` |
| **3. Comparison** | Verify old data against new data | `Old_Mismatched_Records.xlsx`, `New_Mismatched_Records.xlsx` |

---

## 1. What you need (one time)

| Requirement | Version | Download |
|---|---|---|
| Windows 10/11 | - | - |
| Python | 3.10 or newer | https://www.python.org/downloads/ (tick **"Add Python to PATH"**) |
| Git | any recent | https://git-scm.com/download/win |
| Internet | for the first install and for updates | - |

### Check what is already installed
Open **Command Prompt** (press `Win + R`, type `cmd`, press Enter) and run:

```
python --version
py --version
git --version
pip --version
```

* `python --version` or `py --version` must show **3.10 or higher** (for example `Python 3.12.4`).
  If it says "not recognized", install Python again and tick **Add Python to PATH**.
* `git --version` must show a version (for example `git version 2.45.0`).

---

## 2. First-time installation (team members)

### Step 1 - Get the project
Open Command Prompt in the folder where you want the app and run:

```
git clone <https://github.com/nvailabs/NEW_ERP.git>
cd erp_migration_assistant
```

(Replace `<YOUR-REPO-URL>` with the address given by the project owner.)

### Step 2 - Run the installer
Double-click **`install.bat`** in the project folder, or run:

```
install.bat
```

The installer does everything automatically:

1. Finds Python.
2. Creates a private environment (`venv` folder).
3. Installs the required packages.
4. Runs a self-test with the example data. It must say **ALL PASSED**.
5. Creates two desktop icons:
   * **ERP Migration Assistant** - starts the app
   * **Update ERP Migration Assistant** - gets the latest version

If any step shows **[ERROR]**, take a screenshot and send it to the project owner.

---

## 3. Daily use

1. Double-click the **ERP Migration Assistant** desktop icon.
2. A black window opens. **Keep it open** - it is the running application.
3. Your browser opens the app at `http://localhost:8501`.
4. When you finish, close the browser tab and the black window.

Alternative (without the icon): double-click `launch.bat` in the project folder.

---

## 4. Getting a new version

When the project owner says a new version is ready:

1. Double-click the **Update ERP Migration Assistant** desktop icon (or `update.bat`).
2. Wait for **UPDATE COMPLETE**.
3. Start the app from the **ERP Migration Assistant** icon as usual.

Rules:
* Do **not** edit files inside the app folder. Changes there block updates.
* Never commit company data. `.xlsx`, `.xlsm` and `.csv` files are ignored by Git on purpose.

---

## 5. Using the application

Choose a model in the left sidebar.

### Model 1 - General Migration
1. Upload the **old data file** and the **ERPNext template**.
2. For each file, check the sheet and the **header row** (auto-detected, you can change it).
3. Upload a **mapping file** (optional) or edit the mapping table on screen:
   `Old Column` -> `New Column`.
4. Click **Start migration**.
5. Review the verification checks, then download the two files.

### Model 2 - VLOOKUP Migration
1. Upload the **old file** and the **new ERP file**.
2. Choose the **old matching column** and the **new matching column** (for example `Employee ID` -> `employee_id`).
3. Choose one or more **retrieve pairs**: old column -> new target column.
4. Optional: upload a **value-mapping file** (old value -> new value) for records whose values were renamed.
5. Default behaviour: empty target cells are filled, populated cells are kept. Tick **Overwrite** to change this.
6. Click **Start VLOOKUP engine**, then download the two files.

### Model 3 - Comparison
1. Upload the **old file** and the **new file**.
2. Choose the **primary ID column** on each side.
3. Edit the **columns to compare** table (or upload a comparison mapping file).
4. Click **Start comparison**.
5. Download the old and new mismatch files. Each contains the complete original rows plus a `Reason` column.

### Mapping file format
A mapping file is a normal Excel/CSV file with headers in row 1.
First column = old name/value, second column = new name/value.

| Old Column | New Column |
|---|---|
| ID | employee_id |
| Name | employee_name |

### Important behaviour
* Nothing is silently dropped. Every source record is in the output or in an error report.
* Duplicate or empty IDs are never matched arbitrarily - they are flagged for review.
* `101`, `101.0` and `"101"` are treated as the same ID. `"00123"` and `123` are different.
* Excel error cells (`#REF!`, `#N/A`, ...) are copied unchanged and listed in the error report.
* **Download buttons stay disabled until every verification check passes.**
* No row/column/cell limits are imposed. Real limits are Excel's file format (1,048,576 rows) and your memory.
  Outputs above the Excel row limit are written as CSV instead of being cut off.

---

## 6. Running everything manually from the terminal

Use this if the `.bat` files are not available (or on macOS/Linux).

### Windows (Command Prompt), from the project folder
```
:: 1. check versions
python --version
git --version

:: 2. create the private environment (once)
python -m venv venv

:: 3. activate it
venv\Scripts\activate

:: 4. install packages (once, and after updates)
pip install -r requirements.txt

:: 5. self-test - must end with ALL PASSED
python tests\test_models.py

:: 6. optional speed test with 150,000 generated rows
python tests\scale_test.py 150000

:: 7. start the application
streamlit run app.py
```

### macOS / Linux
```
python3 --version
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
python tests/test_models.py
streamlit run app.py
```

### Useful options
```
streamlit run app.py --server.port 8502     # use another port if 8501 is busy
streamlit run app.py --server.headless true # do not open the browser automatically
```
To stop the app: press `Ctrl + C` in the terminal.

### Manual update
```
git pull --ff-only
venv\Scripts\activate
pip install -r requirements.txt
python tests\test_models.py
```

---

## 7. Project owner: publishing the project and changes

### First time
```
git init
git add .
git commit -m "Initial version"
git branch -M main
git remote add origin <YOUR-REPO-URL>
git push -u origin main
```

### Every time you change something
```
:: test first - must end with ALL PASSED
venv\Scripts\python tests\test_models.py

git add .
git commit -m "Short description of the change"
git push
```
Then tell the team: **"New version - click Update."**

### Recreate the desktop icons (if deleted)
```
powershell -ExecutionPolicy Bypass -File create_shortcut.ps1
```

---

## 8. Troubleshooting

| Problem | Fix |
|---|---|
| `python` is not recognized | Reinstall Python and tick **Add Python to PATH**, then open a new Command Prompt |
| `install.bat` says package installation failed | Check the internet connection and run `install.bat` again |
| Self-test FAILED | Do not use the app. Send a screenshot to the project owner |
| Browser does not open | Open `http://localhost:8501` manually |
| "Port 8501 is already in use" | Close the other app window, or run `streamlit run app.py --server.port 8502` |
| `update.bat`: update failed | Someone edited files in the app folder. Ask the project owner for help |
| `update.bat`: not a git folder | The folder was not created with `git clone`. Ask for the clone command |
| Upload is rejected as too large | Raise `maxUploadSize` in `.streamlit/config.toml` (currently 5000 MB) |
| Out-of-memory error on a huge file | Close other programs, or split the file. Files are read fully into memory |
| Download buttons are greyed out | A verification check failed. Read the red messages under **Verification** |
| Desktop icon missing | Run the `create_shortcut.ps1` command in section 7 |

---

## 9. Project structure

```
erp_migration_assistant/
|-- app.py                  Streamlit user interface
|-- erp_migration/
|   |-- common.py           File reading, header detection, value cleaning
|   |-- perf.py             Shared performance engine (progress, speed, memory)
|   |-- writer.py           Output writing and verification
|   |-- model1.py           General Migration engine
|   |-- model2.py           VLOOKUP Migration engine
|   `-- model3.py           Comparison engine
|-- tests/
|   |-- test_models.py      Self-test using the examples from the specification
|   `-- scale_test.py       Large-file speed test
|-- install.bat             First-time installation
|-- launch.bat              Start the application
|-- update.bat              Get the latest version
|-- create_shortcut.ps1     Creates the desktop icons
|-- requirements.txt        Python packages
|-- .streamlit/config.toml  Upload-size settings
`-- TEAM_GUIDE.md           Short guide for the team
```
