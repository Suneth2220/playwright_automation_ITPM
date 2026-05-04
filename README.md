# IT23225688 — Playwright Automation Test Runner

A **Playwright-based automation script** that reads test cases from an Excel file (`IT23225688.xlsx`), executes them against the [PixelsSuite Chat Translator](https://www.pixelssuite.com/chat-translator) web application, and writes the **Actual Output** and **Pass/Fail status** back into the same Excel file.

---

## 📋 Table of Contents

- [Prerequisites](#prerequisites)
- [Installation](#installation)
- [Project Structure](#project-structure)
- [Excel File Format](#excel-file-format)
- [Running the Script](#running-the-script)
- [Command-Line Arguments](#command-line-arguments)
- [Understanding the Output](#understanding-the-output)
- [Troubleshooting](#troubleshooting)

---

## Prerequisites

Make sure the following are installed on your system before running the script:

| Requirement | Version | Notes |
|---|---|---|
| **Python** | 3.10 or newer | Required for type-union syntax (`str \| None`) |
| **pip** | Latest | Package installer |
| **Chromium browser** | Auto-installed | Installed by Playwright |

---

## Installation

### Step 1 — Place the Files

Ensure both files are in the same directory:

```
IT23225688/
├── IT23225688.py
├── IT23225688.xlsx
└── README.md
```

### Step 2 — Create a Virtual Environment (Recommended)

```bash
# Create virtual environment
python -m venv venv

# Activate it — Windows (PowerShell)
.\venv\Scripts\Activate.ps1

# Activate it — Windows (Command Prompt)
.\venv\Scripts\activate.bat
```

### Step 3 — Install Python Dependencies

```bash
pip install playwright openpyxl
```

### Step 4 — Install Playwright Browsers

```bash
playwright install chromium
```

> **Note:** This downloads the Chromium browser binary (~170 MB). It only needs to be done once.

---

## Project Structure

```
IT23225688/
│
├── IT23225688.py          # Main automation script
├── IT23225688.xlsx        # Excel test case file (input + results)
└── README.md              # This file
```

---

## Excel File Format

The script auto-detects headers. Your Excel sheet (`IT23225688.xlsx`) should follow this structure:

| TC ID | Input (Singlish) | Expected Output (Sinhala) | Actual Output | Status |
|-------|-----------------|--------------------------|---------------|--------|
| TC001 | mama gena yanna | මම ගෙන යන්න | *(auto-filled)* | *(auto-filled)* |
| TC002 | kohomada | කොහොමද | *(auto-filled)* | *(auto-filled)* |

### Supported Column Name Variants

The script is flexible and recognises these header name variants automatically:

| Column | Accepted Names |
|--------|---------------|
| **Input** | `Input`, `Singlish Input`, `Singlish`, `Test Input`, `Source`, `Sentence`, `Text` |
| **Expected Output** | `Expected output`, `Expected Output`, `Expected_Output`, `Sinhala`, `Expected`, `Expected Sinhala` |
| **Actual Output** | `Actual output`, `Actual Output`, `Actual_Output`, `Actual` |
| **Status** | `Status`, `Result`, `Pass/Fail`, `Pass Fail` |

> **Tip:** If `Actual output` or `Status` columns don't exist, the script creates them automatically.

---

## Running the Script

### ▶ Run the Script (One Command)

Open a terminal in the `IT23225688/` folder and run:

```bash
python IT23225688.py
```

This will:
1. Load `IT23225688.xlsx` from the same directory
2. Open a **visible** Chromium browser window
3. Navigate to the PixelsSuite Chat Translator
4. Execute each test case row automatically
5. Write the **Actual Output** and **PASS/FAIL** results back into `IT23225688.xlsx`

> The browser window stays open after all tests complete so you can review the results.  
> Close the browser window or press `Ctrl+C` in the terminal to exit.

---

## Command-Line Arguments

All arguments are optional — the defaults work out of the box.

| Argument | Default | Description |
|---|---|---|
| `--excel` | `IT23225688.xlsx` | Path to the input Excel file |
| `--sheet` | `Test Cases` | Name of the worksheet to read |
| `--header-row` | `0` (auto-detect) | Row number of the header (0 = auto-detect) |
| `--max-header-scan-rows` | `30` | Max rows to scan when auto-detecting the header |
| `--input-col` | `Input` | Name of the input column |
| `--expected-col` | `Expected output` | Name of the expected output column |
| `--actual-col` | `Actual output` | Name of the column to write actual outputs into |
| `--status-col` | `Status` | Name of the column to write PASS/FAIL into |
| `--url` | `https://www.pixelssuite.com/chat-translator` | Target web application URL |
| `--output` | *(same as `--excel`)* | Path for saving the result Excel file |
| `--save-every` | `10` | Auto-save the workbook every N test cases |
| `--headless` | `False` | Run browser in headless mode (no GUI) |
| `--wait-ms` | `3000` | Milliseconds to wait after triggering translation |
| `--retries` | `8` | Number of retries when waiting for output |
| `--retry-wait-ms` | `1000` | Milliseconds between retries |
| `--type-delay-ms` | `10` | Milliseconds delay between keystrokes when typing |
| `--timeout-ms` | `60000` | Browser element wait timeout (milliseconds) |
| `--slow-mo-ms` | `0` | Slow-motion delay (ms) for all browser actions |
| `--keep-open` | `True` | Keep the browser open after all tests complete |

---

## Understanding the Output

### Console Output

While the script runs, you will see progress like this:

```
Starting Frontend-Only test with 25 rows...
Frontend loaded successfully.
Debug: Located input/output textareas via placeholder.
Testing [Row 2]: mama gena yanna
  -> PASS
Testing [Row 3]: kohomada
  -> FAIL
Testing [Row 4]: api innawa
  -> PASS
...
All tests done. Browser kept open. Close it manually or press CTRL+C.
Test completed. Results saved to IT23225688.xlsx
```

### Status Values Written to Excel

| Status | Meaning |
|--------|---------|
| `PASS` | Actual output **matches** expected output exactly |
| `FAIL` | Actual output **does not match** expected output |
| `COLLECTED` | No expected output was provided; actual output was recorded |
| `UI Error` | An error occurred while interacting with the browser for this row |

---

## Troubleshooting

### ❌ `ModuleNotFoundError: No module named 'playwright'`

```bash
pip install playwright
playwright install chromium
```

### ❌ `ModuleNotFoundError: No module named 'openpyxl'`

```bash
pip install openpyxl
```

### ❌ `Error: File 'IT23225688.xlsx' not found`

- Make sure `IT23225688.xlsx` is in the **same folder** as `IT23225688.py`.
- If you moved the file, specify the path with `--excel "path/to/IT23225688.xlsx"`.

### ❌ `Could not find Chat UI locators`

- The target website may have changed its layout. Try increasing the timeout:
  ```bash
  python IT23225688.py --timeout-ms 120000
  ```
- Run in visible mode (remove `--headless`) to watch what's happening.

### ❌ All results are `FAIL` even when translation looks correct

- The comparison is **exact** (including spacing). Check for trailing spaces in the expected column of your Excel file.
- Try `--wait-ms 6000` to give the app more time to render the translation.

### ❌ Script hangs after tests complete

- Press `Ctrl + C` in the terminal, or close the browser window manually.
- To avoid this, add `--keep-open False` when running the script.

---

## How the Automation Works

```
┌─────────────────────────────────────────────────────┐
│                   IT23225688.py                     │
│                                                     │
│  1. Parse command-line arguments                    │
│  2. Load Excel workbook (IT23225688.xlsx)           │
│  3. Auto-detect header row & column indices         │
│  4. Launch Chromium via Playwright                  │
│  5. Navigate to the target URL                      │
│  6. For each test row:                              │
│     a. Dismiss cookie/consent overlays              │
│     b. Click "Clear" button (if visible)            │
│     c. Type the Singlish input into the textarea    │
│     d. Click "Transliterate" button                 │
│     e. Wait and read the Sinhala output textarea    │
│     f. Retry up to N times if output is empty       │
│     g. Write Actual Output + PASS/FAIL to Excel     │
│     h. Auto-save every N rows                       │
│  7. Save final results to IT23225688.xlsx           │
└─────────────────────────────────────────────────────┘
```

---

## Author

**Student ID:** IT23225688  
**Script:** Playwright Automation Test Runner for Singlish-to-Sinhala Transliteration  
**Target App:** [PixelsSuite Chat Translator](https://www.pixelssuite.com/chat-translator)
