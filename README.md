# Office Report Bot
 <p align="center">
  <img src="https://github.com/kunal-kumar-goswami/Office_report_bot/blob/main/banner%20(1).png" width="100%" />
</p>
A Python automation script that reads regional sales data from Excel files, calculates revenue, builds a professional **PDF report with a chart**, and **emails it automatically** through Gmail.

Drop your Excel files into the `sales/` folder, run one command, and the report lands in your manager's inbox.

---

## Table of Contents

- [Features](#features)
- [How It Works](#how-it-works)
- [Project Structure](#project-structure)
- [Tech Stack](#tech-stack)
- [Quick Start (Summary)](#quick-start-summary)
- [Step-by-Step Setup](#step-by-step-setup)
- [Managing Libraries with uv](#managing-libraries-with-uv)
- [Configuration Reference](#configuration-reference)
- [Preparing Your Sales Data](#preparing-your-sales-data)
- [Running the Bot](#running-the-bot)
- [Output](#output)
- [Troubleshooting](#troubleshooting)
- [Security Notes](#security-notes)
- [Customization Ideas](#customization-ideas)
- [Author](#author)

---

## Features

- Reads **every** `.xlsx` file in the `sales/` folder and merges them into one table
- Ignores Excel's temporary lock files (names starting with `~$`)
- Calculates `Revenue = Units × Unit Price`
- Totals units and revenue **by region** and **by product**, sorted from highest to lowest revenue
- Draws a **Revenue by Region** bar chart (PNG)
- Generates a formatted **PDF report** with a title, date range, two summary tables and the chart
- Sends the PDF by **email** (Gmail SMTP over SSL) with a short summary: total revenue and best region
- Writes a full run history to `robot.log` and prints progress in the terminal

---

## How It Works

```
sales/*.xlsx  →  merge  →  calculate revenue  →  totals by region / product
                                                         │
                       email the PDF  ←  build PDF  ←  draw chart
```

1. `report.py` loads all Excel files from `sales/` using Polars.
2. It adds a `Revenue` column and groups the data.
3. Matplotlib saves a chart to `output/revenue_by_region.png`.
4. fpdf2 builds `output/sales_report_<today>.pdf`.
5. `emailer.py` sends the PDF to the recipient using the Gmail account stored in your `.env` file.

---

## Project Structure

```
Office_report_bot/
├── sales/              # Input: your Excel sales files (e.g. 1-east.xlsx ... 4-west.xlsx)
├── output/             # Created automatically: chart (PNG) and PDF report
├── report.py           # Main script: reads data, builds the report, sends the email
├── emailer.py          # Email helper (Gmail SMTP, reads credentials from .env)
├── pyproject.toml      # Project metadata and dependency list (managed with uv)
├── uv.lock             # Locked, exact dependency versions
├── .python-version     # Python version used by uv
├── .env                # YOUR secrets (you create this file, see Step 7)
├── robot.log           # Created automatically: run log
└── README.md
```

---

## Tech Stack

| Purpose | Library |
|---|---|
| Reading and analysing Excel data | [Polars](https://pola.rs/) + [fastexcel](https://pypi.org/project/fastexcel/) |
| Charts | [Matplotlib](https://matplotlib.org/) |
| PDF generation | [fpdf2](https://py-pdf.github.io/fpdf2/) |
| Sending email | `smtplib` and `email` (Python standard library) |
| Loading secrets from `.env` | [python-dotenv](https://pypi.org/project/python-dotenv/) |
| Dependency and environment management | [uv](https://docs.astral.sh/uv/) |

---

## Quick Start (Summary)

For experienced users. Beginners should follow the [Step-by-Step Setup](#step-by-step-setup) instead.

```bash
git clone https://github.com/kunal-kumar-goswami/Office_report_bot.git
cd Office_report_bot
uv python pin 3.12
# replace pyproject.toml with the version in Step 5, then:
uv sync
# create .env (Step 7), edit REPORT_TO in report.py (Step 8), add Excel files to sales/
uv run emailer.py     # test email
uv run report.py      # run the full report
```

---

## Step-by-Step Setup

> **Read this whole section before your first run.** The repository files were written on the author's machine, so a few small changes are needed on yours. Every step says what to do, why, and what you should see.

**Time needed:** about 15 minutes.

### Step 1: Install the required tools

You need three tools: **Git**, **Python 3.10 or newer** (uv can install this for you in Step 4), and **uv**.

**1a. Install Git**

Download it from [git-scm.com](https://git-scm.com/downloads) and install it with the default options.

**1b. Install uv**

Windows (open **PowerShell**):

```powershell
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
```

macOS / Linux (open **Terminal**):

```bash
curl -LsSf https://astral.sh/uv/install.sh | sh
```

**1c. Close and reopen your terminal**, then check that everything is installed:

```bash
git --version
uv --version
```

You should see a version number for each. If you see "command not found" or "not recognized", close all terminal windows, open a new one and try again.

### Step 2: Download the project

```bash
git clone https://github.com/<your-username>/Office_report_bot.git
cd Office_report_bot
```

Replace `<your-username>` with the GitHub username of the repository owner. The second command moves you into the project folder. **Run every later command from inside this folder.**

### Step 3: Open the project in an editor

[VS Code](https://code.visualstudio.com/) is recommended. From the project folder:

```bash
code .
```

You will edit `pyproject.toml`, `report.py` and create a `.env` file in the next steps.

### Step 4: Set the Python version

The `.python-version` file in the repo contains an old Python version (3.8). It is end-of-life and current libraries no longer support it. Pin a newer one:

```bash
uv python pin 3.12
```

If Python 3.12 is not on your computer, uv will download it automatically the first time you run `uv sync` in Step 6. To see what Python versions uv can find, run `uv python list`.

### Step 5: Fix the dependency list in `pyproject.toml`

Open `pyproject.toml` and **replace its entire contents** with:

```toml
[project]
name = "office-report-bot"
version = "0.1.0"
description = "Reads regional sales Excel files, builds a PDF report with a chart, and emails it automatically."
readme = "README.md"
requires-python = ">=3.10"
dependencies = [
    "python-dotenv>=1.0.0",
    "fastexcel>=0.12.1",
    "fpdf2>=2.8.0",
    "matplotlib>=3.7.5",
    "polars>=1.8.2",
]
```

**Why these changes?**

| Original line | Problem | Fix |
|---|---|---|
| `fpdf>=1.7.2` | The old, discontinued PyFPDF package. The code uses features (`pdf.table()`, `pdf.epw`) that exist only in **fpdf2**. Both are imported as `fpdf`, so installing the wrong one causes confusing errors. | Use `fpdf2` |
| `dotenv>=0.9.9` | Wrong package name. | Use `python-dotenv` |
| `xlsxwriter` | Not used by the current code. | Removed |
| `requires-python = ">=3.8"` | Too old. | `>=3.10` |

Save the file.

### Step 6: Install all dependencies

```bash
uv sync
```

What this does:
- Creates a virtual environment in the `.venv` folder (if missing)
- Installs the exact packages listed in `pyproject.toml` and `uv.lock`
- Refreshes `uv.lock` automatically because you changed `pyproject.toml`

You should see uv resolving and installing packages, ending without errors. This can take a minute the first time.

**Check that the key libraries are installed:**

```bash
uv pip list
```

You should see `fpdf2`, `polars`, `matplotlib`, `fastexcel` and `python-dotenv` in the list.

### Step 7: Create your `.env` file

The bot reads your email login from a file called `.env`. It is not included in the repository for security reasons, so you must create it.

1. In the project root (next to `report.py`), create a new file named exactly **`.env`** (a dot, then `env`, with no other extension).
2. Paste this into it:

   ```env
   EMAIL_ADDRESS=your_gmail_address@gmail.com
   EMAIL_APP_PASSWORD=your_16_character_app_password
   ```

3. Replace both values with your own (see "Get a Gmail App Password" below).
4. Save the file.

> **Windows warning:** Notepad often saves the file as `.env.txt`. In File Explorer, turn on **View → Show → File name extensions** and check that the name is exactly `.env`. Creating the file inside VS Code avoids this problem.

**Get a Gmail App Password**

Gmail does not allow scripts to log in with your normal password. You need an **App Password**:

1. Open your Google Account and go to **Security**.
2. Turn on **2-Step Verification** (required).
3. Search for **App passwords** in your account settings (menu names can change slightly over time).
4. Create a new app password and name it e.g. `report bot`.
5. Copy the 16-character code into `EMAIL_APP_PASSWORD`. Spaces are not needed.

### Step 8: Set the report recipient

Open `report.py` and find this line near the top:

```python
REPORT_TO = 'boss@example.com'
```

Replace it with the real recipient. For several recipients, separate the addresses with commas inside the same string:

```python
REPORT_TO = 'manager@company.com, finance@company.com'
```

Save the file.

### Step 9: Add your sales data

Put your `.xlsx` files in the `sales/` folder. They must follow the format described in [Preparing Your Sales Data](#preparing-your-sales-data). Close the files in Excel before running the bot.

### Step 10: Test your email settings

```bash
uv run emailer.py
```

This sends a "Hello from Python" email to **your own** address (`EMAIL_ADDRESS`). You should see `Email sent.` in the terminal and the message in your inbox.

If it fails, fix it now using the [Troubleshooting](#troubleshooting) table before moving on.

### Step 11: Run the bot

```bash
uv run report.py
```

You should see log lines in the terminal. When it finishes, the PDF is in the `output/` folder and the recipient has received the email.

> **Note:** `uv run` automatically uses the project's `.venv`, so you do **not** need to activate the virtual environment manually.

---

## Managing Libraries with uv

This project uses **uv** instead of plain `pip`. All libraries are listed in `pyproject.toml`, and `uv.lock` records the exact versions so everybody gets identical installs.

### The most useful commands

| What you want to do | Command |
|---|---|
| Install everything the project needs | `uv sync` |
| Add a new library | `uv add <package>` |
| Add a library at a minimum version | `uv add "<package>>=1.2"` |
| Add a library only for development (tests, linters) | `uv add --dev <package>` |
| Remove a library | `uv remove <package>` |
| Show installed libraries | `uv pip list` |
| Show the dependency tree | `uv tree` |
| Upgrade one library | `uv lock --upgrade-package <package>` then `uv sync` |
| Upgrade all libraries | `uv lock --upgrade` then `uv sync` |
| Run a script inside the project environment | `uv run <script.py>` |
| Run a one-off Python command | `uv run python -c "import polars; print(polars.__version__)"` |

### Example: adding a new library

Say you want to add `openpyxl` (an alternative Excel reader):

```bash
uv add openpyxl
```

uv will:
1. Download and install `openpyxl` into `.venv`
2. Add it to the `dependencies` list in `pyproject.toml`
3. Update `uv.lock`

Then use it in your code as usual (`import openpyxl`) and run with `uv run report.py`.

### Example: removing a library

```bash
uv remove openpyxl
```

### Example: installing a specific version

```bash
uv add "polars==1.8.2"
```

### Commit both files after changing libraries

After `uv add` or `uv remove`, commit **both** `pyproject.toml` and `uv.lock` so other people (and your future self) get the same setup:

```bash
git add pyproject.toml uv.lock
git commit -m "Update dependencies"
```

### Do not use plain `pip install` with uv projects

`pip install <package>` installs a library but does **not** record it in `pyproject.toml`, so it disappears on the next machine. Always use `uv add`.

### Optional: activating the virtual environment manually

You do not need this when you use `uv run`, but if you prefer to run `python report.py` directly:

```bash
# Windows (PowerShell)
.venv\Scripts\Activate.ps1

# macOS / Linux
source .venv/bin/activate
```

Run `deactivate` to leave the environment.

### Alternative: no uv, standard pip

If you cannot use uv, you can create a normal environment instead:

```bash
python -m venv .venv
# activate it (see above), then:
pip install python-dotenv fastexcel fpdf2 matplotlib polars
python report.py
```

---

## Configuration Reference

A quick table of everything you may need to change on your own system:

| Where | What | When to change it |
|---|---|---|
| `.python-version` | Python version | Always: pin 3.10 or newer (Step 4) |
| `pyproject.toml` | Dependency list | Always: apply the Step 5 fix |
| `.env` → `EMAIL_ADDRESS` | Gmail address that sends the report | Always |
| `.env` → `EMAIL_APP_PASSWORD` | Gmail App Password | Always |
| `report.py` → `REPORT_TO` | Recipient address(es) | Always |
| `emailer.py` → `SMTP_HOST`, `SMTP_PORT` | Mail server | Only if you do not use Gmail (provider must support SMTP over SSL) |
| `sales/` | Excel input files | Always: use your own data |
| `report.py` → `color='#2563eb'` | Chart colour | Optional |

---

## Preparing Your Sales Data

- Files must be in **`.xlsx`** format and stored directly in the `sales/` folder.
- File names do not matter. The bot reads all of them in alphabetical order. The example layout is `1-east.xlsx`, `2-north.xlsx`, `3-south.xlsx`, `4-west.xlsx`.
- Data must be on the first sheet, with column names in the first row.
- **Every file must have the same columns, in the same data types.**

### Required columns

| Column | Type | Example |
|---|---|---|
| `Date` | A real Excel **date** (not text) | `2026-01-15` |
| `Region` | Text | `East` |
| `Product` | Text | `Laptop` |
| `Units` | Whole number | `12` |
| `Unit Price` | Number | `45000.50` |

Column names are **case-sensitive** and must match exactly, including the space in `Unit Price`.

Example file content:

| Date | Region | Product | Units | Unit Price |
|---|---|---|---|---|
| 2026-01-15 | East | Laptop | 12 | 45000.50 |
| 2026-01-16 | East | Mouse | 80 | 450.00 |

> Close the Excel files before running the bot. An open file creates a `~$` lock file (the bot skips these) but can still block reading on some systems.

---

## Running the Bot

| Task | Command |
|---|---|
| Run the full report (build PDF and send email) | `uv run report.py` |
| Test only the email settings | `uv run emailer.py` |

Always test with `emailer.py` first. It is the quickest way to confirm your `.env` is correct.

---

## Output

After a successful run you will get:

| File | Description |
|---|---|
| `output/revenue_by_region.png` | Bar chart of revenue per region |
| `output/sales_report_YYYY-MM-DD.pdf` | The report: title with date range, revenue by region table, chart, revenue by product table |
| `robot.log` | Timestamped log of everything the bot did |
| Email | Sent to `REPORT_TO` with the PDF attached, plus total revenue and best-performing region in the body |

Example terminal / log output:

```
2026-12-19 10:15:02 INFO Report robot started
2026-12-19 10:15:02 INFO Reading 1-east.xlsx
2026-12-19 10:15:02 INFO Reading 2-north.xlsx
2026-12-19 10:15:03 INFO Read 480 rows
2026-12-19 10:15:05 INFO Report saved to output/sales_report_2026-12-19.pdf
2026-12-19 10:15:07 INFO Report sent to boss@example.com
```

---

## Troubleshooting

| Problem | Likely cause | Solution |
|---|---|---|
| `uv: command not found` / `'uv' is not recognized` | uv not installed, or terminal not restarted | Complete Step 1, then close and reopen the terminal |
| `uv sync` says no Python found or "No solution found ... requires-python" | `.python-version` still 3.8, or `requires-python` not updated | Redo Steps 4 and 5, then run `uv sync` again |
| `AttributeError: 'FPDF' object has no attribute 'table'` or `epw` | The old `fpdf` package is installed instead of `fpdf2` | Complete Step 5, run `uv sync`, then check with `uv pip list` |
| `ModuleNotFoundError: No module named 'dotenv'` (or any other module) | Library missing from the environment | Run `uv sync`; for a new library use `uv add <package>` |
| Script runs with `python report.py` but cannot find libraries | Running outside the project environment | Use `uv run report.py` instead |
| `smtplib.SMTPAuthenticationError (535)` | Wrong email or password, or you used your normal Gmail password | Use a Gmail **App Password** in `.env` and check that `EMAIL_ADDRESS` is correct |
| `SMTPAuthenticationError` even though the password is right | `.env` not found or in the wrong folder | Put `.env` in the project root next to `report.py`; the file name must be exactly `.env` (not `.env.txt`) |
| `FileNotFoundError: No Excel files found in ...\sales` | `sales/` is empty or has no `.xlsx` files | Add your Excel files to `sales/` |
| `ColumnNotFoundError` | A column name is missing or spelled differently | Check the headers: `Date`, `Region`, `Product`, `Units`, `Unit Price` |
| `SchemaError` / type mismatch when merging | Files have different columns or data types (e.g. numbers stored as text in one file) | Make all files use identical columns and types |
| Error formatting the title (`%d %b`) | `Date` column is stored as text | Format the Date column as a real date in Excel |
| `UnicodeEncodeError` when building the PDF | The default PDF font cannot print some characters (e.g. the ₹ symbol) in the text | Keep values as plain numbers, or add a Unicode font to fpdf2 |
| Email not in inbox | Filtered as spam, or wrong `REPORT_TO` | Check the spam folder and the recipient address |

---

## Security Notes

- **Never commit your `.env` file.** It contains your email credentials.
- The `.gitignore` in this repository covers Python and virtual-environment files only. **Before you push your own fork or changes, add these lines to `.gitignore`:**

  ```ignore
  .env
  output/
  robot.log
  ```

- Never upload the `.venv` folder. It is large, machine-specific, and can be recreated any time with `uv sync`.
- Check what Git is about to upload with `git status` before every commit.
- If you ever commit a password by mistake, deleting the file is not enough, because it stays in the Git history. Revoke the App Password in your Google Account and create a new one.
- Use a dedicated Gmail account for the bot if possible.

---

## Customization Ideas

- Change the chart colour: edit `color='#2563eb'` in `report.py`
- Add new report sections: group the data by another column, for example by month
- Add more recipients: comma-separate the addresses in `REPORT_TO`
- Run the report on a schedule with Windows Task Scheduler or `cron`, using the command `uv run report.py` from the project folder
- Move `REPORT_TO` into `.env` so no code has to be edited

---

## 📬 Contact

<p align="left">
  <a href="mailto:kunalkmrgos@gmail.com">
    <img src="https://img.shields.io/badge/Email-D14836?style=for-the-badge&logo=gmail&logoColor=white" alt="Email"/>
  </a>
 
  <a href="https://github.com/kunal-kumar-goswami">
    <img src="https://img.shields.io/badge/GitHub-181717?style=for-the-badge&logo=github&logoColor=white" alt="GitHub"/>
  </a>
  
  <a href="https://www.linkedin.com/in/kunalkumargoswami/">
    <img src="https://img.shields.io/badge/LinkedIn-0A66C2?style=for-the-badge&logo=linkedin&logoColor=white" alt="LinkedIn"/>
  </a>
</p>


If this project helped you, consider giving the repository a star.
