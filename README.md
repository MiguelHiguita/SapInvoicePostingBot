# SapInvoicePostingBot

Windows automation that posts supplier invoices in SAP (MIRO) and closes the matching cases in a web-based case management system. It combines SAP GUI scripting, a Selenium login and plain HTTP calls that reuse the browser session.

This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

Author: Miguel Angel Gonzalez Higuita

## What it does

1. Exports the inbox of the case management system (cases of the posting process) as an Excel file.
2. Exports the SAP account report (FAGLL03H) for the current day.
3. Cross-matches cases, SAP lines and a supplier master file, and writes `output/Resultado.xlsx` with a `CRUCE` sheet (ready to post) and sheets with the exceptions to review.
4. Posts each `CRUCE` row in SAP (MIRO) using the template that matches the supplier type, including invoices with several purchase orders.
5. Moves the matching cases to the posting activity in the case system, in batches.
6. Exports the FB03 report (documents posted by the bot) and closes each case with a note that carries the SAP document number, then approves it.
7. Sends a summary email through Outlook with the result workbook and a detail of the closed cases.

Steps 5 to 7 only run if every previous step finished without errors. The email is always sent at the end so the summary shows what happened.

## How it works

- **SAP GUI scripting:** `win32com` drives SAP Logon and the MIRO, FAGLL03H and FB03 transactions. `templates/company_a_posting.vbs` and `templates/company_b_posting.vbs` are the recorded VBScript macros the multi-order templates were based on.
- **Selenium only for the login:** Chrome (undetected-chromedriver, or a driver-less CDP flow) signs in and handles the CAPTCHA; the cookies are then copied to a `requests.Session`.
- **HTTP replication:** inbox export, batch state change, notes and approvals are plain `POST` calls reproduced from the requests the web UI makes. The same session is reused across steps and re-created if it expires.
- **Data cross-match:** pandas and openpyxl normalize tax IDs and amounts, group SAP lines by reference, and decide for each case whether it posts or goes to an exceptions sheet.
- **Operational safeguards:** a lock file prevents two bots from sharing Chrome, SAP and Outlook at once, a simulation mode (`--simular`) logs what would change without touching the case system, and logs are written to a network folder with a local fallback.

## Tech stack

Python, Selenium, undetected-chromedriver, requests, pandas, openpyxl, numpy, pywin32, psutil, SAP GUI Scripting, Outlook (COM).

## Project structure

```
SapInvoicePostingBot/
├── src/main.py                      Whole flow in a single script
├── templates/
│   ├── company_a_posting.vbs        Recorded MIRO macro (multiple purchase orders)
│   └── company_b_posting.vbs        Recorded MIRO macro (multiple purchase orders)
├── test/
│   └── supervisar_3r.py             Step-by-step supervised MIRO posting with screenshots
├── .env.example
├── requirements.txt
└── .gitignore
```

At runtime the script also uses `input/CASE`, `input/SAP`, `input/FB03`, `input/MAPPING/maestra.xlsx` (supplier master, kept by hand), `output/` and `logs/`; these are created or filled locally and are not part of the repository.

## Setup

Requires Windows, SAP GUI with scripting enabled, Outlook and Google Chrome.

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

Edit `.env` with your own values (case system URL and credentials, SAP credentials, company code, SAP Logon entry names). There is no `config.json`: credentials and identifiers come only from environment variables. Place a supplier master workbook in `input/MAPPING/maestra.xlsx` with the columns the script reads (`NIT`, `ESTADO` for the template type, indicator, text and amount helpers).

## Usage

Every step is a flag that can be switched on or off from the command line:

```
python src/main.py --descargar-case --descargar-sap --generar-reporte-final --ejecutar-scripts --pasar-casos --descargar-fb03 --cerrar-casos --enviar-correo
python src/main.py --pasar-casos --cerrar-casos --simular
python src/main.py --descargar-fb03 --cerrar-casos --fecha 16/12/2026
```

Flags default to the values at the top of `src/main.py`. Use `--no-<flag>` to disable a step.
