# E-mail Verifier | Python GUI, DNS MX & SMTP Contact Quality Checks

**GOVIND AI LABS — Govind Singh Kushwah**

[Explore the public project directory](https://github.com/Govind-Singh999/AgentForge-AI/blob/main/PORTFOLIO.md)


A Python desktop utility by Govind Singh Kushwah for authorized contact-data quality checks.

## Features
- Tkinter interface with progress reporting.
- Email syntax, DNS MX lookup and SMTP recipient-response checks.
- CSV, TXT and XLSX input; CSV output with Email and Status columns.

## Architecture

```mermaid
flowchart LR
 A[Input file] --> B[Syntax validation]
 B --> C[DNS MX lookup]
 C --> D[SMTP response]
 D --> E[CSV results]
```

## Getting started

Use Python with Tkinter and an isolated environment. Install dependencies and launch the existing source file:

```sh
python -m pip install dnspython openpyxl
python email_verifier_with_progress.py
```

Select an authorized input file and choose the output CSV location. CSV and XLSX input use the first column; the current reader does not skip headers. Network access is required for DNS and SMTP checks.

## Limitations and responsible use

SMTP acceptance does not prove mailbox existence, ownership or deliverability. Catch-all servers, greylisting, blocked ports and network errors can affect results. The GUI currently updates widgets from a worker thread; thread safety and error handling need improvement. Use only authorized addresses, not unsolicited bulk probing. Keep actual contact lists and results private.

## Validation roadmap

Source and documentation inspected; no fresh desktop or live network test performed. Next steps: mock DNS/SMTP tests, safer GUI threading, and a synthetic demonstration. This is a conventional utility, not an autonomous AI agent.

## Related work

Authorized contact data quality and email syntax/DNS/SMTP diagnostics for Python desktop workflows. SMTP response is not verified mailbox ownership or deliverability. See the [GOVIND AI LABS portfolio](https://github.com/Govind-Singh999/AgentForge-AI/blob/main/PORTFOLIO.md) for related projects, reproducible examples and documented limitations.

## Export safety

CSV fields starting with formula-like characters or leading tab/newline characters are prefixed with an apostrophe to reduce spreadsheet formula injection risk. This intentionally changes those exported field values. Treat all untrusted CSV files as data; behavior varies by spreadsheet application. No real contact records are used in tests.
