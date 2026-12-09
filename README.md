# E-mail Verifier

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
