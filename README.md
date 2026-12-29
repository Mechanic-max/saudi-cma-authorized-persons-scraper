# Saudi CMA Authorized Persons Scraper

A lightweight Python scraper that extracts the directory of Capital Market Authority (CMA) Authorized Persons in Saudi Arabia via the public CMA SharePoint JSON handler endpoint and exports cleaned records to Excel.

> **Archive Notice:** This repository is an archived portfolio project. The CMA portal's SharePoint handler URL, pagination count, or JSON response schema on `cma.org.sa` may have changed since the script was originally written.

## Features & Workflow

- Queries the paginated `CMAInternetHandler.ashx?op=getAuthorisedPersons` JSON endpoint across directory pages.
- Parses organization title, contact email, license types, website URL, last update date, and internal record ID.
- Normalizes SharePoint multi-value lookup strings (e.g., `;#` delimiters) into deduplicated license lists and strips trailing SharePoint URL descriptions.
- Incrementally appends records into `company_details.xlsx` using `pandas` and `openpyxl`.

## Project Structure

```text
saudi-cma-authorized-persons-scraper/
├── cma_scraper.py       # Paginated CMA API scraper and Excel exporter
├── requirements.txt
├── .gitignore
└── README.md
```

## Tech Stack

- **Python 3**
- **HTTP:** `requests`
- **Data Cleaning & Export:** `pandas`, `openpyxl`, Python standard library `re`

## Setup & Usage

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate

pip install -r requirements.txt
python cma_scraper.py
```

The script writes output to `company_details.xlsx` in the current working directory.

## Disclaimer

This code is provided for educational and portfolio demonstration purposes only. Please check the Capital Market Authority website's Terms of Use before running automated requests.
