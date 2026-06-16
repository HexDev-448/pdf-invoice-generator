# PDF Invoice Generator

A simple Windows-friendly Python automation tool that reads invoice data from Excel and generates PDF invoices in bulk.

## Problem It Solves

Many small businesses store customer and invoice data in Excel. Creating invoices one by one is slow and easy to get wrong. This tool turns Excel rows into clean PDF invoices automatically.

## Features

- Read invoice data from an Excel file
- Generate one PDF invoice per Excel row
- Save all PDF files to the `output/` folder
- Basic error messages for missing files, empty files, and missing columns
- Simple project structure for GitHub and freelance portfolio use

## Project Structure

```text
pdf-invoice-generator/
  main.py
  requirements.txt
  README.md
  LESSONS_LEARNED.md
  examples/
    sample_invoices.xlsx
    sample_invoices.csv
  output/
```

## Input Excel Format

The Excel file must contain these columns:

| Column | Description | Example |
| --- | --- | --- |
| invoice_number | Invoice ID | INV-1001 |
| invoice_date | Invoice date | 2026-06-16 |
| due_date | Payment due date | 2026-06-30 |
| client_name | Customer name | Acme LLC |
| client_email | Customer email | billing@acme.com |
| client_address | Customer address | 123 Market Street, New York, NY |
| item_description | Product or service | Website maintenance |
| quantity | Quantity | 2 |
| unit_price | Price per unit | 150 |
| tax_rate | Tax rate as decimal | 0.08 |

An example file is included here:

```text
examples/sample_invoices.xlsx
```

## Output

Generated PDF invoices are saved in:

```text
output/
```

Example output filename:

```text
invoice_INV-1001_Acme_LLC.pdf
```

## Installation

Open PowerShell in the project folder and run:

```bash
py -m pip install -r requirements.txt
```

If your computer uses `python` instead of `py`, run:

```bash
python -m pip install -r requirements.txt
```

## Run On Windows

Use the included sample Excel file:

```bash
py main.py
```

Use your own Excel file:

```bash
py main.py path\to\your_invoices.xlsx
```

Choose a custom output folder:

```bash
py main.py path\to\your_invoices.xlsx output
```

## Example

1. Put invoice data into an Excel file using the required columns.
2. Save the file as `.xlsx`.
3. Run `py main.py`.
4. Check the generated PDF invoices in `output/`.

## Common Issues

### The input file is not found

Check that the Excel file path is correct.

### Missing required columns

Make sure your Excel file uses the exact column names listed above.

### Excel file cannot be read

Make sure the file is saved as `.xlsx` and is not open in another program.

### No PDF is generated

Check that the Excel file has at least one data row.

## Suitable Clients

This project is useful for:

- Freelancers
- Small businesses
- Bookkeepers
- Virtual assistants
- Agencies that need batch invoice generation

## Customization Options

This MVP can be customized to add:

- Company logo
- Multiple invoice items per invoice
- Custom invoice template
- Currency selection
- Client-specific PDF naming rules
- Email-ready invoice output

## GitHub Portfolio Description

PDF Invoice Generator is a Python automation tool that converts Excel invoice data into PDF invoices. It helps small businesses save time by generating invoices in bulk from a simple spreadsheet.
