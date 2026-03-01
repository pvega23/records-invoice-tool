# Public Records Fee Calculator & Invoice Generator

Automates the calculation of processing fees and generation of formatted Excel invoices for public records requests under **Florida Statute Chapter 119**.

Built out of real-world experience managing public records requests for a county government department — this tool eliminates manual spreadsheet work, reduces errors, and produces professional invoices in seconds.

## What it does

- Calculates fees based on record type (paper/electronic), page count, certified copy status, and extensive clerical use hours
- Generates a fully formatted **Excel invoice** with department header, line items, totals, and payment instructions
- Supports batch processing via JSON input files
- Includes a `--demo` mode to run instantly with sample data

## Example output

```
✅ Invoice generated: ./invoices/PRR-2024-0042.xlsx
   Requester  : John Smith
   Record type: paper | Pages: 47
   Total due  : $8.05
```

## Usage

```bash
# Install dependencies
pip install -r requirements.txt

# Run with demo data
python main.py --demo

# Run with your own request data
python main.py --input request.json --output ./invoices
```

## Input format (JSON)

```json
{
  "invoice_number": "PRR-2024-0042",
  "requester_name": "John Smith",
  "requester_email": "jsmith@example.com",
  "request_date": "March 1, 2026",
  "due_date": "March 15, 2026",
  "record_type": "paper",
  "sided": "single",
  "pages": 47,
  "certified": true,
  "extensive_use_hours": 0
}
```

## Fee schedule (Florida Statute 119.07)

| Type | Rate |
|---|---|
| Paper copy (single-sided) | $0.15/page |
| Paper copy (double-sided) | $0.20/page |
| Certified copy | $1.00 |
| Extensive clerical use | $35.00/hr |
| Electronic records | No charge |

## Tech stack

- Python 3.8+
- `openpyxl` for Excel generation
