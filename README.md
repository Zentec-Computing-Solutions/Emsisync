# Emsisync - License Expiration Ticket Automation

Automatically create RepairShopr tickets for Emsisoft licenses expiring in a specified month, pulling all details from an Excel spreadsheet.

## Overview

This tool reads an XLSX spreadsheet containing customer license information, identifies licenses expiring in a given month, looks up customers in RepairShopr, and creates tickets with full license details. Perfect for MSP license renewal workflows.

## Setup

### Prerequisites

- Python 3.10+
- Virtual environment (venv)

### Installation

1. Create and activate a virtual environment:
```bash
python -m venv .venv
.venv\Scripts\activate
```

2. Install dependencies:
```bash
pip install openpyxl requests python-dotenv
```

3. Create a `.env` file in the project directory with your RepairShopr credentials:
```env
REPAIRSHOPPR_API_KEY=your_api_key_here
REPAIRSHOPPR_SUBDOMAIN=your_subdomain
REPAIRSHOPPR_PROBLEM_TYPE=Software
REPAIRSHOPPR_TICKET_STATUS=New
REPAIRSHOPPR_TICKET_TYPE_ID=
REPAIRSHOPPR_USER_ID=
REPAIRSHOPPR_DEFAULT_CUSTOMER_ID=
```

**Environment Variables:**
- `REPAIRSHOPPR_API_KEY` **(required)**: Your RepairShopr API key
- `REPAIRSHOPPR_SUBDOMAIN` **(required)**: Your RepairShopr subdomain (e.g., "mycompany" if your URL is mycompany.repairshopr.com)
- `REPAIRSHOPPR_PROBLEM_TYPE`: Problem type for tickets (default: "Software")
- `REPAIRSHOPPR_TICKET_STATUS`: Initial status for tickets (default: "New")
- `REPAIRSHOPPR_TICKET_TYPE_ID`: Optional ticket type ID to assign
- `REPAIRSHOPPR_USER_ID`: Optional default tech user ID for ticket assignment
- `REPAIRSHOPPR_DEFAULT_CUSTOMER_ID`: Optional fallback customer ID if name matching fails

## Usage

### Basic Commands

**Check next month's expirations (dry-run):**
```bash
python main.py --dry-run
```

**Check a specific month (May = 5):**
```bash
python main.py --dry-run -m 5
```

**Assign tickets to a specific tech:**
```bash
python main.py --dry-run -m 5 --user-id 191952
```

**Create tickets for real (May, assigned to tech 191952):**
```bash
python main.py -m 5 --user-id 191952
```

**Use a fallback customer if matching fails:**
```bash
python main.py -m 5 --default-customer-id 12345
```

**List available techs (user IDs):**
```bash
python main.py --list-techs
```

### Command-Line Arguments

| Argument | Short | Type | Default | Description |
|----------|-------|------|---------|-------------|
| `--xlsx` | | string | `Emsisoft-MSP-June2026-June2027.xlsx` | Path to your Excel spreadsheet |
| `--sheet` | | string | (first sheet) | Specific worksheet name (if your file has multiple sheets) |
| `--month` | `-m` | int (1-12) | (next month) | Month number to check (1=Jan, 12=Dec). If omitted, defaults to next month |
| `--user-id` | | int | (from env) | RepairShopr user ID to assign tickets to. Overrides `REPAIRSHOPPR_USER_ID` |
| `--default-customer-id` | | int | (from env) | Customer ID to use if name matching fails. Overrides `REPAIRSHOPPR_DEFAULT_CUSTOMER_ID` |
| `--list-techs` | | flag | - | List all available techs (user IDs) and exit |
| `--dry-run` | | flag | - | Preview tickets without creating them |

## How It Works

1. **Reads spreadsheet**: Loads the XLSX file and detects the expiry date column automatically
2. **Filters by month**: Finds all rows with license expiry dates in the selected month
3. **Customer matching**: For each row, attempts to match the customer in RepairShopr using the "Workspace" field:
   - Tries the full workspace name
   - If the workspace contains " - ", tries the parts before and after separately
   - Falls back to `/search` endpoint for broader matching
   - Uses `--default-customer-id` as a last resort if provided
4. **Creates tickets**: For each matched customer, creates a RepairShopr ticket with:
   - **Subject**: `Emsisoft Renewal? - DD-MM-YYYY` (e.g., "Emsisoft Renewal? - 12-05-2026")
   - **Description**: Full spreadsheet row details including all columns and detected expiry date
   - **Assignment**: Assigned to the tech specified via `--user-id` (if provided)
   - **Status**: Set to the configured `REPAIRSHOPPR_TICKET_STATUS`

## Examples

### Example 1: Preview May renewals
```bash
python main.py --dry-run -m 5
```
Output:
```
Looking for expirations in selected month (May 2026) between 2026-05-01 and 2026-05-31
Using expiry column: Note
Ticket assignment: unassigned
Found 1 row(s) in selected date range.
DRY-RUN: Would create ticket for customer_id=32987297 subject='Emsisoft Renewal? - 12-05-2026'
Done. processed=1 created_or_previewed=1 skipped=0
```

### Example 2: Create tickets for June, assigned to tech 191952
```bash
python main.py -m 6 --user-id 191952
```

### Example 3: Check what techs are available
```bash
python main.py --list-techs
```
Output:
```
Available techs (user_id -> name):
- 191952 -> John Smith
- 191953 -> Jane Doe
- 191954 -> Mike Johnson
```

### Example 4: Use fallback customer for unmatched names
```bash
python main.py -m 5 --user-id 191952 --default-customer-id 12345
```
If "Caleb Scott" isn't found in RepairShopr, it will create the ticket under customer 12345 instead.

## Spreadsheet Format

Your Excel file should have a column that contains expiry dates. The script automatically detects it by looking for headers like:
- "Expiry", "Expiration", "Expires", "Renewal", "Note", etc.

The "Workspace" column is used for customer matching in RepairShopr.

### Example spreadsheet structure:
| Workspace | Devices | Seats unused | Product | License | Last alert | Management | Note |
|-----------|---------|--------------|---------|---------|------------|-----------|------|
| Company A - John | 10 | 2 | Emsisoft | ABC123 | 2025-04-01 | Yes | 2026-05-12 |
| Company B - Jane | 5 | 0 | Emsisoft | DEF456 | 2025-04-15 | No | 2026-05-29 |

## Troubleshooting

### "Could not match customer for 'X'"
- The script tried to find the customer in RepairShopr but couldn't
- **Solution 1**: Use `--list-techs` to verify your API connection works, then check the customer name in RepairShopr
- **Solution 2**: Use `--default-customer-id` to specify a fallback customer
- **Solution 3**: Check your API key has permission to search customers

### "Comments body can't be blank"
- The ticket description wasn't generated properly
- **Solution**: Ensure the spreadsheet has data and the expiry date column is detected

### API errors (401, 403, etc.)
- Check your `REPAIRSHOPPR_API_KEY` and `REPAIRSHOPPR_SUBDOMAIN` are correct
- Verify the API key has appropriate permissions in RepairShopr

## Tips

- Always use `--dry-run` first to preview changes before creating tickets
- Use `--list-techs` to find the correct tech user ID
- If you have multiple sheets in your spreadsheet, use `--sheet "Sheet Name"`
- For recurring monthly runs, create a scheduled task or cron job that calls the script with your preferred arguments

## License

[Your license here]
