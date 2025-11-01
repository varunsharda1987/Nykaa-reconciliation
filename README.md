# Nykaa Reconciliation System

Automated reconciliation system for Nykaa Fashion sales, payout, and return data.

## Overview

This system reconciles Nykaa sales, payout, and return data month-wise using predefined business logic for 229 status combinations (58 original + 171 auto-detected).

## Features

- Month-wise reconciliation processing
- Automatic detection of new status combinations
- Batch processing for all months of 2025
- Comprehensive Excel reports with 9 analytical sheets
- User-defined business logic via Decision Template

## Files

### Main Scripts

1. **generate_all_2025_reconciliations.py**
   - Batch processor for all 10 months of 2025 (Jan-Oct)
   - Automatically processes all available payout and sales data
   - Generates 10 separate reconciliation Excel files

2. **nykaa_reconciliation_monthly.py**
   - Single month processor
   - Parameterized for any month/year
   - Auto-detects new status combinations and adds them to Decision Template

3. **run_all_2025_months.py**
   - Alternative batch processor (analysis version)
   - Shows data availability summary

### Required Data Files (Not in Repository)

- Decision_Template_For_Review.xlsx - Business logic for all status combinations
- User_Action_Items.csv - Machine-readable business rules
- Sales CSV files from Kasya system
- Payout XLSB/XLSX files from Nykaa
- Return Excel file from warehouse

## How to Use

### Process a Single Month

1. Edit `nykaa_reconciliation_monthly.py` lines 14-21:
   ```python
   YEAR = 2025
   MONTH = 11  # Change to desired month (1-12)
   ```

2. Run:
   ```bash
   cd "Python code"
   python nykaa_reconciliation_monthly.py
   ```

3. Output: `Nykaa_Reconciliation_Nov_2025.xlsx`

### Process All 2025 Months

1. Run:
   ```bash
   python generate_all_2025_reconciliations.py
   ```

2. Output: 10 Excel files (Jan-Oct 2025)

## New Combination Detection

When the script finds NEW status combinations not in Decision Template:
- Automatically adds them to Decision_Template_For_Review.xlsx
- Highlights in BRIGHT YELLOW (columns to fill)
- Marks as "NEW - Please review" in report
- Assigns HIGH priority by default

After script runs:
1. Open Decision_Template_For_Review.xlsx
2. Find bright yellow cells
3. Fill in YOUR FINAL ACTION for new combinations
4. Save and export to User_Action_Items.csv
5. Re-run script

## Output Sheets

Each reconciliation Excel contains 9 sheets:

1. **Reconciliation** - All orders with final actions
2. **Summary** - Statistical overview
3. **High Priority** - Urgent orders
4. **By Category** - Action category breakdown
5. **By Action** - Specific action breakdown
6. **Fulfillment Issues** - "Raise flag" orders
7. **Return Issues** - Return delivery problems
8. **Claims Filed** - Orders with claims
9. **Multiple Records** - Duplicate entries

## Results Summary (2025)

| Month | Orders Processed | File Size |
|-------|------------------|-----------|
| Jan   | 1,930           | 213 KB    |
| Feb   | 1,251           | 147 KB    |
| Mar   | 1,320           | 160 KB    |
| Apr   | 1,130           | 137 KB    |
| May   | 1,070           | 131 KB    |
| Jun   | 988             | 117 KB    |
| Jul   | 812             | 100 KB    |
| Aug   | 714             | 89 KB     |
| Sep   | 1,369           | 162 KB    |
| Oct   | 1,506           | 180 KB    |
| **Total** | **12,090**  | **1.4 MB**|

## Dependencies

```bash
pip install pandas openpyxl pyxlsb
```

## Technical Details

- **Data Sources**: Sales CSV, Payout XLSB/XLSX, Return XLSX
- **Merge Key**: Reference Code (left join)
- **Status Fields**: Order Status, FinalStatus, Transporter Remarks, EE Status, Claim Status
- **Combination Logic**: 5 fields combine to create unique business scenarios
- **Excel Engine**: openpyxl for styling and formatting

## Business Logic

All 229 status combinations are defined in Decision_Template_For_Review.xlsx.

Examples:
- Shipped + NULL → "Pending Payment"
- Shipped + Delivered → "A successful sale"
- Returned + Return + NULL claim → "Return delivered successfully"
- Shipped + Not Shipped → "Raise flag"

## Support

For issues or business logic updates:
1. Update Decision_Template_For_Review.xlsx
2. Export to User_Action_Items.csv
3. Re-run script

## Author

House of Kasya Private Limited
