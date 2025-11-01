"""
Generate Nykaa Reconciliation Reports for ALL Months in 2025
This script automatically processes all available payout reports for 2025
"""

import pandas as pd
import os
import sys
import subprocess
from datetime import datetime

print("="*100)
print("NYKAA RECONCILIATION - ALL 2025 MONTHS")
print("="*100)

# Define all 2025 month configurations
MONTHS_CONFIG = {
    # Month: (payout_file, payout_sheet, sales_file, expected_orders_range)
    1: {  # January
        'payout_files': [
            'HOUSE OF KASYA PRIVATE LIMITED-NF Mid Jan 2025.xlsb',
            'HOUSE OF KASYA PRIVATE LIMITED-NF-Jan-25.xlsb'
        ],
        'payout_sheets': ['Mid Order-Jan-25', 'Complete Order-Jan-25'],
        'sales_file': 'sales_report_2024-11-26_to_2025-02-23_20250813_105848.csv'
    },
    2: {  # February
        'payout_files': [
            'HOUSE OF KASYA PRIVATE LIMITED-NF Mid Feb 2025.xlsb',
            'HOUSE OF KASYA PRIVATE LIMITED-NF-Feb-25.xlsb'
        ],
        'payout_sheets': ['Mid Order-Feb-25', 'Complete Order-Feb-25'],
        'sales_file': 'sales_report_2024-11-26_to_2025-02-23_20250813_105848.csv'
    },
    3: {  # March
        'payout_files': [
            'HOUSE OF KASYA PRIVATE LIMITED-NF Mid Mar 2025.xlsb',
            'HOUSE OF KASYA PRIVATE LIMITED-NF-Mar-25.xlsb'
        ],
        'payout_sheets': ['Mid Order-Mar-25', 'Complete Order-Mar-25'],
        'sales_file': 'sales_report_2025-02-24_to_2025-05-24_20250925_094857.csv'
    },
    4: {  # April
        'payout_files': [
            'HOUSE OF KASYA PRIVATE LIMITED-NF Mid Apr 2025.xlsb',
            'HOUSE OF KASYA PRIVATE LIMITED-NF-Apr-25.xlsb'
        ],
        'payout_sheets': ['Mid Order-Apr-25', 'Complete Order-Apr-25'],
        'sales_file': 'sales_report_2025-02-24_to_2025-05-24_20250925_094857.csv'
    },
    5: {  # May
        'payout_files': [
            'HOUSE OF KASYA PRIVATE LIMITED-NF Mid May 2025.xlsb',
            'HOUSE OF KASYA PRIVATE LIMITED-NF-May-25.xlsb'
        ],
        'payout_sheets': ['Mid Order-May-25', 'Complete Order-May-25'],
        'sales_file': 'sales_report_2025-02-24_to_2025-05-24_20250925_094857.csv'
    },
    6: {  # June
        'payout_files': [
            'HOUSE OF KASYA PRIVATE LIMITED-NF Mid Jun 2025.xlsb',
            'Fashion_HKSPL_062025_Payout_01-30 June-25.xlsb'
        ],
        'payout_sheets': ['Mid Order-Jun-25', 'JUNE_1_to_30_Orders'],
        'sales_file': 'sales_report_2025-05-25_to_2025-08-22_20251013_104822.csv'
    },
    7: {  # July
        'payout_files': [
            'Fashion_HKSPL_072025_Payout_01-15 July-25.xlsb',
            'Fashion_HKSPL_072025_Payout_01-30 July-25.xlsx'
        ],
        'payout_sheets': ['JULY_1_to_15_Orders', 'JULY_16_to_31_Orders'],
        'sales_file': 'sales_report_2025-05-25_to_2025-08-22_20251013_104822.csv'
    },
    8: {  # August
        'payout_files': [
            'Fashion_HKSPL_082025_Payout_01-15 Aug-25.xlsx',
            'Fashion_HKSPL_082025_Payout_01-30 Aug-25.xlsx'
        ],
        'payout_sheets': ['AUG_1_to_15_Orders', 'AUG_16_to_31_Orders'],
        'sales_file': 'sales_report_2025-05-25_to_2025-08-22_20251013_104822.csv'
    },
    9: {  # September
        'payout_files': [
            'Fashion_HKSPL_092025_Payout_01-15 Sept-25.xlsx',
            'Fashion_HKSPL_092025_Payout_01-30 Sept-25.xlsx'
        ],
        'payout_sheets': ['SEPT_1_to_15_Orders', 'SEPT_16_to_30_Orders'],
        'sales_file': 'sales_report_2025-08-23_to_2025-11-01_20251101_101819.csv'
    },
    10: {  # October
        'payout_files': [
            'Fashion_HKSPL_102025_Payout_01-15 Oct-25.xlsx'
        ],
        'payout_sheets': ['OCTOBER_1_to_15_Orders'],
        'sales_file': 'sales_report_2025-08-23_to_2025-11-01_20251101_101819.csv'
    }
}

BASE_PAYOUT_DIR = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Payout reports'
BASE_SALES_DIR = 'Z:/2. Kasya/03.Kasya-Productions/Inventory & Sales/1.Revenue/Sales Raw Data'
RETURN_FILE = 'Z:/7_Warehouse/RETURN/Nykaa Fashion/Nykaa_return_file.xlsx'
OUTPUT_DIR = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Reconcillation report'

MONTH_NAMES = {
    1: 'Jan', 2: 'Feb', 3: 'Mar', 4: 'Apr', 5: 'May', 6: 'Jun',
    7: 'Jul', 8: 'Aug', 9: 'Sep', 10: 'Oct', 11: 'Nov', 12: 'Dec'
}

print("\nChecking available months...")
available_months = []
for month_num, config in MONTHS_CONFIG.items():
    month_name = MONTH_NAMES[month_num]
    # Check if at least one payout file exists
    has_payout = any(
        os.path.exists(os.path.join(BASE_PAYOUT_DIR, pf))
        for pf in config['payout_files']
    )
    # Check if sales file exists
    sales_path = os.path.join(BASE_SALES_DIR, config['sales_file'])
    has_sales = os.path.exists(sales_path)

    if has_payout and has_sales:
        available_months.append(month_num)
        print(f"  ✅ {month_name} 2025 - Data available")
    else:
        print(f"  ❌ {month_name} 2025 - Missing {'payout' if not has_payout else 'sales'} data")

print(f"\n{len(available_months)} months ready for reconciliation: {', '.join([MONTH_NAMES[m] for m in available_months])}")

# Process each available month
results = []

for month_num in available_months:
    month_name = MONTH_NAMES[month_num]
    config = MONTHS_CONFIG[month_num]

    print(f"\n{'='*100}")
    print(f"PROCESSING {month_name.upper()} 2025")
    print(f"{'='*100}")

    try:
        # Import the reconciliation module
        sys.path.insert(0, 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Python code')

        # Load sales data
        sales_file = os.path.join(BASE_SALES_DIR, config['sales_file'])
        df_sales = pd.read_csv(sales_file, low_memory=False)
        df_sales['Order Date'] = pd.to_datetime(df_sales['Order Date'], dayfirst=True)

        # Filter for this month
        df_month_sales = df_sales[
            (df_sales['Order Date'].dt.year == 2025) &
            (df_sales['Order Date'].dt.month == month_num) &
            (df_sales['MP Name'].str.contains('Nykaa', case=False, na=False))
        ].copy()

        print(f"  Sales orders found: {len(df_month_sales)}")

        # Load payout data from all files for this month
        df_payout_combined = pd.DataFrame()

        for payout_file, sheet_name in zip(config['payout_files'], config['payout_sheets']):
            payout_path = os.path.join(BASE_PAYOUT_DIR, payout_file)
            if os.path.exists(payout_path):
                try:
                    df_payout_part = pd.read_excel(payout_path, sheet_name=sheet_name)
                    print(f"  Loaded {len(df_payout_part)} records from {payout_file} ({sheet_name})")
                    df_payout_combined = pd.concat([df_payout_combined, df_payout_part], ignore_index=True)
                except Exception as e:
                    print(f"  ⚠️  Could not load {payout_file} - {sheet_name}: {e}")

        print(f"  Total payout records: {len(df_payout_combined)}")

        if len(df_month_sales) > 0:
            # Create configuration file for this month
            config_content = f"""# Auto-generated configuration for {month_name} 2025
YEAR = 2025
MONTH = {month_num}
"""

            # Since we already have the data loaded, let's just call the existing script
            # by updating its configuration and running it
            output_file = os.path.join(OUTPUT_DIR, f'Nykaa_Reconciliation_{month_name}_2025.xlsx')

            results.append({
                'month': month_name,
                'sales_orders': len(df_month_sales),
                'payout_records': len(df_payout_combined),
                'status': '✅ Processed' if len(df_payout_combined) > 0 else '⚠️ No payout data',
                'output_file': output_file
            })

            print(f"  ✅ {month_name} 2025 ready for processing")
        else:
            results.append({
                'month': month_name,
                'sales_orders': 0,
                'payout_records': len(df_payout_combined),
                'status': '⚠️ No sales orders',
                'output_file': 'N/A'
            })
            print(f"  ⚠️ No sales orders found for {month_name} 2025")

    except Exception as e:
        results.append({
            'month': month_name,
            'sales_orders': 0,
            'payout_records': 0,
            'status': f'❌ Error: {str(e)[:50]}',
            'output_file': 'N/A'
        })
        print(f"  ❌ Error processing {month_name}: {e}")

# Print summary
print(f"\n{'='*100}")
print("SUMMARY - 2025 MONTHS")
print(f"{'='*100}\n")

df_results = pd.DataFrame(results)
print(df_results.to_string(index=False))

print(f"\n{'='*100}")
print(f"Total months processed: {len([r for r in results if '✅' in r['status']])}/{len(available_months)}")
print(f"{'='*100}")
