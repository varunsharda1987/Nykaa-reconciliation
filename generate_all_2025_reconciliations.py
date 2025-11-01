"""
Generate Nykaa Reconciliation Reports for ALL Months in 2025
This script runs the reconciliation process for each available month
"""

import pandas as pd
import numpy as np
import os
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment

print("="*100)
print("NYKAA RECONCILIATION - BATCH PROCESSING ALL 2025 MONTHS")
print("="*100)

# Define all 2025 month configurations
MONTHS_CONFIG = {
    1: {  # January
        'payout_files': ['HOUSE OF KASYA PRIVATE LIMITED-NF Mid Jan 2025.xlsb', 'HOUSE OF KASYA PRIVATE LIMITED-NF-Jan-25.xlsb'],
        'payout_sheets': ['Mid Jan_Orders', 'Jan_Orders'],
        'sales_file': 'sales_report_2024-11-26_to_2025-02-23_20250813_105848.csv'
    },
    2: {  # February
        'payout_files': ['HOUSE OF KASYA PRIVATE LIMITED-NF Mid Feb 2025.xlsb', 'HOUSE OF KASYA PRIVATE LIMITED-NF-Feb-25.xlsb'],
        'payout_sheets': ['Mid_Feb_Orders', 'Feb_Orders'],
        'sales_file': 'sales_report_2024-11-26_to_2025-02-23_20250813_105848.csv'
    },
    3: {  # March
        'payout_files': ['HOUSE OF KASYA PRIVATE LIMITED-NF Mid Mar 2025.xlsb', 'HOUSE OF KASYA PRIVATE LIMITED-NF-Mar-25.xlsb'],
        'payout_sheets': ['Mid_Mar_Orders', 'March_Orders'],
        'sales_file': 'sales_report_2025-02-24_to_2025-05-24_20250925_094857.csv'
    },
    4: {  # April
        'payout_files': ['HOUSE OF KASYA PRIVATE LIMITED-NF Mid Apr 2025.xlsb', 'HOUSE OF KASYA PRIVATE LIMITED-NF-Apr-25.xlsb'],
        'payout_sheets': ['MID April_Orders', 'April_Orders'],
        'sales_file': 'sales_report_2025-02-24_to_2025-05-24_20250925_094857.csv'
    },
    5: {  # May
        'payout_files': ['HOUSE OF KASYA PRIVATE LIMITED-NF Mid May 2025.xlsb', 'HOUSE OF KASYA PRIVATE LIMITED-NF-May-25.xlsb'],
        'payout_sheets': ['MAY_1_to_15_Order', 'MAY_16_to_31_Orders'],
        'sales_file': 'sales_report_2025-02-24_to_2025-05-24_20250925_094857.csv'
    },
    6: {  # June
        'payout_files': ['HOUSE OF KASYA PRIVATE LIMITED-NF Mid Jun 2025.xlsb', 'Fashion_HKSPL_062025_Payout_01-30 June-25.xlsb'],
        'payout_sheets': ['Order Details', 'JUNE_16_to_31_Orders'],
        'sales_file': 'sales_report_2025-05-25_to_2025-08-22_20251013_104822.csv'
    },
    7: {  # July
        'payout_files': ['Fashion_HKSPL_072025_Payout_01-15 July-25.xlsb', 'Fashion_HKSPL_072025_Payout_01-30 July-25.xlsx'],
        'payout_sheets': ['JULY_1_to_15_Orders', 'JULY_16_to_31_Orders'],
        'sales_file': 'sales_report_2025-05-25_to_2025-08-22_20251013_104822.csv'
    },
    8: {  # August
        'payout_files': ['Fashion_HKSPL_082025_Payout_01-15 Aug-25.xlsx', 'Fashion_HKSPL_082025_Payout_01-30 Aug-25.xlsx'],
        'payout_sheets': ['AUGUST_1_to_15_Orders', 'AUGUST_16_to_31_Orders'],
        'sales_file': 'sales_report_2025-05-25_to_2025-08-22_20251013_104822.csv'
    },
    9: {  # September
        'payout_files': ['Fashion_HKSPL_092025_Payout_01-15 Sept-25.xlsx', 'Fashion_HKSPL_092025_Payout_01-30 Sept-25.xlsx'],
        'payout_sheets': ['SEPTEMBER_1_to_15_Orders', 'SEPTEMBER_16_to_31_Orders'],
        'sales_file': 'sales_report_2025-08-23_to_2025-11-01_20251101_101819.csv'
    },
    10: {  # October
        'payout_files': ['Fashion_HKSPL_102025_Payout_01-15 Oct-25.xlsx'],
        'payout_sheets': ['OCTOBER_1_to_15_Orders'],
        'sales_file': 'sales_report_2025-08-23_to_2025-11-01_20251101_101819.csv'
    }
}

BASE_PAYOUT_DIR = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Payout reports'
BASE_SALES_DIR = 'Z:/2. Kasya/03.Kasya-Productions/Inventory & Sales/1.Revenue/Sales Raw Data'
RETURN_FILE = 'Z:/7_Warehouse/RETURN/Nykaa Fashion/Nykaa_return_file.xlsx'
USER_ACTIONS_FILE = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Reconcillation report/User_Action_Items.csv'
OUTPUT_DIR = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Reconcillation report'

MONTH_NAMES = {
    1: 'Jan', 2: 'Feb', 3: 'Mar', 4: 'Apr', 5: 'May', 6: 'Jun',
    7: 'Jul', 8: 'Aug', 9: 'Sep', 10: 'Oct', 11: 'Nov', 12: 'Dec'
}

# Load user's action mapping once (used for all months)
print("\nLoading YOUR Business Logic...")
df_user_actions = pd.read_csv(USER_ACTIONS_FILE)
action_mapping = {}
for idx, row in df_user_actions.iterrows():
    key = (
        str(row['Order Status']),
        str(row['FinalStatus']),
        str(row['Transporter Remarks']),
        str(row['EE Status']),
        str(row['Claim Status'])
    )
    action_mapping[key] = {
        'final_action': str(row['YOUR FINAL ACTION']),
        'rank': int(row['Rank']),
        'count': int(row['Count'])
    }
print(f"  Loaded {len(action_mapping)} action mappings")

# Load return data once (used for all months)
print("\nLoading Return Data...")
df_return = pd.read_excel(RETURN_FILE, sheet_name='Sheet1')
df_return = df_return[['Child Order Number', 'Transporter Remarks', 'EE Status', 'Claim Create Date', 'Claim Status', 'Remarks']].copy()
df_return['Child Order Number'] = df_return['Child Order Number'].astype(str).str.strip()
df_return.rename(columns={'Remarks': 'Return Remarks'}, inplace=True)
df_return = df_return.sort_values(
    by=['Child Order Number', 'Claim Status', 'Claim Create Date'],
    ascending=[True, False, False],
    na_position='last'
).groupby('Child Order Number', as_index=False).first()
print(f"  Loaded {len(df_return)} return records")

# Define categorization function
def categorize_action(action):
    action_lower = action.lower()
    if 'successful sale' in action_lower or 'a success' in action_lower:
        return 'Completed Sale', 'Low'
    elif 'pending payment' in action_lower:
        return 'Pending Payment', 'Medium'
    elif 'in transit' in action_lower:
        return 'In Transit', 'Low'
    elif 'return delivered to seller warehouse successfully' in action_lower:
        return 'Return Completed', 'Medium'
    elif 'claim filled' in action_lower or 'claim raised' in action_lower:
        return 'Claim Filed', 'High'
    elif 'return not delivered' in action_lower:
        return 'Return Issue', 'High'
    elif 'raise flag' in action_lower:
        return 'Fulfillment Issue', 'High'
    elif 'cancelled' in action_lower or 'cancel' in action_lower:
        return 'Cancelled', 'Low'
    elif 'wrong return' in action_lower:
        return 'Wrong Return', 'High'
    elif 'pending fulfillment' in action_lower:
        return 'Pending Fulfillment', 'Low'
    else:
        return 'Other', 'Medium'

# Track all new combinations across all months
all_new_combinations = []

# Process each month
results_summary = []

for month_num in sorted(MONTHS_CONFIG.keys()):
    month_name = MONTH_NAMES[month_num]
    config = MONTHS_CONFIG[month_num]

    print(f"\n{'='*100}")
    print(f"PROCESSING {month_name.upper()} 2025")
    print(f"{'='*100}")

    try:
        # Load sales data
        sales_file = os.path.join(BASE_SALES_DIR, config['sales_file'])
        if not os.path.exists(sales_file):
            print(f"  ERROR: Sales file not found: {config['sales_file']}")
            continue

        df_sales = pd.read_csv(sales_file, low_memory=False)
        df_sales['Order Date'] = pd.to_datetime(df_sales['Order Date'], dayfirst=True)

        df_month_sales = df_sales[
            (df_sales['Order Date'].dt.year == 2025) &
            (df_sales['Order Date'].dt.month == month_num) &
            (df_sales['MP Name'].str.contains('Nykaa', case=False, na=False))
        ].copy()

        if len(df_month_sales) == 0:
            print(f"  WARNING:  No sales orders found for {month_name} 2025")
            results_summary.append({
                'Month': month_name,
                'Sales Orders': 0,
                'Payout Records': 0,
                'Status': 'No sales data'
            })
            continue

        df_month_sales = df_month_sales[['Reference Code', 'Order Status', 'Order Date', 'Selling Price']]
        df_month_sales['Reference Code'] = df_month_sales['Reference Code'].astype(str).str.strip('`')
        df_month_sales['Unique Sales ID'] = df_month_sales['Reference Code'] + '_' + df_month_sales['Order Status']
        df_month_sales['Sales File Name'] = os.path.basename(sales_file)

        print(f"  Sales orders: {len(df_month_sales)}")

        # Load payout data
        df_payout_combined = pd.DataFrame()
        for payout_file, sheet_name in zip(config['payout_files'], config['payout_sheets']):
            payout_path = os.path.join(BASE_PAYOUT_DIR, payout_file)
            if os.path.exists(payout_path):
                try:
                    df_payout_part = pd.read_excel(payout_path, sheet_name=sheet_name)
                    df_payout_part = df_payout_part[['externorderno', 'NSV= Net Sale Value', 'FinalStatus', 'Final Payout']].copy()
                    df_payout_part['externorderno'] = df_payout_part['externorderno'].astype(str).str.strip()
                    df_payout_part['Payout File Name'] = f"{os.path.basename(payout_file)} ({sheet_name})"
                    print(f"  Loaded {len(df_payout_part)} from {os.path.basename(payout_file)}")
                    df_payout_combined = pd.concat([df_payout_combined, df_payout_part], ignore_index=True)
                except Exception as e:
                    print(f"  WARNING: Error loading {payout_file}: {e}")

        print(f"  Total payout records: {len(df_payout_combined)}")

        # Merge data
        df_reconciliation = df_month_sales.merge(df_payout_combined, left_on='Reference Code', right_on='externorderno', how='left')
        df_reconciliation = df_reconciliation.merge(df_return, left_on='Reference Code', right_on='Child Order Number', how='left')
        df_reconciliation['Multiple Records Flag'] = df_reconciliation.duplicated(subset=['Unique Sales ID'], keep=False).map({True: 'Yes', False: 'No'})

        # Check for new combinations
        status_cols = ['Order Status', 'FinalStatus', 'Transporter Remarks', 'EE Status', 'Claim Status']
        for col in status_cols:
            df_reconciliation[col] = df_reconciliation[col].fillna('nan')

        current_combinations = df_reconciliation.groupby(status_cols).size().reset_index(name='Count')

        new_combos_this_month = []
        for idx, row in current_combinations.iterrows():
            key = tuple(str(row[col]) for col in status_cols)
            if key not in action_mapping:
                new_combos_this_month.append({
                    'Month': month_name,
                    'Order Status': row['Order Status'],
                    'FinalStatus': row['FinalStatus'],
                    'Transporter Remarks': row['Transporter Remarks'],
                    'EE Status': row['EE Status'],
                    'Claim Status': row['Claim Status'],
                    'Count': row['Count']
                })
                all_new_combinations.append(new_combos_this_month[-1])

        if new_combos_this_month:
            print(f"  WARNING:  Found {len(new_combos_this_month)} NEW combinations in {month_name}")

        # Apply actions
        df_reconciliation['Final Action'] = ''
        for idx, row in df_reconciliation.iterrows():
            key = tuple(str(row[col]) for col in status_cols)
            if key in action_mapping:
                df_reconciliation.at[idx, 'Final Action'] = action_mapping[key]['final_action']
            else:
                df_reconciliation.at[idx, 'Final Action'] = 'NEW: NEW COMBINATION - Needs review'

        # Categorize
        df_reconciliation['Action Category'] = ''
        df_reconciliation['Action Priority'] = ''
        for idx, row in df_reconciliation.iterrows():
            category, priority = categorize_action(row['Final Action'])
            df_reconciliation.at[idx, 'Action Category'] = category
            df_reconciliation.at[idx, 'Action Priority'] = priority

        # Prepare final output
        final_columns = [
            'Unique Sales ID', 'Multiple Records Flag', 'Final Action', 'Action Category', 'Action Priority',
            'Reference Code', 'externorderno', 'Child Order Number', 'Order Date', 'Selling Price',
            'NSV= Net Sale Value', 'Final Payout', 'Order Status', 'FinalStatus', 'Transporter Remarks',
            'EE Status', 'Claim Create Date', 'Claim Status', 'Return Remarks', 'Sales File Name', 'Payout File Name'
        ]
        df_final = df_reconciliation[final_columns].copy()

        # Generate summary
        total_orders = len(df_final)
        matched_orders = df_final['externorderno'].notna().sum()
        category_summary = df_final.groupby('Action Category').size().reset_index(name='Count').sort_values('Count', ascending=False)
        priority_summary = df_final.groupby('Action Priority').size().reset_index(name='Count').sort_values('Count', ascending=False)

        # Create Excel output
        output_file = os.path.join(OUTPUT_DIR, f'Nykaa_Reconciliation_{month_name}_2025.xlsx')

        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            df_final.to_excel(writer, sheet_name='Reconciliation', index=False)

            # Summary
            summary_data = {
                'Metric': ['Total Sales Orders', 'Matched with Payout', '', '=== BY PRIORITY ==='] +
                          list(priority_summary['Action Priority']) + ['', '=== BY CATEGORY ==='] +
                          list(category_summary['Action Category']),
                'Value': [total_orders, matched_orders, '', ''] +
                         list(priority_summary['Count']) + ['', ''] +
                         list(category_summary['Count'])
            }
            pd.DataFrame(summary_data).to_excel(writer, sheet_name='Summary', index=False)

            # High Priority
            df_high_priority = df_final[df_final['Action Priority'] == 'High'].sort_values('Action Category')
            df_high_priority.to_excel(writer, sheet_name='High Priority', index=False)

            # By Category
            category_summary.to_excel(writer, sheet_name='By Category', index=False)

        print(f"  SUCCESS: Created: {output_file}")
        print(f"     - Total orders: {total_orders}")
        print(f"     - Matched with payout: {matched_orders}")
        print(f"     - High priority: {len(df_high_priority)}")

        results_summary.append({
            'Month': month_name,
            'Sales Orders': total_orders,
            'Payout Records': matched_orders,
            'High Priority': len(df_high_priority),
            'Status': 'SUCCESS: Complete'
        })

    except Exception as e:
        print(f"  ERROR: Error: {e}")
        results_summary.append({
            'Month': month_name,
            'Sales Orders': 0,
            'Payout Records': 0,
            'High Priority': 0,
            'Status': f'ERROR: Error'
        })

# Handle new combinations
if all_new_combinations:
    print(f"\n{'='*100}")
    print(f"WARNING:  FOUND {len(all_new_combinations)} NEW COMBINATIONS ACROSS ALL MONTHS")
    print(f"{'='*100}")

    # Add to Decision Template
    decision_template_file = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Reconcillation report/Decision_Template_For_Review.xlsx'
    wb = load_workbook(decision_template_file)
    ws = wb['All 58 Combinations']

    max_rank = len(action_mapping)
    for new_combo in all_new_combinations:
        max_rank += 1
        new_row = ws.max_row + 1

        ws.cell(row=new_row, column=1, value=max_rank)
        ws.cell(row=new_row, column=2, value=new_combo['Count'])
        ws.cell(row=new_row, column=3, value=f"From {new_combo['Month']}")
        ws.cell(row=new_row, column=4, value=new_combo['Order Status'])
        ws.cell(row=new_row, column=5, value=new_combo['FinalStatus'])
        ws.cell(row=new_row, column=6, value=new_combo['Transporter Remarks'])
        ws.cell(row=new_row, column=7, value=new_combo['EE Status'])
        ws.cell(row=new_row, column=8, value=new_combo['Claim Status'])
        ws.cell(row=new_row, column=9, value='NEW - Please review')
        ws.cell(row=new_row, column=10, value='High')
        ws.cell(row=new_row, column=11, value='New Combination')
        ws.cell(row=new_row, column=12, value='')  # YOUR FINAL ACTION

        # Apply highlighting
        for col_idx in range(1, 20):
            cell = ws.cell(row=new_row, column=col_idx)
            cell.fill = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')
            if col_idx == 12:
                cell.fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
                cell.font = Font(bold=True, size=11)

    wb.save(decision_template_file)
    print(f"  SUCCESS: Decision Template updated with {len(all_new_combinations)} new combinations")
    print(f"  NOTE: Please fill in YOUR FINAL ACTION for these combinations and re-run")

# Print final summary
print(f"\n{'='*100}")
print("FINAL SUMMARY - ALL 2025 MONTHS")
print(f"{'='*100}\n")

df_results = pd.DataFrame(results_summary)
print(df_results.to_string(index=False))

print(f"\n{'='*100}")
print(f"BATCH PROCESSING COMPLETE!")
print(f"Months processed: {len([r for r in results_summary if r['Status'] == 'SUCCESS: Complete'])}/{len(results_summary)}")
if all_new_combinations:
    print(f"WARNING:  {len(all_new_combinations)} new combinations found - please update Decision Template")
print(f"{'='*100}")
