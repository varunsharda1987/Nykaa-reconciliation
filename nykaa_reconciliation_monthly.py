"""
Nykaa Sales & Payout Reconciliation - MONTH-WISE VERSION
This script implements the exact action items defined by the user
Can be run for any month by specifying month and year
"""

import pandas as pd
import numpy as np
import os
from datetime import datetime
import sys

# ==================== CONFIGURATION ====================
# Change these parameters to run for different months

YEAR = 2025
MONTH = 10  # 10 = October

# File paths (update these for each month if needed)
SALES_FILE = 'Z:/2. Kasya/03.Kasya-Productions/Inventory & Sales/1.Revenue/Sales Raw Data/sales_report_2025-08-23_to_2025-11-01_20251101_101819.csv'
PAYOUT_FILE = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Payout reports/Fashion_HKSPL_102025_Payout_01-15 Oct-25.xlsx'
PAYOUT_SHEET = 'OCTOBER_1_to_15_Orders'
RETURN_FILE = 'Z:/7_Warehouse/RETURN/Nykaa Fashion/Nykaa_return_file.xlsx'
USER_ACTIONS_FILE = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Reconcillation report/User_Action_Items.csv'

# Output directory
OUTPUT_DIR = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Reconcillation report'

# ==================== MONTH NAME ====================
MONTH_NAMES = {
    1: 'Jan', 2: 'Feb', 3: 'Mar', 4: 'Apr', 5: 'May', 6: 'Jun',
    7: 'Jul', 8: 'Aug', 9: 'Sep', 10: 'Oct', 11: 'Nov', 12: 'Dec'
}

month_name = MONTH_NAMES[MONTH]

print("="*100)
print(f"NYKAA RECONCILIATION - {month_name} {YEAR}")
print("="*100)

# ==================== STEP 1: LOAD SALES DATA ====================
print(f"\nStep 1: Loading {month_name} {YEAR} Sales Data...")

sales_filename = os.path.basename(SALES_FILE)

df_sales = pd.read_csv(SALES_FILE, low_memory=False)
df_sales['Order Date'] = pd.to_datetime(df_sales['Order Date'], dayfirst=True)

df_month_sales = df_sales[
    (df_sales['Order Date'].dt.year == YEAR) &
    (df_sales['Order Date'].dt.month == MONTH) &
    (df_sales['MP Name'].str.contains('Nykaa', case=False, na=False))
].copy()

df_month_sales = df_month_sales[['Reference Code', 'Order Status', 'Order Date', 'Selling Price']]
df_month_sales['Reference Code'] = df_month_sales['Reference Code'].astype(str).str.strip('`')
df_month_sales['Unique Sales ID'] = df_month_sales['Reference Code'] + '_' + df_month_sales['Order Status']
df_month_sales['Sales File Name'] = sales_filename

print(f"  Total {month_name} {YEAR} Nykaa orders: {len(df_month_sales)}")

# ==================== STEP 2: LOAD PAYOUT DATA ====================
print(f"\nStep 2: Loading {month_name} {YEAR} Payout Data...")

payout_filename = os.path.basename(PAYOUT_FILE)

df_payout = pd.read_excel(PAYOUT_FILE, sheet_name=PAYOUT_SHEET)
df_payout = df_payout[['externorderno', 'NSV= Net Sale Value', 'FinalStatus', 'Final Payout']].copy()
df_payout['externorderno'] = df_payout['externorderno'].astype(str).str.strip()
df_payout['Payout File Name'] = f"{payout_filename} ({PAYOUT_SHEET})"

print(f"  Total {month_name} {YEAR} payout records: {len(df_payout)}")

# ==================== STEP 3: LOAD RETURN DATA ====================
print("\nStep 3: Loading Return Data...")

df_return = pd.read_excel(RETURN_FILE, sheet_name='Sheet1')
df_return = df_return[['Child Order Number', 'Transporter Remarks', 'EE Status', 'Claim Create Date', 'Claim Status', 'Remarks']].copy()
df_return['Child Order Number'] = df_return['Child Order Number'].astype(str).str.strip()
df_return.rename(columns={'Remarks': 'Return Remarks'}, inplace=True)

print(f"  Total return records (before dedup): {len(df_return)}")

df_return = df_return.sort_values(
    by=['Child Order Number', 'Claim Status', 'Claim Create Date'],
    ascending=[True, False, False],
    na_position='last'
).groupby('Child Order Number', as_index=False).first()

print(f"  Total return records (after dedup): {len(df_return)}")

# ==================== STEP 4: MERGE DATA ====================
print("\nStep 4: Merging Sales, Payout, and Return Data...")

df_reconciliation = df_month_sales.merge(
    df_payout,
    left_on='Reference Code',
    right_on='externorderno',
    how='left'
)

df_reconciliation = df_reconciliation.merge(
    df_return,
    left_on='Reference Code',
    right_on='Child Order Number',
    how='left'
)

df_reconciliation['Multiple Records Flag'] = df_reconciliation.duplicated(subset=['Unique Sales ID'], keep=False).map({True: 'Yes', False: 'No'})

print(f"  After merging: {len(df_reconciliation)} records")

# ==================== STEP 5: LOAD USER'S ACTION MAPPING ====================
print("\nStep 5: Loading YOUR Business Logic...")

df_user_actions = pd.read_csv(USER_ACTIONS_FILE)

# Create lookup dictionary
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

# ==================== STEP 6: DETECT NEW COMBINATIONS ====================
print("\nStep 6: Checking for NEW Status Combinations...")

# Get all combinations from current data
status_cols = ['Order Status', 'FinalStatus', 'Transporter Remarks', 'EE Status', 'Claim Status']
for col in status_cols:
    df_reconciliation[col] = df_reconciliation[col].fillna('nan')

current_combinations = df_reconciliation.groupby(status_cols).agg({
    'Reference Code': 'count',
    'Final Payout': lambda x: x.sum(),
    'Selling Price': lambda x: x.sum()
}).rename(columns={'Reference Code': 'Count'}).reset_index()

# Check for new combinations not in action_mapping
new_combinations = []
for idx, row in current_combinations.iterrows():
    key = (
        str(row['Order Status']),
        str(row['FinalStatus']),
        str(row['Transporter Remarks']),
        str(row['EE Status']),
        str(row['Claim Status'])
    )
    if key not in action_mapping:
        new_combinations.append({
            'Order Status': row['Order Status'],
            'FinalStatus': row['FinalStatus'],
            'Transporter Remarks': row['Transporter Remarks'],
            'EE Status': row['EE Status'],
            'Claim Status': row['Claim Status'],
            'Count': row['Count'],
            'Final Payout': f"{row['Final Payout']:.2f}",
            'Selling Price': f"{row['Selling Price']:.2f}"
        })

if new_combinations:
    print(f"  ⚠️  FOUND {len(new_combinations)} NEW COMBINATIONS not in Decision Template!")
    print(f"  These will be added to Decision Template for you to fill in.")

    # Load existing Decision Template
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill, Font, Border, Side, Alignment

    decision_template_file = 'Z:/8.Shared_Files_Merchant_Accounts/Marketplace Payout report/Nykaa payout reports/Reconcillation report/Decision_Template_For_Review.xlsx'

    wb = load_workbook(decision_template_file)
    ws = wb['All 58 Combinations']

    # Get current max rank
    max_rank = len(action_mapping)

    # Define styles for new rows
    new_fill = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')  # Light pink
    new_font = Font(color='000000', bold=True, size=10)
    border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )

    # Add new combinations at the end
    for new_combo in new_combinations:
        max_rank += 1
        new_row = ws.max_row + 1

        # Add data
        ws.cell(row=new_row, column=1, value=max_rank)  # Rank
        ws.cell(row=new_row, column=2, value=new_combo['Count'])  # Count
        ws.cell(row=new_row, column=3, value='')  # Percentage (will calculate later)
        ws.cell(row=new_row, column=4, value=new_combo['Order Status'])
        ws.cell(row=new_row, column=5, value=new_combo['FinalStatus'])
        ws.cell(row=new_row, column=6, value=new_combo['Transporter Remarks'])
        ws.cell(row=new_row, column=7, value=new_combo['EE Status'])
        ws.cell(row=new_row, column=8, value=new_combo['Claim Status'])
        ws.cell(row=new_row, column=9, value='NEW - Please review')  # CURRENT SYSTEM ACTION
        ws.cell(row=new_row, column=10, value='High')  # CURRENT PRIORITY
        ws.cell(row=new_row, column=11, value='New Combination')  # CURRENT CATEGORY
        ws.cell(row=new_row, column=12, value='')  # YOUR FINAL ACTION (empty for user to fill)
        ws.cell(row=new_row, column=13, value='')  # YOUR PRIORITY
        ws.cell(row=new_row, column=14, value='')  # YOUR CATEGORY
        ws.cell(row=new_row, column=15, value='')  # YOUR NEXT STEPS
        ws.cell(row=new_row, column=16, value='')  # YOUR TIMELINE
        ws.cell(row=new_row, column=17, value='')  # YOUR NOTES
        ws.cell(row=new_row, column=18, value=new_combo['Final Payout'])
        ws.cell(row=new_row, column=19, value=new_combo['Selling Price'])

        # Apply highlighting to new rows (light pink background)
        for col_idx in range(1, 20):
            cell = ws.cell(row=new_row, column=col_idx)
            cell.fill = new_fill
            cell.border = border
            cell.alignment = Alignment(vertical='top', wrap_text=True)
            if col_idx in [12, 13, 14, 15, 16, 17]:  # YOUR columns - yellow + bold
                cell.fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')  # Bright yellow for new empty fields
                cell.font = Font(bold=True, size=11)

    # Save updated template
    wb.save(decision_template_file)
    print(f"  ✅ Decision Template updated with {len(new_combinations)} new combinations!")
    print(f"  📝 Please open Decision Template and fill in YOUR FINAL ACTION for the NEW combinations (highlighted in pink/yellow)")
else:
    print(f"  ✅ No new combinations found. All combinations exist in Decision Template.")

# ==================== STEP 7: APPLY USER'S LOGIC ====================
print("\nStep 7: Applying YOUR Final Actions...")

df_reconciliation['Final Action'] = ''

for idx, row in df_reconciliation.iterrows():
    # Get status values, convert NaN to 'nan' string for lookup
    os = str(row['Order Status'])
    fs = str(row['FinalStatus'])
    tr = str(row['Transporter Remarks'])
    ee = str(row['EE Status'])
    cs = str(row['Claim Status'])

    key = (os, fs, tr, ee, cs)

    if key in action_mapping:
        df_reconciliation.at[idx, 'Final Action'] = action_mapping[key]['final_action']
    else:
        df_reconciliation.at[idx, 'Final Action'] = '🆕 NEW COMBINATION - Please update Decision Template and re-run'

print(f"  Final Actions assigned to {len(df_reconciliation)} records")

# ==================== STEP 8: CATEGORIZE ACTIONS ====================
print("\nStep 8: Categorizing Actions...")

# Define categories based on user's action descriptions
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

df_reconciliation['Action Category'] = ''
df_reconciliation['Action Priority'] = ''

for idx, row in df_reconciliation.iterrows():
    category, priority = categorize_action(row['Final Action'])
    df_reconciliation.at[idx, 'Action Category'] = category
    df_reconciliation.at[idx, 'Action Priority'] = priority

# ==================== STEP 9: ARRANGE COLUMNS ====================
print("\nStep 9: Arranging Final Columns...")

final_columns = [
    'Unique Sales ID',
    'Multiple Records Flag',
    'Final Action',
    'Action Category',
    'Action Priority',
    'Reference Code',
    'externorderno',
    'Child Order Number',
    'Order Date',
    'Selling Price',
    'NSV= Net Sale Value',
    'Final Payout',
    'Order Status',
    'FinalStatus',
    'Transporter Remarks',
    'EE Status',
    'Claim Create Date',
    'Claim Status',
    'Return Remarks',
    'Sales File Name',
    'Payout File Name'
]

df_final = df_reconciliation[final_columns].copy()

# ==================== STEP 10: GENERATE SUMMARY ====================
print("\nStep 10: Generating Summary Statistics...")

total_orders = len(df_final)
matched_orders = df_final['externorderno'].notna().sum()

# Category summary
category_summary = df_final.groupby('Action Category').size().reset_index(name='Count')
category_summary = category_summary.sort_values('Count', ascending=False)

# Priority summary
priority_summary = df_final.groupby('Action Priority').size().reset_index(name='Count')
priority_summary = priority_summary.sort_values('Count', ascending=False)

total_selling_price = df_final['Selling Price'].sum()
total_nsv = df_final['NSV= Net Sale Value'].sum()
total_payout = df_final['Final Payout'].sum()

summary_data = {
    'Metric': [
        'Total Sales Orders',
        'Matched with Payout',
        '',
        'Total Selling Price',
        'Total NSV',
        'Total Final Payout',
        '',
        '=== BY PRIORITY ===',
    ] + list(priority_summary['Action Priority']) + ['', '=== BY CATEGORY (Top 10) ==='] + list(category_summary.head(10)['Action Category']),
    'Value': [
        total_orders,
        matched_orders,
        '',
        f'{total_selling_price:,.2f}',
        f'{total_nsv:,.2f}',
        f'{total_payout:,.2f}',
        '',
        '',
    ] + list(priority_summary['Count']) + ['', ''] + list(category_summary.head(10)['Count'])
}

df_summary = pd.DataFrame(summary_data)

# ==================== STEP 11: CREATE EXCEL OUTPUT ====================
print("\nStep 11: Creating Final Excel File...")

output_file = os.path.join(OUTPUT_DIR, f'Nykaa_Reconciliation_{month_name}_{YEAR}.xlsx')

with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    # Main reconciliation
    df_final.to_excel(writer, sheet_name='Reconciliation', index=False)

    # Summary
    df_summary.to_excel(writer, sheet_name='Summary', index=False)

    # High Priority items
    df_high_priority = df_final[df_final['Action Priority'] == 'High'].sort_values('Action Category')
    df_high_priority.to_excel(writer, sheet_name='High Priority', index=False)

    # By Category
    category_detail = df_final.groupby('Action Category').size().reset_index(name='Count').sort_values('Count', ascending=False)
    category_detail.to_excel(writer, sheet_name='By Category', index=False)

    # By Action
    action_detail = df_final.groupby('Final Action').size().reset_index(name='Count').sort_values('Count', ascending=False)
    action_detail.to_excel(writer, sheet_name='By Action', index=False)

    # Fulfillment Issues (Raise flag)
    df_fulfillment = df_final[df_final['Final Action'].str.contains('Raise flag', case=False, na=False)]
    df_fulfillment.to_excel(writer, sheet_name='Fulfillment Issues', index=False)

    # Return Issues
    df_return_issues = df_final[df_final['Final Action'].str.contains('Return not delivered', case=False, na=False)]
    df_return_issues.to_excel(writer, sheet_name='Return Issues', index=False)

    # Claims Filed
    df_claims = df_final[df_final['Final Action'].str.contains('Claim filled', case=False, na=False)]
    df_claims.to_excel(writer, sheet_name='Claims Filed', index=False)

    # Multiple Records
    df_multiple = df_final[df_final['Multiple Records Flag'] == 'Yes'].sort_values('Reference Code')
    df_multiple.to_excel(writer, sheet_name='Multiple Records', index=False)

    print(f"\nSheets created:")
    print(f"  - Reconciliation: {len(df_final)} records")
    print(f"  - Summary: Statistics")
    print(f"  - High Priority: {len(df_high_priority)} records")
    print(f"  - By Category: {len(category_detail)} categories")
    print(f"  - By Action: {len(action_detail)} unique actions")
    print(f"  - Fulfillment Issues: {len(df_fulfillment)} records")
    print(f"  - Return Issues: {len(df_return_issues)} records")
    print(f"  - Claims Filed: {len(df_claims)} records")
    print(f"  - Multiple Records: {len(df_multiple)} records")

print(f"\n{'='*100}")
print(f"RECONCILIATION COMPLETE FOR {month_name} {YEAR}!")
print(f"{'='*100}")
print(f"\nOutput saved to:")
print(f"  {output_file}")
print(f"\nSummary:")
print(f"  Total Sales Orders: {total_orders}")
print(f"  Matched with Payout: {matched_orders}")
print(f"\nBy Priority:")
for _, row in priority_summary.iterrows():
    print(f"  {row['Action Priority']:15s}: {row['Count']:4d} orders")
print(f"\nTop 5 Categories:")
for _, row in category_summary.head(5).iterrows():
    print(f"  {row['Action Category']:30s}: {row['Count']:4d} orders")
print(f"\nFinancial Summary:")
print(f"  Total Selling Price: Rs.{total_selling_price:,.2f}")
print(f"  Total NSV: Rs.{total_nsv:,.2f}")
print(f"  Total Final Payout: Rs.{total_payout:,.2f}")
print(f"\n{'='*100}")
