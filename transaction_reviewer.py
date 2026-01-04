"""
Accounting Transaction Review & Summary Tool
=============================================
A practical tool for organizing and reviewing transaction data before posting.
Performs cleanup, categorization, exception flagging, and summary generation.
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
from datetime import datetime
import re
import os


# =============================================================================
# CONFIGURATION
# =============================================================================

CATEGORY_KEYWORDS = {
    'Office Supplies': [
        'staples', 'office depot', 'officemax', 'paper', 'pens', 'supplies',
        'printer', 'ink', 'toner', 'folders', 'binders', 'sticky notes'
    ],
    'Meals & Entertainment': [
        'restaurant', 'cafe', 'coffee', 'starbucks', 'lunch', 'dinner',
        'grubhub', 'doordash', 'uber eats', 'catering', 'pizza', 'deli'
    ],
    'Travel': [
        'airline', 'delta', 'united', 'american air', 'southwest', 'hotel',
        'marriott', 'hilton', 'hertz', 'enterprise', 'uber', 'lyft', 'taxi',
        'parking', 'gas', 'fuel', 'shell', 'chevron', 'exxon'
    ],
    'Software & Subscriptions': [
        'microsoft', 'adobe', 'google', 'aws', 'azure', 'slack', 'zoom',
        'dropbox', 'github', 'atlassian', 'salesforce', 'hubspot', 'subscription'
    ],
    'Professional Services': [
        'consulting', 'legal', 'attorney', 'accountant', 'cpa', 'audit',
        'advisory', 'contractor', 'freelance'
    ],
    'Utilities & Telecom': [
        'phone', 'internet', 'comcast', 'verizon', 'att', 'electric',
        'water', 'utility', 'telecom', 'wireless'
    ],
    'Marketing & Advertising': [
        'facebook ads', 'google ads', 'linkedin', 'advertising', 'marketing',
        'promotion', 'billboard', 'print ad', 'sponsorship'
    ]
}

REVIEW_THRESHOLDS = {
    'large_expense': 1000.00,
    'very_large_expense': 5000.00
}


# =============================================================================
# DATA CLEANUP FUNCTIONS
# =============================================================================

def load_transactions(filepath):
    """Load transactions from CSV or Excel file."""
    ext = os.path.splitext(filepath)[1].lower()
    
    if ext == '.csv':
        df = pd.read_csv(filepath)
    elif ext in ['.xlsx', '.xls']:
        df = pd.read_excel(filepath)
    else:
        raise ValueError(f"Unsupported file type: {ext}")
    
    # Standardize column names
    df.columns = df.columns.str.strip().str.lower()
    
    return df


def standardize_dates(df):
    """Standardize date formats to YYYY-MM-DD."""
    date_col = None
    for col in df.columns:
        if 'date' in col.lower():
            date_col = col
            break
    
    if date_col is None:
        raise ValueError("No date column found in data")
    
    df['date'] = pd.to_datetime(df[date_col], errors='coerce')
    df['date_formatted'] = df['date'].dt.strftime('%Y-%m-%d')
    
    # Track parsing issues
    df['date_issue'] = df['date'].isna()
    
    return df


def clean_descriptions(df):
    """Clean and standardize transaction descriptions."""
    desc_col = None
    for col in df.columns:
        if 'desc' in col.lower() or 'memo' in col.lower() or 'payee' in col.lower():
            desc_col = col
            break
    
    if desc_col is None:
        raise ValueError("No description column found in data")
    
    # Clean descriptions
    df['description_original'] = df[desc_col].astype(str)
    df['description_clean'] = df['description_original'].apply(lambda x: 
        re.sub(r'\s+', ' ', str(x)).strip().title()
    )
    
    # Remove common noise patterns (reference numbers, dates in description)
    df['description_clean'] = df['description_clean'].apply(lambda x:
        re.sub(r'#\d+', '', str(x)).strip()
    )
    
    return df


def format_amounts(df):
    """Ensure amounts are properly formatted as numbers."""
    amount_col = None
    for col in df.columns:
        if 'amount' in col.lower() or 'value' in col.lower() or 'total' in col.lower():
            amount_col = col
            break
    
    if amount_col is None:
        raise ValueError("No amount column found in data")
    
    # Clean amount values
    df['amount_original'] = df[amount_col]
    
    # Handle string amounts with currency symbols, commas, parentheses
    def parse_amount(val):
        if pd.isna(val):
            return None
        val_str = str(val)
        # Remove currency symbols and commas
        val_str = re.sub(r'[$,]', '', val_str)
        # Handle parentheses as negative
        if '(' in val_str and ')' in val_str:
            val_str = '-' + re.sub(r'[()]', '', val_str)
        try:
            return float(val_str)
        except ValueError:
            return None
    
    df['amount'] = df['amount_original'].apply(parse_amount)
    df['amount_issue'] = df['amount'].isna()
    
    return df


def check_missing_values(df):
    """Flag rows with missing critical values."""
    df['missing_data'] = (
        df['date'].isna() | 
        df['description_clean'].isna() | 
        (df['description_clean'] == '') |
        df['amount'].isna()
    )
    return df


# =============================================================================
# CATEGORIZATION FUNCTIONS
# =============================================================================

def categorize_transaction(description):
    """
    Categorize a transaction based on keyword matching.
    Returns tuple of (category, confidence).
    """
    desc_lower = description.lower()
    
    for category, keywords in CATEGORY_KEYWORDS.items():
        for keyword in keywords:
            if keyword in desc_lower:
                return category, 'Matched'
    
    return 'Other / Review', 'Unmatched'


def apply_categorization(df):
    """Apply categorization to all transactions."""
    results = df['description_clean'].apply(categorize_transaction)
    df['category'] = results.apply(lambda x: x[0])
    df['category_confidence'] = results.apply(lambda x: x[1])
    df['manual_override'] = ''  # Column for manual corrections
    return df


# =============================================================================
# EXCEPTION FLAGGING FUNCTIONS
# =============================================================================

def flag_large_expenses(df):
    """Flag unusually large expenses."""
    df['flag_large'] = df['amount'].abs() >= REVIEW_THRESHOLDS['large_expense']
    df['flag_very_large'] = df['amount'].abs() >= REVIEW_THRESHOLDS['very_large_expense']
    return df


def flag_uncategorized(df):
    """Flag items that couldn't be categorized."""
    df['flag_uncategorized'] = df['category'] == 'Other / Review'
    return df


def find_potential_duplicates(df):
    """Flag transactions that may be duplicates."""
    # Same date, similar amount (within $0.01), similar description
    df['flag_duplicate'] = False
    
    for i, row in df.iterrows():
        if df.loc[i, 'flag_duplicate']:
            continue
            
        matches = df[
            (df.index != i) &
            (df['date'] == row['date']) &
            (abs(df['amount'] - row['amount']) < 0.02) &
            (~df['flag_duplicate'])
        ]
        
        if len(matches) > 0:
            df.loc[i, 'flag_duplicate'] = True
            df.loc[matches.index, 'flag_duplicate'] = True
    
    return df


def generate_review_flags(df):
    """Compile all flags into a review notes column."""
    def build_flag_notes(row):
        notes = []
        if row.get('date_issue'):
            notes.append('DATE PARSE ERROR')
        if row.get('amount_issue'):
            notes.append('AMOUNT PARSE ERROR')
        if row.get('missing_data'):
            notes.append('MISSING DATA')
        if row.get('flag_very_large'):
            notes.append('VERY LARGE EXPENSE')
        elif row.get('flag_large'):
            notes.append('LARGE EXPENSE')
        if row.get('flag_uncategorized'):
            notes.append('NEEDS CATEGORIZATION')
        if row.get('flag_duplicate'):
            notes.append('POSSIBLE DUPLICATE')
        return '; '.join(notes) if notes else ''
    
    df['review_flags'] = df.apply(build_flag_notes, axis=1)
    df['needs_review'] = df['review_flags'] != ''
    
    return df


# =============================================================================
# SUMMARY GENERATION
# =============================================================================

def generate_category_summary(df):
    """Generate expense summary by category."""
    summary = df.groupby('category').agg(
        transaction_count=('amount', 'count'),
        total_amount=('amount', 'sum'),
        avg_amount=('amount', 'mean'),
        min_amount=('amount', 'min'),
        max_amount=('amount', 'max')
    ).round(2)
    
    summary = summary.sort_values('total_amount', ascending=False)
    summary = summary.reset_index()
    
    return summary


def generate_review_items(df):
    """Generate list of items needing review."""
    review_df = df[df['needs_review']].copy()
    
    review_output = review_df[[
        'date_formatted', 'description_clean', 'amount', 
        'category', 'review_flags'
    ]].copy()
    
    review_output.columns = ['Date', 'Description', 'Amount', 'Category', 'Review Notes']
    
    return review_output


# =============================================================================
# EXCEL OUTPUT
# =============================================================================

def create_excel_output(df, category_summary, review_items, output_path):
    """Generate formatted Excel workbook with all outputs."""
    wb = Workbook()
    
    # Styles
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill('solid', fgColor='2F5496')
    currency_format = '$#,##0.00;($#,##0.00);-'
    date_format = 'YYYY-MM-DD'
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    yellow_fill = PatternFill('solid', fgColor='FFFF00')
    light_yellow = PatternFill('solid', fgColor='FFF2CC')
    light_green = PatternFill('solid', fgColor='E2EFDA')
    
    # --- Sheet 1: Summary ---
    ws_summary = wb.active
    ws_summary.title = 'Summary'
    
    # Title
    ws_summary['A1'] = 'Transaction Review Summary'
    ws_summary['A1'].font = Font(bold=True, size=14)
    ws_summary.merge_cells('A1:E1')
    
    # Report info
    ws_summary['A3'] = 'Report Generated:'
    ws_summary['B3'] = datetime.now().strftime('%Y-%m-%d %H:%M')
    ws_summary['A4'] = 'Total Transactions:'
    ws_summary['B4'] = len(df)
    ws_summary['A5'] = 'Items Needing Review:'
    ws_summary['B5'] = len(df[df['needs_review']])
    ws_summary['A6'] = 'Total Expense Amount:'
    ws_summary['B6'] = f"=SUM('All Transactions'!E:E)"
    ws_summary['B6'].number_format = currency_format
    
    # Category summary table
    ws_summary['A8'] = 'Expense Summary by Category'
    ws_summary['A8'].font = Font(bold=True, size=12)
    
    summary_headers = ['Category', 'Count', 'Total Amount', 'Average', 'Min', 'Max']
    for col, header in enumerate(summary_headers, 1):
        cell = ws_summary.cell(row=9, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    
    for row_idx, row_data in enumerate(category_summary.itertuples(index=False), 10):
        ws_summary.cell(row=row_idx, column=1, value=row_data[0]).border = thin_border
        ws_summary.cell(row=row_idx, column=2, value=row_data[1]).border = thin_border
        for col in range(3, 7):
            cell = ws_summary.cell(row=row_idx, column=col, value=row_data[col-1])
            cell.number_format = currency_format
            cell.border = thin_border
    
    # Adjust column widths
    ws_summary.column_dimensions['A'].width = 25
    ws_summary.column_dimensions['B'].width = 15
    ws_summary.column_dimensions['C'].width = 15
    ws_summary.column_dimensions['D'].width = 12
    ws_summary.column_dimensions['E'].width = 12
    ws_summary.column_dimensions['F'].width = 12
    
    # --- Sheet 2: Items for Review ---
    ws_review = wb.create_sheet('Items for Review')
    
    ws_review['A1'] = 'Transactions Requiring Review'
    ws_review['A1'].font = Font(bold=True, size=14)
    ws_review.merge_cells('A1:E1')
    
    review_headers = ['Date', 'Description', 'Amount', 'Category', 'Review Notes']
    for col, header in enumerate(review_headers, 1):
        cell = ws_review.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    
    for row_idx, row_data in enumerate(review_items.itertuples(index=False), 4):
        for col_idx, value in enumerate(row_data, 1):
            cell = ws_review.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if col_idx == 3:  # Amount
                cell.number_format = currency_format
            if col_idx == 5 and value:  # Review notes
                cell.fill = yellow_fill
    
    ws_review.column_dimensions['A'].width = 12
    ws_review.column_dimensions['B'].width = 40
    ws_review.column_dimensions['C'].width = 12
    ws_review.column_dimensions['D'].width = 25
    ws_review.column_dimensions['E'].width = 35
    
    # --- Sheet 3: All Transactions ---
    ws_all = wb.create_sheet('All Transactions')
    
    ws_all['A1'] = 'Complete Transaction Listing'
    ws_all['A1'].font = Font(bold=True, size=14)
    ws_all.merge_cells('A1:G1')
    
    all_headers = ['Date', 'Description', 'Original Description', 'Category', 
                   'Amount', 'Review Flags', 'Manual Override']
    for col, header in enumerate(all_headers, 1):
        cell = ws_all.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    
    output_df = df[['date_formatted', 'description_clean', 'description_original',
                    'category', 'amount', 'review_flags', 'manual_override']].copy()
    
    for row_idx, row_data in enumerate(output_df.itertuples(index=False), 4):
        for col_idx, value in enumerate(row_data, 1):
            cell = ws_all.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if col_idx == 5:  # Amount
                cell.number_format = currency_format
            if col_idx == 6 and value:  # Has review flags
                cell.fill = light_yellow
            if col_idx == 7:  # Manual override - editable
                cell.fill = light_green
    
    ws_all.column_dimensions['A'].width = 12
    ws_all.column_dimensions['B'].width = 35
    ws_all.column_dimensions['C'].width = 35
    ws_all.column_dimensions['D'].width = 25
    ws_all.column_dimensions['E'].width = 12
    ws_all.column_dimensions['F'].width = 30
    ws_all.column_dimensions['G'].width = 20
    
    # --- Sheet 4: Notes ---
    ws_notes = wb.create_sheet('Notes')
    
    ws_notes['A1'] = 'Review Notes & Documentation'
    ws_notes['A1'].font = Font(bold=True, size=14)
    
    notes_content = [
        '',
        'REVIEW PROCESS:',
        '1. Check "Items for Review" tab for flagged transactions',
        '2. Verify categorization on "All Transactions" tab',
        '3. Use "Manual Override" column to correct categories',
        '4. Document any unusual items below',
        '',
        'FLAG DEFINITIONS:',
        f'• LARGE EXPENSE: Amount >= ${REVIEW_THRESHOLDS["large_expense"]:,.2f}',
        f'• VERY LARGE EXPENSE: Amount >= ${REVIEW_THRESHOLDS["very_large_expense"]:,.2f}',
        '• NEEDS CATEGORIZATION: Could not be auto-categorized',
        '• POSSIBLE DUPLICATE: Similar date/amount/description found',
        '• DATE PARSE ERROR: Date could not be interpreted',
        '• AMOUNT PARSE ERROR: Amount could not be interpreted',
        '',
        'REVIEWER NOTES:',
        '(Add notes here during review)',
        '',
        '',
        '',
        '',
        'Reviewed by: _______________________  Date: ___________',
        '',
        'Approved by: _______________________  Date: ___________',
    ]
    
    for row_idx, text in enumerate(notes_content, 3):
        ws_notes.cell(row=row_idx, column=1, value=text)
    
    ws_notes.column_dimensions['A'].width = 60
    
    # Save workbook
    wb.save(output_path)
    
    return output_path


# =============================================================================
# MAIN PROCESSING FUNCTION
# =============================================================================

def process_transactions(input_path, output_path=None):
    """
    Main function to process transactions and generate review output.
    
    Args:
        input_path: Path to CSV or Excel file with transactions
        output_path: Path for output Excel file (optional)
    
    Returns:
        Path to generated Excel file
    """
    if output_path is None:
        base = os.path.splitext(input_path)[0]
        output_path = f"{base}_reviewed.xlsx"
    
    print(f"Loading transactions from: {input_path}")
    df = load_transactions(input_path)
    print(f"  Loaded {len(df)} transactions")
    
    print("Cleaning and standardizing data...")
    df = standardize_dates(df)
    df = clean_descriptions(df)
    df = format_amounts(df)
    df = check_missing_values(df)
    
    print("Categorizing transactions...")
    df = apply_categorization(df)
    categorized = len(df[df['category_confidence'] == 'Matched'])
    print(f"  Auto-categorized: {categorized}/{len(df)} ({100*categorized/len(df):.1f}%)")
    
    print("Flagging items for review...")
    df = flag_large_expenses(df)
    df = flag_uncategorized(df)
    df = find_potential_duplicates(df)
    df = generate_review_flags(df)
    review_count = len(df[df['needs_review']])
    print(f"  Items needing review: {review_count}")
    
    print("Generating summaries...")
    category_summary = generate_category_summary(df)
    review_items = generate_review_items(df)
    
    print(f"Creating Excel output: {output_path}")
    create_excel_output(df, category_summary, review_items, output_path)
    
    print("\n" + "="*50)
    print("PROCESSING COMPLETE")
    print("="*50)
    print(f"Total transactions: {len(df)}")
    print(f"Auto-categorized:   {categorized} ({100*categorized/len(df):.1f}%)")
    print(f"Items for review:   {review_count}")
    print(f"Output saved to:    {output_path}")
    print("="*50)
    
    return output_path


# =============================================================================
# COMMAND LINE INTERFACE
# =============================================================================

if __name__ == '__main__':
    import sys
    
    if len(sys.argv) < 2:
        print("Usage: python transaction_reviewer.py <input_file> [output_file]")
        print("  input_file:  CSV or Excel file with transactions")
        print("  output_file: (Optional) Path for output Excel file")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None
    
    process_transactions(input_file, output_file)