# Accounting Transaction Review & Summary Tool

A practical accounting support tool that helps organize and review transaction data before posting to the general ledger. This project simulates common entry-level accounting work: transaction cleanup, expense classification, and preparing information for journal entry review.

---

## Project Structure

```
transaction_review_tool/
│
├── transaction_reviewer.py      # Main application code
├── sample_transactions.csv      # Example input file (bank/CC export)
├── sample_transactions_reviewed.xlsx   # Generated output report
└── README.md                    # This documentation file
```

---

## Project Overview

### The Problem This Solves

Every month, accounting teams receive raw transaction data from banks and credit card companies. Before this data can be posted to the accounting system, someone needs to:

- Clean up messy descriptions
- Categorize each expense to the right account
- Flag unusual items for manager review
- Summarize activity for reporting

This tool automates the repetitive parts while keeping humans in control of the decisions that matter.

### Who Would Use This

- Staff Accountants preparing monthly transaction reviews
- Accounts Payable clerks processing expense reports
- Bookkeepers organizing client transaction data
- Controllers reviewing expense activity before close

---

## What the Tool Does

### Step 1: Import Transaction Data

The tool reads standard bank or credit card exports (CSV or Excel files) containing:

| Date | Description | Amount |
|------|-------------|--------|
| 2024-01-03 | STAPLES OFFICE SUPPLIES #1234 | $42.87 |
| 2024-01-05 | STARBUCKS COFFEE #8821 | $8.45 |
| 2024-01-08 | DELTA AIR LINES #0123456789 | $487.00 |

This matches what you'd download from any online banking portal.

### Step 2: Clean and Standardize Data

The tool performs basic data preparation:

| Task | What It Does | Why It Matters |
|------|--------------|----------------|
| **Date Standardization** | Converts all dates to YYYY-MM-DD format | Ensures consistency regardless of bank format |
| **Description Cleanup** | Removes extra spaces, standardizes capitalization | Makes transactions easier to read and search |
| **Amount Formatting** | Ensures all amounts are proper numbers | Catches issues like "$1,234" stored as text |
| **Missing Value Check** | Identifies incomplete records | Prevents posting errors downstream |

**This demonstrates attention to detail, not just automation.**

### Step 3: Expense Categorization

Transactions are grouped into standard expense categories:

| Category | Example Transactions |
|----------|---------------------|
| **Office Supplies** | Staples, Office Depot, paper, printer ink |
| **Meals & Entertainment** | Restaurants, Starbucks, GrubHub, catering |
| **Travel** | Airlines, hotels, Uber, rental cars, parking, fuel |
| **Software & Subscriptions** | Microsoft, Adobe, Slack, Zoom, AWS |
| **Professional Services** | Legal fees, consulting, contractors |
| **Utilities & Telecom** | Phone, internet, electric bills |
| **Marketing & Advertising** | Facebook Ads, Google Ads, print advertising |
| **Other / Review** | Items that couldn't be categorized automatically |

**How categorization works:**
- Simple keyword matching (e.g., "Staples" → Office Supplies)
- Basic rules-based logic
- Manual override column for corrections

> *"Some classification is assisted by simple rules and basic suggestions, but everything is reviewed manually before posting."*

**This is the sweet spot** — showing you can work with modern tools while maintaining professional judgment.

### Step 4: Flag Items for Review

The tool automatically flags transactions that need human attention:

| Flag Type | Trigger | Why It's Flagged |
|-----------|---------|------------------|
| **Large Expense** | Amount ≥ $1,000 | May need additional approval |
| **Very Large Expense** | Amount ≥ $5,000 | Requires manager review |
| **Needs Categorization** | No keyword match found | Human judgment needed |
| **Possible Duplicate** | Same date + similar amount | Could be a posting error |
| **Data Issue** | Missing date or amount | Cannot process without correction |

**This demonstrates:**
- Professional skepticism
- Internal control awareness
- Good judgment about what needs escalation

### Step 5: Generate Summary Report

The tool creates a formatted Excel workbook with four tabs:

#### Tab 1: Summary
- Report generation date and time
- Total transaction count
- Number of items needing review
- Expense breakdown by category with totals

#### Tab 2: Items for Review
- Only transactions that were flagged
- Clear explanation of why each item needs attention
- Yellow highlighting for visibility

#### Tab 3: All Transactions
- Complete listing of every transaction
- Original and cleaned descriptions side-by-side
- **Green "Manual Override" column** for making corrections
- Review flags visible for each item

#### Tab 4: Notes
- Space for reviewer documentation
- Flag definitions for reference
- Sign-off lines for reviewer and approver

---

## Sample Output

When you run the tool on the included sample data (49 transactions), you get:

```
==================================================
PROCESSING COMPLETE
==================================================
Total transactions: 49
Auto-categorized:   43 (87.8%)
Items for review:   12
Output saved to:    sample_transactions_reviewed.xlsx
==================================================
```

**Results breakdown:**
- 43 of 49 transactions (88%) were automatically categorized
- 12 items were flagged for review, including:
  - 2 potential duplicates (same Starbucks charge on same day)
  - 4 large expenses over $1,000
  - 1 transaction with missing date
  - 6 items that couldn't be categorized

---

## How to Use

### Basic Usage

```
python transaction_reviewer.py <input_file> [output_file]
```

### Examples

**Process a bank export:**
```
python transaction_reviewer.py january_bank_statement.csv
```
*Creates: january_bank_statement_reviewed.xlsx*

**Process with custom output name:**
```
python transaction_reviewer.py q1_expenses.xlsx q1_expense_review.xlsx
```

### Input File Requirements

Your file needs three columns (names are flexible):

| Required Info | Accepted Column Names |
|---------------|----------------------|
| Transaction date | Date, Trans Date, Posted Date |
| Description | Description, Memo, Payee, Merchant |
| Amount | Amount, Value, Total, Debit/Credit |

The tool handles common format variations:
- Dates: 2024-01-15, 01/15/2024, 1/15/24, Jan 15 2024
- Amounts: 123.45, $123.45, (123.45), -123.45, "1,234.56"

---

## Technical Requirements

**Software needed:**
- Python 3.8 or higher
- pandas library (data processing)
- openpyxl library (Excel file creation)

**Installation:**
```
pip install pandas openpyxl
```

---

## Skills Demonstrated

This project shows employers:

| Skill | How It's Demonstrated |
|-------|----------------------|
| **Accounting workflow knowledge** | Follows standard transaction review process |
| **Data accuracy focus** | Validates dates, amounts, catches duplicates |
| **Excel proficiency** | Creates professional formatted workbooks |
| **Internal control awareness** | Flags large/unusual items for review |
| **Professional judgment** | Identifies what needs human attention |
| **Process documentation** | Clear audit trail with notes and sign-offs |
| **Technology comfort** | Uses modern tools appropriately |
| **Practical problem-solving** | Addresses real accounting pain points |

---

## Important Notes

### What This Tool Does NOT Do

- ❌ Does not post transactions to any accounting system
- ❌ Does not make final categorization decisions
- ❌ Does not replace accountant judgment
- ❌ Does not process payments or move money

### What This Tool DOES Do

- ✅ Saves time on repetitive data cleanup
- ✅ Catches potential errors before they become problems
- ✅ Creates clear documentation for review
- ✅ Helps organize work for efficient processing

---

## Project Context

This tool was built to demonstrate practical accounting technology skills. It represents the type of work that entry-level and staff accountants do regularly — taking raw data, cleaning it up, organizing it, and preparing it for review.

The goal is not to automate away accounting jobs, but to show comfort with the tools that make accountants more efficient and accurate.

---

*Built as a portfolio project demonstrating accounting workflow automation skills.*