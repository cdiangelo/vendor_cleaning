# Excel Vendor Cleaning Plugin

A VBA-based Excel tool that matches actual GL ledger lines against budget strings to identify vendor associations. Designed for finance teams who need to clean and reconcile vendor details, especially when adjustment entries (accruals, amortization, reclasses, manual JEs) lack clean vendor information.

## How It Works

The tool runs a **multi-stage matching pipeline** on each actuals line, ordered by confidence:

1. **Manual Overrides** - Pre-configured rules that always take precedence (100% confidence)
2. **Exact Match** - Direct vendor name match between actuals description and budget vendor names (90-100%)
3. **Alias Match** - Lookup of known abbreviations/alternate names (e.g., "MSFT" -> "Microsoft") (65-85%)
4. **Account Code Match** - Matches by GL account + cost center when descriptions fail (65-75%)
5. **Fuzzy / Token Match** - Splits descriptions into tokens and scores similarity (40-85%)

Adjustment entries (detected by keywords like "ACCRUAL", "AMORT", "RECLASS", "JE") receive confidence penalties since their vendor attribution is inherently less certain.

## Sheet Layout

### Actuals (input)
| Column | Field |
|--------|-------|
| A | Post Date |
| B | Account Code |
| C | Cost Center |
| D | Department |
| E | Description / Memo |
| F | Vendor (raw, may be blank) |
| G | Amount |
| H | Source / Journal Type |
| I | Reference / PO# |

### Budget (input)
| Column | Field |
|--------|-------|
| A | Line Reference / ID |
| B | Account Code |
| C | Cost Center |
| D | Department |
| E | Vendor Name |
| F | Description |
| G | Budget Amount |
| H | Category |

### Config (configuration)
- **Columns A-B**: Settings (fuzzy threshold, amount tolerance)
- **Columns K-L**: Vendor aliases (abbreviation -> canonical name)
- **Columns N-P**: Manual overrides (account code + description pattern -> vendor)

### Results (output)
Auto-generated with all actuals fields plus: Matched Vendor, Budget Line Ref, Confidence %, Match Method, Review Flag, and Notes. Color-coded by confidence level with summary statistics at the bottom.

## Installation

1. Open your Excel workbook (or a new one)
2. Press `Alt+F11` to open the VBA Editor
3. Import the `.bas` modules from `src/`:
   - `ModVendorCleaner.bas` - Core matching engine
   - `ModDataTypes.bas` - Data structures and sheet I/O
   - `ModUI.bas` - Toolbar, shortcuts, and UI helpers
4. Import `ThisWorkbook.cls` into the ThisWorkbook object (replace its code)
5. Save as `.xlsm` (macro-enabled workbook)
6. Close and reopen - the toolbar will appear automatically

## Usage

1. **Setup Template** (toolbar button or `Ctrl+Shift+T`) - Creates Actuals, Budget, and Config sheets with headers
2. Paste your actuals data into the **Actuals** sheet
3. Paste your budget detail into the **Budget** sheet
4. Optionally configure aliases and overrides on the **Config** sheet
5. **Run Vendor Clean** (toolbar button or `Ctrl+Shift+V`)
6. Review the **Results** sheet - fix any "REVIEW" flagged rows
7. Use **Remap Selected** (`Ctrl+Shift+R`) to manually reassign vendors
8. **Export Results** to a clean workbook for distribution

## Keyboard Shortcuts

| Shortcut | Action |
|----------|--------|
| `Ctrl+Shift+V` | Run Vendor Cleaning |
| `Ctrl+Shift+T` | Setup Template Sheets |
| `Ctrl+Shift+R` | Remap Selected Rows |

## Confidence Scoring

| Level | Range | Color | Meaning |
|-------|-------|-------|---------|
| High | >= 85% | Green | Strong match, likely correct |
| Medium | 65-84% | Yellow | Probable match, worth verifying |
| Low | 40-64% | Orange | Weak match, needs review |
| None | 0% | Red | No match found |

## Extending

- **Add vendor aliases**: Config sheet, columns K-L under the "ALIASES" header
- **Add overrides**: Config sheet, columns N-P under the "OVERRIDES" header (use `*` as wildcard for description)
- **Adjust sensitivity**: Config sheet, "Fuzzy Match Threshold" setting (default 0.4)
