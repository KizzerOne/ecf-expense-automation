# Expense to Excel Mapping Review

## Current Mapping Logic

### 1. Expense Data Extraction (from PDFs)
Source fields extracted from PDF receipts:
- `date` → receipt date
- `vendor` → vendor/merchant name
- `amount` → total amount
- `category` → expense category (Transportation, Meals, Mobile, Hotel,Other)
- `description` → expense description
- `invoice_number` → invoice/receipt number
- `amount_excluding_vat` → pre-tax amount (for transportation)
- `vat_amount` → VAT amount (for transportation)
- `total_amount` → total including tax

### 2. Excel Column Mappings (from knowledge base)

According to `excel_format_knowledge.json`, the column mappings are:

| Expense Field | Excel Column | Description |
|---------------|--------------|-------------|
| `from_date` | A | Start date (YYYY-MM-DD) |
| `to_date` | B | End date (DD/MM/YYYY) |
| `project_code` | C | Project code (auto-filled: "C.0020090.1") |
| `customer_name` | D | Customer/visit purpose |
| `transport_mode` | E | Transport mode (e.g., "Taxi(DiDi)") |
| `receipt_number` | F | Sequential receipt number (B1, B2, B3...) |
| `description` | G | Expense description |
| `mobile_phone_amount` | I | Mobile phone expenses |
| `business_transport_amount` | K | Transportation pre-tax amount |
| `business_transport_vat` | L | Transportation VAT |
| `business_meal_amount` | M | Meal total amount |
| `business_hotel_amount` | O | Hotel amount |
| `others_amount` | Q | Other expenses |
| `total_amount` | S | Sum of all amounts |

### 3. Mapping Flow in Code (`excel_writer_xls.py`)

#### Step 1: Initial Expense Data Mapping (Lines 243-254)
```python
expense_data = {
    'receipt_number': expense.get('receipt_number'),
    'from_date': expense.get('date'),  # ← PDF 'date' → Excel 'from_date'
    'to_date': expense.get('date'),    # ← Same date for both
    'project_code': None,              # Will be auto-filled
    'customer_name': expense.get('category') or 'Technical visit',  # ← Uses category
    'transport_mode': expense.get('vendor'),  # ← PDF 'vendor' → Excel 'transport_mode'
    'description': expense.get('description'),
    'amount': expense.get('amount'),
    'category': expense.get('category'),
    'invoice_number': expense.get('invoice_number'),
}
```

#### Step 2: Category-Specific Amount Mapping (Lines 256-268)
```python
if 'transport' in category:
    expense_data['business_transport_amount'] = expense.get('amount_excluding_vat')
    expense_data['business_transport_vat'] = expense.get('vat_amount')
elif 'meal' in category:
    expense_data['business_meal_amount'] = expense.get('total_amount') or expense.get('amount')
```

#### Step 3: Auto-Fill Rules Applied (Lines 270-284)
- Fixed values: `project_code = "C.0020090.1"`
- Sequential: `receipt_number = "B1", "B2", "B3"...`
- Defaults by type:
  - Transportation: `customer_name = "Technical visit"`, `transport_mode = "Taxi(DiDi)"`
  - Meals: `customer_name = "Technical visit"`, `transport_mode = ""`
  - Mobile: `customer_name = "Mobile Phone"`

#### Step 4: Write to Excel (Lines 295-329)
Uses `column_mapping` from knowledge base to map each field to Excel column letter, then writes value.

## Potential Issues & Questions

### Issue 1: Date Format Mismatch
- **Current:** Both `from_date` and `to_date` use same value from `expense.get('date')`
- **Expected:** `from_date` should be YYYY-MM-DD, `to_date` should be DD/MM/YYYY
- **Location:** Line 246

### Issue 2: Vendor vs Transport Mode
- **Current:** `transport_mode` gets `expense.get('vendor')` directly
- **Issue:** For meals, vendor might be a restaurant name, not transport mode
- **Location:** Line 249

### Issue 3: Category as Customer Name
- **Current:** `customer_name = expense.get('category') or 'Technical visit'`
- **Issue:** Using category (e.g., "Transportation") as customer name might not be correct
- **Location:** Line 248

### Issue 4: Amount Mapping Logic
- **Current:** Line 316-317: If field is transport/meal amount and `amount` exists, uses `amount`
- **Issue:** This might override the properly split amounts from lines 260-268
- **Location:** Lines 315-317

### Issue 5: Missing VAT for Meals
- **Current:** Meal amounts are mapped, but VAT calculation for meals is not shown in the mapping
- **Expected:** Meals should have VAT calculated similar to transportation

## Recommendations

1. **Fix Date Mapping:**
   ```python
   from_date = expense.get('date')  # Keep as YYYY-MM-DD
   to_date = convert_to_dd_mm_yyyy(expense.get('date'))  # Convert format
   ```

2. **Fix Transport Mode:**
   ```python
   transport_mode = expense.get('vendor') if 'transport' in category.lower() else ""
   ```

3. **Fix Customer Name:**
   ```python
   customer_name = expense.get('customer_name') or 'Technical visit'
   # Don't use category as customer name
   ```

4. **Fix Amount Override:**
   Remove or fix the override logic on lines 316-317 that might overwrite split amounts.

5. **Add Meal VAT Calculation:**
   ```python
   elif 'meal' in cat_lower:
       expense_data['business_meal_amount'] = expense.get('total_amount') or expense.get('amount')
       # Calculate VAT for meals (typically 6% in China)
       if expense_data['business_meal_amount']:
           total = float(expense_data['business_meal_amount'])
           expense_data['business_meal_vat'] = round(total * 0.06 / 1.06, 2)
   ```

