# Comprehensive Training Summary

## Overview
The system has been trained to understand expense claim Excel forms using DeepSeek AI. The training covers four critical aspects:

## 1. What Information to Extract from PDFs

The system learned to extract the following required fields:
- **receipt_date**: Date from invoice (format: YYYY-MM-DD)
  - Patterns: "开票日期 :", "开票日期：", "开票日期"
  
- **invoice_number**: Invoice/receipt number
  - Patterns: "发票号码 :", "发票号码：", "发票号码"
  
- **amount_excluding_vat**: Pre-tax amount
  - Patterns: "金  额", "金额", "合 计", "合计"
  
- **vat_amount**: Tax amount
  - Patterns: "税  额", "税额"
  
- **total_amount**: Total including tax
  - Patterns: "价税合计", "价 税 合 计", "（小写）"
  
- **vendor_name**: Company/vendor name
  - Patterns: "销售方", "名称：", "销 售 方 信 息"
  
- **expense_type**: Category (Transportation, Meals, Mobile, etc.)
  - Based on project name patterns: "*运输服务*", "*餐饮服务*"
  
- **trip_dates**: Date range for transportation
  - Patterns: "行程起止日期：", "上车时间"
  
- **trip_locations**: From/to locations
  - Patterns: "起点", "终点", "出发地", "到达地"

## 2. How to Map to Excel

### Excel Structure
- **Target Sheet**: Sheet1
- **Header Row**: 5
- **Data Start Row**: 7

### Column Mappings
| Field | Column | Format | Notes |
|-------|--------|--------|-------|
| from_date | A | YYYY-MM-DD | Start date |
| to_date | B | DD/MM/YYYY | End date |
| project_code | C | Text | Pattern: C.0020090.x |
| customer_name | D | Text | Visit purpose |
| transport_mode | E | Text | "Taxi(DiDi)" or empty |
| receipt_number | F | Text | Sequential: B1, B2, B3... |
| description | G | Text | Multi-line description |
| mobile_phone_amount | H | Number | Mobile expenses |
| business_transport_amount | I | Number | Transport pre-tax |
| business_transport_vat | J | Number | Transport VAT |
| business_meal_amount | K | Number | Meal total |
| business_meal_vat | L | Number | Meal VAT |
| business_hotel_amount | M | Number | Hotel amount |
| business_hotel_vat | N | Number | Hotel VAT |
| others_amount | O | Number | Other expenses |
| others_vat | P | Number | Other VAT |
| total_amount | Q | Number | Sum of all amounts |

## 3. Information to Add Automatically

### Fixed Values (Always Applied)
- **project_code** (Column C): "C.0020090.1"
- **currency** (Column R3): "RMB"
- **base_location** (Column K3): "Shanghai"
- **department** (Column M3): "CTO"
- **employee_name** (Column A3): "Yichi Chen"
- **employee_number** (Column G3): "159259"

### Sequential Fields
- **receipt_number** (Column F): Generated as B1, B2, B3... based on expense index

### Calculated Fields
- **total_amount** (Column Q): Sum of all expense amounts + VAT
- Formula: I7+J7+K7+L7+M7+N7+O7+P7+H7

### Default Values by Expense Type

**Transportation:**
- customer_name: "Technical visit"
- transport_mode: "Taxi(DiDi)"
- amount_column: I (pre-tax)
- vat_column: J

**Meals:**
- customer_name: "Technical visit"
- transport_mode: "" (empty)
- amount_column: K (total including tax)
- vat_column: L

**Mobile:**
- customer_name: "Mobile Phone"
- transport_mode: "" (empty)
- amount_column: H
- vat_column: "" (none)

## 4. Information to Ask User

### Always Ask (Required User Input)
1. **description** (Column G)
   - Reason: Needs business context for trip purposes
   - Prompt: "Please provide description/reason for this expense (e.g., T9-GeoP, Business Entertainment - customer name)"

2. **customer_name** (Column D)
   - Reason: Needs business context for visit purpose
   - Prompt: "Please specify customer/visit purpose (e.g., Technical visit, Business Entertainment)"

### Ask If Missing
1. **from_date** (Column A)
   - When: Date not found in PDF or ambiguous
   - Prompt: "Please specify the start date for this expense (YYYY-MM-DD format)"

2. **to_date** (Column B)
   - When: Date not found in PDF or ambiguous
   - Prompt: "Please specify the end date for this expense (DD/MM/YYYY format)"

### Ask If Unclear
1. **expense_category**
   - When: Cannot determine if transportation, meal, or other
   - Prompt: "Please categorize this expense: Transportation, Meal, Mobile, or Other?"

## Validation Rules

### Required for Completion
- receipt_number
- from_date
- to_date
- project_code
- customer_name
- description
- total_amount

### Quality Checks
- Dates must be valid
- Amounts must sum correctly
- Receipt numbers must be sequential
- VAT rates must match expense type

### Error Handling
- Highlight incomplete rows in red
- Show validation errors before submission
- Require user confirmation for ambiguous data

## Usage

The system will:
1. **Extract** information from PDFs using learned patterns
2. **Map** extracted data to correct Excel columns
3. **Auto-fill** fixed values, sequential numbers, and calculated fields
4. **Prompt** user for missing or unclear information when needed

All learned knowledge is stored in `excel_format_knowledge.json` and reused for future processing.

