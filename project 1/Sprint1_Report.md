# Sprint 1 Assignment Notes

## Part 1: Data Preparation
- Raw workbook sheets: Transactions_Raw, Customers_Raw, Marketing_Raw, Inventory_Raw.
- Cleaned workbook: Sprint1_Cleaned_Pack.xlsx.
- Main CSV deliverable: DataDriven_TeamName_Sprint1.csv.
- Customer IDs were masked and emails were replaced with redacted placeholders.
- Dates were standardized to ISO format where possible.
- Nonpositive sales values were set to missing instead of being forced into a false positive value.
- Negative reach and stock values were corrected to positive values because those fields cannot be negative in a business context.
- Missing campaign IDs and SKUs were replaced with surrogate identifiers to preserve row integrity.
- Obvious label issues were standardized: state names, channel names, product typos, and price formats.

### Part 1 summary
- Transactions with parseable dates: 203 / 300
- Customers after deduplication: 200
- Marketing rows repaired for missing campaign IDs: 30
- Inventory rows repaired for missing SKUs: 20

## Part 2: EDA and Business Framing
**Problem statement**: How can BlueCart identify the customer, regional, and marketing drivers that most influence sales while keeping the data privacy-compliant and analysis-ready?

**Preliminary KPIs**:
- Total sales
- Average order value
- Orders by state
- Channel click-through rate
- Inventory stock level

**Guiding questions**:
- Which states generate the highest sales and order volume?
- Which marketing channels deliver the best engagement based on CTR?
- Which products or stock levels need operational attention because of inventory risk?

## Key metrics from the cleaned join
- Joined transaction/customer rows: 225
- Valid sales rows: 225
- Total valid sales: 30544.54
- Average valid sales: 135.75

## Notes for the slides
- Part 1 should present the cleaning and documentation workflow.
- Part 2 should present the privacy masking, EDA visuals, problem statement, KPIs, and guiding questions.