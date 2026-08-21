from __future__ import annotations

import csv
import math
import re
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font


ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "BlueCart_DataVault_Sprint1_Dataset (1).xlsx"
OUTPUT_XLSX = ROOT / "Sprint1_Cleaned_Pack.xlsx"
OUTPUT_CSV = ROOT / "DataDriven_TeamName_Sprint1.csv"
OUTPUT_REPORT = ROOT / "Sprint1_Report.md"


def to_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def parse_date(value: object) -> str | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    text = to_text(value)
    formats = [
        "%Y-%m-%d",
        "%Y-%d-%m",
        "%d/%m/%Y",
        "%Y/%m/%d",
        "%m/%d/%Y",
        "%Y/%d/%m",
    ]
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    return None


def parse_number(value: object) -> float | None:
    if value in (None, ""):
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and math.isnan(value):
            return None
        return float(value)
    text = to_text(value)
    text = text.replace(",", "")
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    if not match:
        return None
    return float(match.group(0))


def normalize_state(value: object) -> str:
    text = to_text(value)
    return text.title()


def normalize_channel(value: object) -> str:
    text = to_text(value)
    channel_map = {
        "InstaAds": "Instagram Ads",
    }
    return channel_map.get(text, text)


def parse_ctr(value: object) -> float | None:
    number = parse_number(value)
    if number is None:
        return None
    if isinstance(value, str) and "%" in value:
        return round(number / 100.0, 4)
    if number > 1:
        return round(number / 100.0, 4)
    return round(number, 4)


def parse_price(value: object) -> tuple[str | None, float | None]:
    if value in (None, ""):
        return None, None
    text = to_text(value)
    currency = None
    amount = parse_number(text)
    lower = text.lower()
    if text.startswith("AUD$") or "aud" in lower:
        currency = "AUD"
    elif text.startswith("USD") or "dollar" in lower or text.startswith("$"):
        currency = "USD"
    elif text.startswith("€"):
        currency = "EUR"
    elif text.startswith("£"):
        currency = "GBP"
    if currency is None and amount is not None:
        currency = "USD"
    return currency, amount


def mask_customer_id(raw_id: object, mapping: dict[str, str]) -> str | None:
    text = to_text(raw_id)
    if not text:
        return None
    return mapping.get(text)


def build_customer_mask_map(customers_raw: list[dict[str, object]]) -> dict[str, str]:
    ids = sorted({to_text(row.get("Cust_ID")) for row in customers_raw if to_text(row.get("Cust_ID"))})
    return {customer_id: f"C{index:03d}" for index, customer_id in enumerate(ids, start=1)}


def load_sheet_rows(sheet_name: str) -> tuple[list[str], list[dict[str, object]]]:
    wb = load_workbook(SOURCE, data_only=True, read_only=True)
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    headers = [to_text(value) for value in rows[0]]
    records: list[dict[str, object]] = []
    for row in rows[1:]:
        record = {headers[index]: row[index] if index < len(row) else None for index in range(len(headers))}
        records.append(record)
    wb.close()
    return headers, records


def dedupe_rows(rows: list[dict[str, object]], columns: list[str]) -> list[dict[str, object]]:
    seen: set[tuple[object, ...]] = set()
    cleaned: list[dict[str, object]] = []
    for row in rows:
        key = tuple(row.get(column) for column in columns)
        if key in seen:
            continue
        seen.add(key)
        cleaned.append(row)
    return cleaned


def main() -> None:
    _, customers_raw = load_sheet_rows("Customers_Raw")
    customer_mask_map = build_customer_mask_map(customers_raw)

    _, transactions_raw = load_sheet_rows("Transactions_Raw")
    _, marketing_raw = load_sheet_rows("Marketing_Raw")
    _, inventory_raw = load_sheet_rows("Inventory_Raw")

    transactions_clean: list[dict[str, object]] = []
    invalid_sales = 0
    parsed_transaction_dates = 0
    for row in transactions_raw:
        sales = parse_number(row.get("Total_Sales"))
        if sales is None or sales <= 0:
            sales = None
            invalid_sales += 1
        order_date = parse_date(row.get("Order_Date"))
        if order_date:
            parsed_transaction_dates += 1
        transactions_clean.append(
            {
                "Order_ID": to_text(row.get("Order_ID")),
                "Customer_ID_Masked": mask_customer_id(row.get("Customer_ID"), customer_mask_map),
                "Order_Date": order_date,
                "Total_Sales": sales,
            }
        )

    customers_clean: list[dict[str, object]] = []
    for row in customers_raw:
        raw_id = to_text(row.get("Cust_ID"))
        masked_id = customer_mask_map.get(raw_id)
        if not masked_id:
            continue
        customers_clean.append(
            {
                "Customer_ID_Masked": masked_id,
                "Customer_Name": to_text(row.get("Customer_Name")),
                "Email_Masked": f"{masked_id.lower()}@redacted.local",
                "State": normalize_state(row.get("State")),
            }
        )
    customers_clean = dedupe_rows(customers_clean, ["Customer_ID_Masked", "Customer_Name", "Email_Masked", "State"])

    marketing_clean: list[dict[str, object]] = []
    missing_campaign_ids = 0
    negative_reach_count = 0
    parsed_marketing_dates = 0
    for row in marketing_raw:
        campaign_id = to_text(row.get("Campaign_ID"))
        if not campaign_id:
            missing_campaign_ids += 1
            campaign_id = f"MKT_MISSING_{missing_campaign_ids:03d}"
        date_value = parse_date(row.get("Date"))
        if date_value:
            parsed_marketing_dates += 1
        reach = parse_number(row.get("Reach"))
        if reach is not None and reach < 0:
            reach = abs(reach)
            negative_reach_count += 1
        ctr = parse_ctr(row.get("CTR (%)"))
        marketing_clean.append(
            {
                "Campaign_ID": campaign_id,
                "Channel": normalize_channel(row.get("Channel")),
                "Campaign_Date": date_value,
                "Reach": int(reach) if reach is not None and float(reach).is_integer() else reach,
                "CTR": ctr,
            }
        )

    inventory_clean: list[dict[str, object]] = []
    missing_sku_ids = 0
    negative_stock_count = 0
    for row in inventory_raw:
        sku = to_text(row.get("SKU"))
        if not sku:
            missing_sku_ids += 1
            sku = f"SKU_MISSING_{missing_sku_ids:03d}"
        product_name = to_text(row.get("Product_Name")).replace("Prodct", "Product")
        stock = parse_number(row.get("Stock"))
        if stock is not None and stock < 0:
            stock = abs(stock)
            negative_stock_count += 1
        currency, amount = parse_price(row.get("Unit_Price"))
        inventory_clean.append(
            {
                "SKU": sku,
                "Product_Name": product_name,
                "Stock": int(stock) if stock is not None and float(stock).is_integer() else stock,
                "Unit_Price_Currency": currency,
                "Unit_Price_Amount": amount,
            }
        )

    customers_by_id = {row["Customer_ID_Masked"]: row for row in customers_clean}
    analysis_rows: list[dict[str, object]] = []
    joined_rows = 0
    for row in transactions_clean:
        customer_row = customers_by_id.get(row["Customer_ID_Masked"] or "")
        if customer_row:
            joined_rows += 1
        analysis_rows.append(
            {
                "Order_ID": row["Order_ID"],
                "Customer_ID_Masked": row["Customer_ID_Masked"],
                "Order_Date": row["Order_Date"],
                "Total_Sales": row["Total_Sales"],
                "Customer_Name": customer_row["Customer_Name"] if customer_row else None,
                "Email_Masked": customer_row["Email_Masked"] if customer_row else None,
                "State": customer_row["State"] if customer_row else None,
            }
        )

    valid_sales = [row["Total_Sales"] for row in analysis_rows if isinstance(row["Total_Sales"], (int, float))]
    state_sales: dict[str, list[float]] = defaultdict(list)
    for row in analysis_rows:
        state = row.get("State")
        sales = row.get("Total_Sales")
        if state and isinstance(sales, (int, float)):
            state_sales[str(state)].append(float(sales))

    top_states = sorted(
        (
            (state, len(values), sum(values))
            for state, values in state_sales.items()
        ),
        key=lambda item: item[2],
        reverse=True,
    )[:5]

    channel_ctr = defaultdict(list)
    for row in marketing_clean:
        ctr = row["CTR"]
        if isinstance(ctr, (int, float)):
            channel_ctr[str(row["Channel"])].append(float(ctr))
    channel_ctr_summary = sorted(
        ((channel, sum(values) / len(values)) for channel, values in channel_ctr.items() if values),
        key=lambda item: item[1],
        reverse=True,
    )

    total_sales = sum(valid_sales)
    avg_sales = total_sales / len(valid_sales) if valid_sales else 0
    median_sales = sorted(valid_sales)[len(valid_sales) // 2] if valid_sales else 0

    dictionary_rows = [
        ("Transactions_Clean", "Order_ID", "Identifier", "Nominal", "Unique order identifier"),
        ("Transactions_Clean", "Customer_ID_Masked", "Identifier", "Nominal", "Masked customer key shared with Customers_Clean"),
        ("Transactions_Clean", "Order_Date", "Date", "Temporal", "Order date standardized to ISO format"),
        ("Transactions_Clean", "Total_Sales", "Numeric", "Continuous", "Positive sales value; invalid nonpositive values set to missing"),
        ("Customers_Clean", "Customer_ID_Masked", "Identifier", "Nominal", "Privacy-preserving customer key"),
        ("Customers_Clean", "Customer_Name", "Text", "Nominal", "Customer name from source data"),
        ("Customers_Clean", "Email_Masked", "Text", "Nominal", "Masked email address for privacy compliance"),
        ("Customers_Clean", "State", "Text", "Nominal", "US state standardized to title case"),
        ("Marketing_Clean", "Campaign_ID", "Identifier", "Nominal", "Campaign identifier; missing values replaced with surrogate IDs"),
        ("Marketing_Clean", "Channel", "Text", "Nominal", "Marketing channel with labels standardized"),
        ("Marketing_Clean", "Campaign_Date", "Date", "Temporal", "Campaign date standardized to ISO format"),
        ("Marketing_Clean", "Reach", "Numeric", "Discrete", "Audience reach; negative values corrected to positive"),
        ("Marketing_Clean", "CTR", "Numeric", "Continuous", "Click-through rate stored as decimal fraction"),
        ("Inventory_Clean", "SKU", "Identifier", "Nominal", "Product stock keeping unit; missing values replaced with surrogate IDs"),
        ("Inventory_Clean", "Product_Name", "Text", "Nominal", "Product name; obvious typos corrected"),
        ("Inventory_Clean", "Stock", "Numeric", "Discrete", "Units on hand; negative values corrected to positive"),
        ("Inventory_Clean", "Unit_Price_Currency", "Text", "Nominal", "Currency code standardized from mixed price formats"),
        ("Inventory_Clean", "Unit_Price_Amount", "Numeric", "Continuous", "Numeric unit price extracted from source text"),
    ]

    wb = Workbook()
    default = wb.active
    wb.remove(default)

    summary_ws = wb.create_sheet("Summary")
    summary_rows = [
        ("Source workbook", SOURCE.name),
        ("Transactions raw rows", len(transactions_raw)),
        ("Customers raw rows", len(customers_raw)),
        ("Marketing raw rows", len(marketing_raw)),
        ("Inventory raw rows", len(inventory_raw)),
        ("Transactions parsed dates", parsed_transaction_dates),
        ("Transactions nonpositive sales removed", invalid_sales),
        ("Customers deduplicated rows", len(customers_raw) - len(customers_clean)),
        ("Marketing missing campaign IDs repaired", missing_campaign_ids),
        ("Marketing negative reach corrected", negative_reach_count),
        ("Marketing parsed dates", parsed_marketing_dates),
        ("Inventory missing SKU repaired", missing_sku_ids),
        ("Inventory negative stock corrected", negative_stock_count),
        ("Joined transaction/customer rows", joined_rows),
        ("Valid sales rows", len(valid_sales)),
        ("Total valid sales", round(total_sales, 2)),
        ("Average valid sales", round(avg_sales, 2)),
        ("Median valid sales", round(median_sales, 2)),
    ]
    summary_ws.append(["Metric", "Value"])
    for metric, value in summary_rows:
        summary_ws.append([metric, value])
    summary_ws.append([])
    summary_ws.append(["Top states by sales", "Orders", "Sales"])
    for state, order_count, sales_sum in top_states:
        summary_ws.append([state, order_count, round(sales_sum, 2)])
    summary_ws.append([])
    summary_ws.append(["Top channels by average CTR", "Average CTR"])
    for channel, ctr in channel_ctr_summary:
        summary_ws.append([channel, round(ctr, 4)])
    for cell in summary_ws[1]:
        cell.font = Font(bold=True)

    def write_sheet(name: str, rows: list[dict[str, object]]) -> None:
        ws = wb.create_sheet(name)
        if not rows:
            return
        headers = list(rows[0].keys())
        ws.append(headers)
        for row in rows:
            ws.append([row.get(header) for header in headers])
        for cell in ws[1]:
            cell.font = Font(bold=True)

    write_sheet("Transactions_Clean", transactions_clean)
    write_sheet("Customers_Clean", customers_clean)
    write_sheet("Marketing_Clean", marketing_clean)
    write_sheet("Inventory_Clean", inventory_clean)
    write_sheet("Analysis_Join", analysis_rows)

    dict_ws = wb.create_sheet("Data_Dictionary")
    dict_ws.append(["Table", "Field", "Type", "Classification", "Description"])
    for row in dictionary_rows:
        dict_ws.append(list(row))
    for cell in dict_ws[1]:
        cell.font = Font(bold=True)

    for ws in wb.worksheets:
        for column_cells in ws.columns:
            values = [cell.value for cell in column_cells if cell.value is not None]
            if not values:
                continue
            max_length = min(max(len(str(value)) for value in values) + 2, 40)
            ws.column_dimensions[column_cells[0].column_letter].width = max_length
        ws.freeze_panes = "A2"

    wb.save(OUTPUT_XLSX)

    with OUTPUT_CSV.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(analysis_rows[0].keys()))
        writer.writeheader()
        writer.writerows(analysis_rows)

    report_lines = [
        "# Sprint 1 Assignment Notes",
        "",
        "## Part 1: Data Preparation",
        f"- Raw workbook sheets: Transactions_Raw, Customers_Raw, Marketing_Raw, Inventory_Raw.",
        f"- Cleaned workbook: {OUTPUT_XLSX.name}.",
        f"- Main CSV deliverable: {OUTPUT_CSV.name}.",
        f"- Customer IDs were masked and emails were replaced with redacted placeholders.",
        f"- Dates were standardized to ISO format where possible.",
        f"- Nonpositive sales values were set to missing instead of being forced into a false positive value.",
        f"- Negative reach and stock values were corrected to positive values because those fields cannot be negative in a business context.",
        f"- Missing campaign IDs and SKUs were replaced with surrogate identifiers to preserve row integrity.",
        f"- Obvious label issues were standardized: state names, channel names, product typos, and price formats.",
        "",
        "### Part 1 summary",
        f"- Transactions with parseable dates: {parsed_transaction_dates} / {len(transactions_raw)}",
        f"- Customers after deduplication: {len(customers_clean)}",
        f"- Marketing rows repaired for missing campaign IDs: {missing_campaign_ids}",
        f"- Inventory rows repaired for missing SKUs: {missing_sku_ids}",
        "",
        "## Part 2: EDA and Business Framing",
        "**Problem statement**: How can BlueCart identify the customer, regional, and marketing drivers that most influence sales while keeping the data privacy-compliant and analysis-ready?",
        "",
        "**Preliminary KPIs**:",
        "- Total sales",
        "- Average order value",
        "- Orders by state",
        "- Channel click-through rate",
        "- Inventory stock level",
        "",
        "**Guiding questions**:",
        "- Which states generate the highest sales and order volume?",
        "- Which marketing channels deliver the best engagement based on CTR?",
        "- Which products or stock levels need operational attention because of inventory risk?",
        "",
        "## Key metrics from the cleaned join",
        f"- Joined transaction/customer rows: {joined_rows}",
        f"- Valid sales rows: {len(valid_sales)}",
        f"- Total valid sales: {round(total_sales, 2)}",
        f"- Average valid sales: {round(avg_sales, 2)}",
        "",
        "## Notes for the slides",
        "- Part 1 should present the cleaning and documentation workflow.",
        "- Part 2 should present the privacy masking, EDA visuals, problem statement, KPIs, and guiding questions.",
    ]
    OUTPUT_REPORT.write_text("\n".join(report_lines), encoding="utf-8")

    print(f"Wrote {OUTPUT_XLSX}")
    print(f"Wrote {OUTPUT_CSV}")
    print(f"Wrote {OUTPUT_REPORT}")


if __name__ == "__main__":
    main()