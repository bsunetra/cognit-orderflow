"""Excel exporter for Cognit OrderFlow (by Cognit AI)."""
import io
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from db import format_date_dmy


def build_orders_workbook(rows: list[dict], business_name: str, include_pick_list: bool = True) -> io.BytesIO:
    """Build an .xlsx file with exact columns: Date, Client Name, Product Name, Quantity.
    Optionally adds a second 'Pick List' sheet summing numeric quantities per product.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Orders"

    header_fill = PatternFill("solid", fgColor="0F172A")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    review_fill = PatternFill("solid", fgColor="FEF3C7")
    cancelled_font = Font(name="Arial", size=10, color="94A3B8", strike=True)
    body_font = Font(name="Arial", size=10)

    ws.append(["Date", "Client Name", "Product Name", "Quantity"])
    for c in ws[1]:
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(vertical="center")

    totals = defaultdict(float)

    for r in rows:
        date_str = format_date_dmy(r["order_date"])
        client = r["client_name"]
        product = r["product_name"]
        qty_text = str(r["quantity_text"])
        note = r.get("review_note") or ""
        status = r.get("status") or "Pending"

        ws.append([date_str, client, product, qty_text])
        row_idx = ws.max_row
        for c in ws[row_idx]:
            c.data_type = "s"  # formula-injection safe
            c.font = cancelled_font if status == "Cancelled" else body_font
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if note:
                c.fill = review_fill

        if note:
            ws.cell(row_idx, 3).comment = Comment(note, f"{business_name} / Cognit AI")

        if status != "Cancelled" and r.get("quantity_num") is not None:
            parts = qty_text.split(" ", 1)
            unit_label = parts[1].strip() if len(parts) > 1 else "units"
            totals[(product, unit_label)] += float(r["quantity_num"])

    for col, width in zip("ABCD", (14, 30, 38, 16)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    if include_pick_list:
        pl = wb.create_sheet(title="Pick List")
        pl.append(["Product Name", "Unit", "Total Quantity (Active Orders)"])
        for c in pl[1]:
            c.fill = header_fill
            c.font = header_font
        for (product, unit_label), total in sorted(totals.items()):
            display_total = int(total) if total.is_integer() else round(total, 2)
            pl.append([product, unit_label, display_total])
            for c in pl[pl.max_row]:
                c.font = body_font
        pl.column_dimensions["A"].width = 40
        pl.column_dimensions["B"].width = 16
        pl.column_dimensions["C"].width = 28
        pl.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
