from pathlib import Path
from decimal import Decimal, InvalidOperation
import re
import sys

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_INPUT = BASE_DIR / "examples" / "sample_invoices.xlsx"
DEFAULT_OUTPUT_DIR = BASE_DIR / "output"

REQUIRED_COLUMNS = [
    "invoice_number",
    "invoice_date",
    "due_date",
    "client_name",
    "client_email",
    "client_address",
    "item_description",
    "quantity",
    "unit_price",
    "tax_rate",
]


def clean_filename(value):
    text = str(value).strip()
    text = re.sub(r"[^\w\-]+", "_", text)
    return text.strip("_") or "invoice"


def money(value):
    try:
        return Decimal(str(value)).quantize(Decimal("0.01"))
    except (InvalidOperation, TypeError):
        raise ValueError(f"Invalid money value: {value}")


def read_invoice_data(input_path):
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    try:
        data = pd.read_excel(input_path, engine="openpyxl")
    except Exception as exc:
        raise ValueError(f"Could not read Excel file. Please check the file format. Details: {exc}")

    if data.empty:
        raise ValueError("The Excel file is empty. Please add at least one invoice row.")

    missing_columns = [col for col in REQUIRED_COLUMNS if col not in data.columns]
    if missing_columns:
        raise ValueError("Missing required columns: " + ", ".join(missing_columns))

    return data


def build_invoice_pdf(row, output_dir):
    invoice_number = str(row["invoice_number"]).strip()
    client_name = str(row["client_name"]).strip()
    output_file = output_dir / f"invoice_{clean_filename(invoice_number)}_{clean_filename(client_name)}.pdf"

    quantity = money(row["quantity"])
    unit_price = money(row["unit_price"])
    tax_rate = money(row["tax_rate"])
    subtotal = quantity * unit_price
    tax_amount = subtotal * tax_rate
    total = subtotal + tax_amount

    styles = getSampleStyleSheet()
    document = SimpleDocTemplate(
        str(output_file),
        pagesize=A4,
        rightMargin=50,
        leftMargin=50,
        topMargin=50,
        bottomMargin=50,
    )

    story = [
        Paragraph("INVOICE", styles["Title"]),
        Spacer(1, 0.25 * inch),
        Paragraph(f"<b>Invoice Number:</b> {invoice_number}", styles["Normal"]),
        Paragraph(f"<b>Invoice Date:</b> {row['invoice_date']}", styles["Normal"]),
        Paragraph(f"<b>Due Date:</b> {row['due_date']}", styles["Normal"]),
        Spacer(1, 0.25 * inch),
        Paragraph("<b>Bill To</b>", styles["Heading3"]),
        Paragraph(client_name, styles["Normal"]),
        Paragraph(str(row["client_email"]), styles["Normal"]),
        Paragraph(str(row["client_address"]), styles["Normal"]),
        Spacer(1, 0.35 * inch),
    ]

    item_table = Table(
        [
            ["Description", "Qty", "Unit Price", "Tax Rate", "Total"],
            [
                str(row["item_description"]),
                f"{quantity}",
                f"${unit_price}",
                f"{tax_rate * 100}%",
                f"${total.quantize(Decimal('0.01'))}",
            ],
        ],
        colWidths=[230, 55, 80, 75, 80],
    )
    item_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
                ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#F7F9FB")),
                ("PADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    story.append(item_table)
    story.append(Spacer(1, 0.35 * inch))

    totals_table = Table(
        [
            ["Subtotal", f"${subtotal.quantize(Decimal('0.01'))}"],
            ["Tax", f"${tax_amount.quantize(Decimal('0.01'))}"],
            ["Total", f"${total.quantize(Decimal('0.01'))}"],
        ],
        colWidths=[370, 150],
    )
    totals_table.setStyle(
        TableStyle(
            [
                ("ALIGN", (1, 0), (1, -1), "RIGHT"),
                ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#EAF2F8")),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.lightgrey),
                ("PADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    story.append(totals_table)
    story.append(Spacer(1, 0.4 * inch))
    story.append(Paragraph("Thank you for your business.", styles["Normal"]))

    document.build(story)
    return output_file


def generate_invoices(input_file=DEFAULT_INPUT, output_dir=DEFAULT_OUTPUT_DIR):
    output_dir.mkdir(parents=True, exist_ok=True)
    data = read_invoice_data(input_file)

    generated_files = []
    for index, row in data.iterrows():
        try:
            generated_files.append(build_invoice_pdf(row, output_dir))
        except Exception as exc:
            raise ValueError(f"Failed to generate invoice for row {index + 2}: {exc}")

    return generated_files


def main():
    input_file = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else DEFAULT_INPUT
    output_dir = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else DEFAULT_OUTPUT_DIR

    try:
        generated_files = generate_invoices(input_file, output_dir)
    except Exception as exc:
        print(f"Error: {exc}")
        sys.exit(1)

    print(f"Done. Generated {len(generated_files)} PDF invoice(s):")
    for file_path in generated_files:
        print(f"- {file_path}")


if __name__ == "__main__":
    main()
