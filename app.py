import base64
import hashlib
import html
import json
import math
import numbers
import os
import re
import zipfile
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from io import BytesIO

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from reportlab.lib import colors
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle


# ---------------------------------------------------------------------
# Payslip template settings
# The custom page proportions are close to the supplied sample image.
# ---------------------------------------------------------------------

PAGE_W = 842
PAGE_H = 722
LEFT_X = 17
TABLE_W = 808

META_WIDTHS = [132, 198, 110, 178, 96, 94]
PAY_WIDTHS = [294, 76, 69, 100, 197, 72]

NOT_MAPPED = "— Not mapped —"

ADDRESS = (
    "4th Floor, Rider House, Plot No.136-P, Sector 44, Gurgaon - 122003"
)

MONTH_ABBR = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"
]


# ---------------------------------------------------------------------
# Excel fields and template line items
# ---------------------------------------------------------------------

INFO_FIELDS = [
    ("employee_code", "Employee Code",
     ["Employee Code", "Emp Code", "Employee ID", "Emp ID", "Staff Code"]),
    ("employee_name", "Employee Name",
     ["Employee Name", "Emp Name", "Employee Full Name", "Staff Name", "Name"]),
    ("designation", "Designation",
     ["Designation", "Job Title", "Position"]),
    ("department", "Department",
     ["Department", "Dept"]),
    ("location", "Location",
     ["Location", "Work Location", "Branch"]),
    ("date_of_joining", "Date of Joining",
     ["Date of Joining", "Joining Date", "DOJ"]),
    ("date_of_leaving", "Date of Leaving",
     ["Date of Leaving", "Leaving Date", "Date of Exit", "Exit Date", "LWD"]),
    ("bank_name", "Bank Name",
     ["Bank Name", "Bank"]),
    ("bank_account", "Bank A/c No.",
     ["Bank A/c No.", "Bank Account No.", "Bank Account Number",
      "Account No", "Account Number", "Bank A/C"]),
    ("ifsc", "IFSC Code",
     ["IFSC Code", "IFSC"]),
    ("pan", "PAN",
     ["PAN", "PAN No", "PAN Number"]),
    ("payable_days", "Payable Days",
     ["Payable Days", "Paid Days"]),
    ("arrear_days", "Arrear Days",
     ["Arrear Days", "Arrear Day"]),
    ("lwop", "LWOP",
     ["LWOP", "LOP", "Leave Without Pay"]),
    ("arrear_lwop", "Arrear LWOP",
     ["Arrear LWOP", "Arrear LOP"]),
]

EARNING_ITEMS = [
    ("basic", "Basic", ["Basic", "Basic Salary"]),
    ("hra", "HRA", ["HRA", "House Rent Allowance"]),
    ("special_allowance", "Special Allowance",
     ["Special Allowance"]),
    ("incentive", "Incentive", ["Incentive"]),
    ("stipend", "Stipend", ["Stipend"]),
    ("telephone_data", "Telephone & Data Card Reimbursement",
     ["Telephone & Data Card Reimbursement",
      "Telephone and Data Card Reimbursement",
      "Telephone Reimbursement", "Data Card Reimbursement"]),
    ("gift_vouchers", "Gift Vouchers",
     ["Gift Vouchers", "Gift Voucher"]),
    ("hold_salary", "Hold Salary",
     ["Hold Salary", "Salary Hold"]),
    ("ltc", "Leave Travel Concession",
     ["Leave Travel Concession", "LTC"]),
    ("food_coupon", "Food Coupon",
     ["Food Coupon", "Food Coupons"]),
    ("fuel_vehicle", "Fuel & Vehicle Reimbursement",
     ["Fuel & Vehicle Reimbursement",
      "Fuel and Vehicle Reimbursement",
      "Fuel Reimbursement", "Vehicle Reimbursement"]),
    ("driver", "Driver Reimbursement",
     ["Driver Reimbursement"]),
    ("books", "Books & Periodicals Reimbursement",
     ["Books & Periodicals Reimbursement",
      "Books and Periodicals Reimbursement"]),
    ("training", "Training/Seminar Reimbursement",
     ["Training/Seminar Reimbursement",
      "Training and Seminar Reimbursement",
      "Training Reimbursement", "Seminar Reimbursement"]),
]

DEDUCTION_ITEMS = [
    ("employee_pf", "Employee PF",
     ["Employee PF", "PF", "Provident Fund Employee"]),
    ("esi_employee", "ESI Employee",
     ["ESI Employee", "Employee ESI", "ESI"]),
    ("lwf", "LWF", ["LWF", "Labour Welfare Fund"]),
    ("professional_tax", "Professional Tax",
     ["Professional Tax", "PT"]),
    ("income_tax", "Income Tax",
     ["Income Tax", "TDS", "Tax Deducted at Source"]),
    ("other_deduction", "Other Deduction",
     ["Other Deduction", "Other Deductions"]),
    ("car_hire", "Car Hire Deduction",
     ["Car Hire Deduction"]),
    ("notice_recovery", "Notice Period Recovery",
     ["Notice Period Recovery"]),
    ("nps_recovery", "NPS Recovery",
     ["NPS Recovery", "NPS"]),
]

OPTIONAL_TOTAL_FIELDS = [
    ("gross_pay", "Gross Pay",
     ["Gross Pay", "Gross Earnings", "Gross Salary", "Total Gross"]),
    ("gross_deduction", "Gross Deduction",
     ["Gross Deduction", "Total Deduction", "Total Deductions"]),
    ("net_pay", "Net Pay",
     ["Net Pay", "Net Salary", "Take Home Pay", "Take Home"]),
]

DATE_FIELDS = {"date_of_joining", "date_of_leaving"}


# ---------------------------------------------------------------------
# Font setup
# ---------------------------------------------------------------------

def register_pdf_fonts():
    candidates = [
        (
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        ),
        (
            "/Library/Fonts/Arial.ttf",
            "/Library/Fonts/Arial Bold.ttf",
        ),
        (
            r"C:\Windows\Fonts\arial.ttf",
            r"C:\Windows\Fonts\arialbd.ttf",
        ),
    ]

    for regular_path, bold_path in candidates:
        if os.path.exists(regular_path) and os.path.exists(bold_path):
            try:
                pdfmetrics.registerFont(TTFont("PayslipSans", regular_path))
                pdfmetrics.registerFont(TTFont("PayslipSans-Bold", bold_path))
                return "PayslipSans", "PayslipSans-Bold"
            except Exception:
                pass

    return "Helvetica", "Helvetica-Bold"


PDF_FONT, PDF_BOLD = register_pdf_fonts()


# ---------------------------------------------------------------------
# General helpers
# ---------------------------------------------------------------------

def normalize_header(value):
    return re.sub(r"[^a-z0-9]+", "", str(value).lower())


def is_missing(value):
    if value is None:
        return True
    try:
        result = pd.isna(value)
        if result:
            return True
    except (TypeError, ValueError):
        pass
    return False


def is_blank(value):
    return is_missing(value) or (
        isinstance(value, str) and value.strip() == ""
    )


def clean_cell(value):
    """Convert Excel cell values to readable text without adding commas."""
    if is_missing(value):
        return ""

    if isinstance(value, (datetime, date, pd.Timestamp)):
        dt = pd.Timestamp(value)
        return f"{dt.day:02d}-{MONTH_ABBR[dt.month - 1]}-{dt.year % 100:02d}"

    if isinstance(value, Decimal):
        if value == value.to_integral_value():
            return str(int(value))
        return format(value, "f")

    if isinstance(value, numbers.Number) and not isinstance(value, bool):
        try:
            number = float(value)
            if math.isfinite(number) and number.is_integer():
                return str(int(number))
        except (TypeError, ValueError, OverflowError):
            pass

    return str(value).strip()


def format_date(value):
    if is_missing(value):
        return ""

    if isinstance(value, (datetime, date, pd.Timestamp)):
        dt = pd.Timestamp(value)
        return f"{dt.day:02d}-{MONTH_ABBR[dt.month - 1]}-{dt.year % 100:02d}"

    # Handle Excel serial dates if a date column was stored as a number.
    if isinstance(value, numbers.Number) and not isinstance(value, bool):
        try:
            serial = float(value)
            if 20000 <= serial <= 80000:
                dt = pd.to_datetime(
                    serial, unit="D", origin="1899-12-30", errors="coerce"
                )
                if not pd.isna(dt):
                    return f"{dt.day:02d}-{MONTH_ABBR[dt.month - 1]}-{dt.year % 100:02d}"
        except Exception:
            pass

    text = str(value).strip()
    try:
        dt = pd.to_datetime(text, errors="coerce", dayfirst=True)
        if not pd.isna(dt):
            return f"{dt.day:02d}-{MONTH_ABBR[dt.month - 1]}-{dt.year % 100:02d}"
    except Exception:
        pass

    return text


def to_decimal(value):
    if is_missing(value):
        return Decimal("0")

    if isinstance(value, Decimal):
        return value

    if isinstance(value, numbers.Number) and not isinstance(value, bool):
        try:
            return Decimal(str(value))
        except InvalidOperation:
            return Decimal("0")

    text = str(value).strip()
    if not text or text in {"-", "—", "–", "NA", "N/A", "na", "n/a"}:
        return Decimal("0")

    is_parentheses_negative = text.startswith("(") and text.endswith(")")
    text = text.strip("() ")
    text = re.sub(r"(?i)\bINR\b|₹|Rs\.?", "", text)
    text = text.replace(",", "").replace(" ", "")

    try:
        result = Decimal(text)
        return -result if is_parentheses_negative else result
    except InvalidOperation:
        return Decimal("0")


def format_money(value):
    value = to_decimal(value)

    if value == value.to_integral_value():
        return f"{int(value):,}"

    return f"{value:,.2f}".rstrip("0").rstrip(".")


def under_100(number):
    ones = [
        "Zero", "One", "Two", "Three", "Four", "Five", "Six", "Seven",
        "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen",
        "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen",
    ]
    tens = [
        "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty",
        "Seventy", "Eighty", "Ninety",
    ]

    if number < 20:
        return ones[number]

    ten_part, one_part = divmod(number, 10)
    return tens[ten_part] + (f" {ones[one_part]}" if one_part else "")


def under_1000(number):
    if number < 100:
        return under_100(number)

    hundreds, remainder = divmod(number, 100)
    result = f"{under_100(hundreds)} Hundred"

    if remainder:
        result += f" and {under_100(remainder)}"

    return result


def number_to_words_indian(number):
    """Convert an integer to words using Crore/Lakh/Thousand grouping."""
    if number == 0:
        return "Zero"

    if number < 0:
        return number_to_words_indian(abs(number))

    if number < 1000:
        return under_1000(number)

    if number < 100000:
        unit, label = 1000, "Thousand"
    elif number < 10000000:
        unit, label = 100000, "Lakh"
    else:
        unit, label = 10000000, "Crore"

    whole, remainder = divmod(number, unit)
    result = f"{number_to_words_indian(whole)} {label}"

    if remainder:
        result += f" {number_to_words_indian(remainder)}"

    return result


def amount_in_words(value):
    amount = abs(to_decimal(value)).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP
    )
    whole = int(amount)
    paise = int((amount - Decimal(whole)) * 100)

    words = number_to_words_indian(whole)
    if paise:
        words += f" and {number_to_words_indian(paise)} Paise"

    if to_decimal(value) < 0:
        words = words

    return words + " Only"


def infer_month_from_filename(filename):
    name = os.path.splitext(os.path.basename(filename))[0].upper()
    pattern = (
        r"(JANUARY|JAN|FEBRUARY|FEB|MARCH|MAR|APRIL|APR|MAY|"
        r"JUNE|JUN|JULY|JUL|AUGUST|AUG|SEPTEMBER|SEPT|SEP|"
        r"OCTOBER|OCT|NOVEMBER|NOV|DECEMBER|DEC)"
        r"[\s._-]*((?:19|20)\d{2})"
    )
    match = re.search(pattern, name)

    if match:
        month_names = {
            "JAN": "JANUARY", "JANUARY": "JANUARY",
            "FEB": "FEBRUARY", "FEBRUARY": "FEBRUARY",
            "MAR": "MARCH", "MARCH": "MARCH",
            "APR": "APRIL", "APRIL": "APRIL",
            "MAY": "MAY",
            "JUN": "JUNE", "JUNE": "JUNE",
            "JUL": "JULY", "JULY": "JULY",
            "AUG": "AUGUST", "AUGUST": "AUGUST",
            "SEP": "SEPTEMBER", "SEPT": "SEPTEMBER",
            "SEPTEMBER": "SEPTEMBER",
            "OCT": "OCTOBER", "OCTOBER": "OCTOBER",
            "NOV": "NOVEMBER", "NOVEMBER": "NOVEMBER",
            "DEC": "DECEMBER", "DECEMBER": "DECEMBER",
        }
        return f"{month_names[match.group(1)]}-{match.group(2)}"

    return datetime.now().strftime("%B-%Y").upper()


def auto_detect_column(columns, aliases):
    wanted = {normalize_header(alias) for alias in aliases}

    for column in columns:
        if normalize_header(column) in wanted:
            return column

    return None


def amount_aliases(aliases):
    result = list(aliases)
    for alias in aliases:
        result.extend([
            f"{alias} amount",
            f"{alias} current amount",
        ])
    return result


def arrear_aliases(aliases):
    result = []
    for alias in aliases:
        result.extend([
            f"{alias} arrear",
            f"arrear {alias}",
            f"{alias} arrears",
            f"arrears {alias}",
            f"{alias} arrear amount",
            f"arrear amount {alias}",
        ])
    return result


def get_value(row, mapping, field_key):
    column = mapping.get(field_key)
    if not column:
        return None

    try:
        return row[column]
    except (KeyError, IndexError, TypeError):
        return None


def build_mapping_control(label, key, aliases, columns, scope):
    detected = auto_detect_column(columns, aliases)
    options = [NOT_MAPPED] + list(columns)
    selected_index = options.index(detected) if detected in options else 0

    selected = st.selectbox(
        label,
        options,
        index=selected_index,
        key=f"map_{scope}_{key}",
    )

    return None if selected == NOT_MAPPED else selected


# ---------------------------------------------------------------------
# Create a normalized payslip record from one Excel row
# ---------------------------------------------------------------------

def build_slip(row, mapping, month):
    info = {}

    for key, _label, _aliases in INFO_FIELDS:
        raw = get_value(row, mapping, key)
        info[key] = format_date(raw) if key in DATE_FIELDS else clean_cell(raw)

    earnings = []
    for item_id, label, _aliases in EARNING_ITEMS:
        amount = to_decimal(get_value(row, mapping, f"earn_{item_id}_amount"))
        arrear = to_decimal(get_value(row, mapping, f"earn_{item_id}_arrear"))
        earnings.append({
            "label": label,
            "amount": amount,
            "arrear": arrear,
            "total": amount + arrear,
        })

    deductions = []
    for item_id, label, _aliases in DEDUCTION_ITEMS:
        amount = to_decimal(get_value(row, mapping, f"ded_{item_id}"))
        deductions.append({"label": label, "amount": amount})

    calculated_gross = sum(
        (item["total"] for item in earnings), Decimal("0")
    )
    calculated_deduction = sum(
        (item["amount"] for item in deductions), Decimal("0")
    )

    def mapped_total_or_calculation(field_key, calculation):
        raw = get_value(row, mapping, field_key)
        if is_blank(raw):
            return calculation
        return to_decimal(raw)

    gross = mapped_total_or_calculation("gross_pay", calculated_gross)
    gross_deduction = mapped_total_or_calculation(
        "gross_deduction", calculated_deduction
    )
    net = mapped_total_or_calculation("net_pay", gross - gross_deduction)

    return {
        "month": month.strip().upper(),
        "info": info,
        "earnings": earnings,
        "deductions": deductions,
        "gross": gross,
        "gross_deduction": gross_deduction,
        "net": net,
        "net_words": amount_in_words(net),
    }


# ---------------------------------------------------------------------
# PDF drawing
# ---------------------------------------------------------------------

def draw_centered_fit(pdf, text, font, size, x, y, max_width, min_size=9):
    current_size = size
    while (
        current_size > min_size
        and pdfmetrics.stringWidth(text, font, current_size) > max_width
    ):
        current_size -= 0.5

    pdf.setFont(font, current_size)
    pdf.drawCentredString(x, y, text)


def draw_default_logo(pdf):
    logo_y = PAGE_H - 72
    purple = colors.HexColor("#49328F")

    # Simple vector approximation of the AMBAK mark.
    pdf.saveState()
    pdf.setFillColor(purple)

    path = pdf.beginPath()
    path.moveTo(17, logo_y + 1)
    path.lineTo(37, logo_y + 57)
    path.lineTo(57, logo_y + 1)
    path.lineTo(46, logo_y + 1)
    path.lineTo(37, logo_y + 25)
    path.lineTo(28, logo_y + 1)
    path.close()
    pdf.drawPath(path, fill=1, stroke=0)
    pdf.circle(37, logo_y - 2, 3.2, fill=1, stroke=0)

    pdf.setFillColor(colors.black)
    pdf.setFont(PDF_BOLD, 25)
    word = "AMBAK"
    word_x = 66
    pdf.drawString(word_x, logo_y + 17, word)

    registered_x = word_x + pdfmetrics.stringWidth(word, PDF_BOLD, 25) + 2
    pdf.setFont(PDF_BOLD, 8)
    pdf.drawString(registered_x, logo_y + 34, "®")
    pdf.restoreState()


def draw_uploaded_logo(pdf, logo_bytes):
    if not logo_bytes:
        draw_default_logo(pdf)
        return

    try:
        image = ImageReader(BytesIO(logo_bytes))
        image_w, image_h = image.getSize()

        max_w, max_h = 190, 57
        scale = min(max_w / image_w, max_h / image_h)
        draw_w, draw_h = image_w * scale, image_h * scale
        x = LEFT_X
        y = PAGE_H - 72 + (max_h - draw_h) / 2

        pdf.drawImage(
            image, x, y,
            width=draw_w, height=draw_h,
            preserveAspectRatio=True,
            mask="auto",
        )
    except Exception:
        draw_default_logo(pdf)


def create_pdf(slip, logo_bytes=None):
    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=(PAGE_W, PAGE_H), pageCompression=1)
    pdf.setTitle(
        f"Full and Final Slip - {slip['info'].get('employee_name', '')}"
    )
    pdf.setAuthor("TENB FINTECH PRIVATE LIMITED")

    draw_uploaded_logo(pdf, logo_bytes)

    center_x = PAGE_W / 2

    word = "AMBAK"
    word_size = 22
    word_width = pdfmetrics.stringWidth(word, PDF_BOLD, word_size)
    word_x = center_x - word_width / 2
    pdf.setFont(PDF_BOLD, word_size)
    pdf.drawString(word_x, PAGE_H - 39, word)

    reg_size = 9
    reg_x = word_x + word_width + 2
    pdf.setFont(PDF_BOLD, reg_size)
    pdf.drawString(reg_x, PAGE_H - 39 + 3, "®")
    draw_centered_fit(
        pdf, "TENB FINTECH PRIVATE LIMITED",
        PDF_BOLD, 16, center_x, PAGE_H - 68, 560
    )
    draw_centered_fit(
        pdf, ADDRESS, PDF_FONT, 12, center_x, PAGE_H - 90, 760
    )

    title = (
        "FULL AND FINAL SLIP FOR THE MONTH OF "
        + slip["month"].upper()
    )
    draw_centered_fit(
        pdf, title, PDF_BOLD, 15, center_x, PAGE_H - 115, 790
    )

    info = slip["info"]

    metadata_rows = [
        [
            "Employee Code", info.get("employee_code", ""),
            "Bank Name", info.get("bank_name", ""),
            "Payable Days", info.get("payable_days", ""),
        ],
        [
            "Employee Name", info.get("employee_name", ""),
            "Bank A/c No.", info.get("bank_account", ""),
            "Arrear Days", info.get("arrear_days", ""),
        ],
        [
            "Designation", info.get("designation", ""),
            "IFSC Code", info.get("ifsc", ""),
            "LWOP", info.get("lwop", ""),
        ],
        [
            "Department", info.get("department", ""),
            "PAN", info.get("pan", ""),
            "Arrear LWOP", info.get("arrear_lwop", ""),
        ],
        ["Location", info.get("location", ""), "", "", "", ""],
        ["Date of Joining", info.get("date_of_joining", ""), "", "", "", ""],
        ["Date of Leaving", info.get("date_of_leaving", ""), "", "", "", ""],
    ]

    meta_row_height = 23.7
    meta_heights = [meta_row_height] * 7
    meta_height = sum(meta_heights)
    meta_top = PAGE_H - 134
    meta_bottom = meta_top - meta_height

    metadata_table = Table(
        metadata_rows,
        colWidths=META_WIDTHS,
        rowHeights=meta_heights,
        hAlign="LEFT",
    )

    metadata_table.setStyle(TableStyle([
        ("SPAN", (2, 4), (5, 4)),
        ("SPAN", (2, 5), (5, 5)),
        ("SPAN", (2, 6), (5, 6)),
        ("GRID", (0, 0), (-1, -1), 0.65, colors.black),
        ("FONTNAME", (0, 0), (-1, -1), PDF_FONT),
        ("FONTSIZE", (0, 0), (-1, -1), 11.5),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ("ALIGN", (1, 0), (1, 6), "RIGHT"),
        ("ALIGN", (3, 0), (3, 3), "RIGHT"),
        ("ALIGN", (5, 0), (5, 3), "RIGHT"),
    ]))

    metadata_table.wrapOn(pdf, PAGE_W, PAGE_H)
    metadata_table.drawOn(pdf, LEFT_X, meta_bottom)

    pay_rows = [[
        "Earnings", "Amount", "Arrear", "Total Amount",
        "Deductions", "Amount",
    ]]

    row_count = max(len(slip["earnings"]), len(slip["deductions"]))

    for i in range(row_count):
        if i < len(slip["earnings"]):
            earning = slip["earnings"][i]
            earning_cells = [
                earning["label"],
                format_money(earning["amount"]),
                format_money(earning["arrear"]),
                format_money(earning["total"]),
            ]
        else:
            earning_cells = ["", "", "", ""]

        if i < len(slip["deductions"]):
            deduction = slip["deductions"][i]
            deduction_cells = [
                deduction["label"],
                format_money(deduction["amount"]),
            ]
        else:
            deduction_cells = ["", ""]

        pay_rows.append(earning_cells + deduction_cells)

    total_row_index = len(pay_rows)
    pay_rows.append([
        "Gross Pay", "", "",
        format_money(slip["gross"]),
        "Gross Deduction",
        format_money(slip["gross_deduction"]),
    ])

    pay_row_height = 21.3
    pay_heights = [pay_row_height] * len(pay_rows)
    pay_height = sum(pay_heights)
    pay_bottom = meta_bottom - pay_height

    pay_table = Table(
        pay_rows,
        colWidths=PAY_WIDTHS,
        rowHeights=pay_heights,
        hAlign="LEFT",
    )

    pay_table.setStyle(TableStyle([
        ("SPAN", (0, total_row_index), (2, total_row_index)),
        ("GRID", (0, 0), (-1, -1), 0.65, colors.black),
        ("FONTNAME", (0, 0), (-1, -1), PDF_FONT),
        ("FONTSIZE", (0, 0), (-1, -1), 11.8),
        ("FONTNAME", (0, 0), (-1, 0), PDF_BOLD),
        ("FONTNAME", (0, total_row_index), (-1, total_row_index), PDF_BOLD),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("ALIGN", (4, 0), (4, -1), "LEFT"),
        ("ALIGN", (1, 1), (3, -1), "RIGHT"),
        ("ALIGN", (5, 1), (5, -1), "RIGHT"),
        ("ALIGN", (1, 0), (3, 0), "CENTER"),
        ("ALIGN", (5, 0), (5, 0), "CENTER"),
        ("ALIGN", (0, total_row_index), (2, total_row_index), "CENTER"),
    ]))

    pay_table.wrapOn(pdf, PAGE_W, PAGE_H)
    pay_table.drawOn(pdf, LEFT_X, pay_bottom)

    net_line = (
        f"Net Pay: {format_money(slip['net'])} "
        f"({slip['net_words']})"
    )
    font_size = 14
    max_text_width = TABLE_W - 16

    while (
        font_size > 9
        and pdfmetrics.stringWidth(net_line, PDF_BOLD, font_size)
        > max_text_width
    ):
        font_size -= 0.5

    net_box_y = 43
    net_box_h = 27
    net_text_w = pdfmetrics.stringWidth(net_line, PDF_BOLD, font_size)
    net_box_w = min(TABLE_W, net_text_w + 16)

    pdf.setStrokeColor(colors.black)
    pdf.setLineWidth(1.1)
    pdf.rect(LEFT_X, net_box_y, net_box_w, net_box_h, stroke=1, fill=0)
    pdf.setFillColor(colors.black)
    pdf.setFont(PDF_BOLD, font_size)
    pdf.drawString(LEFT_X + 8, net_box_y + 7.5, net_line)

    pdf.setFont(PDF_FONT, 12)
    pdf.drawCentredString(
        center_x,
        18,
        "This is a system-generated payslip and does not require a signature.",
    )

    pdf.showPage()
    pdf.save()
    return buffer.getvalue()


# ---------------------------------------------------------------------
# HTML preview shown in the app
# ---------------------------------------------------------------------

def build_preview_html(slip, logo_bytes=None, logo_mime="image/png"):
    info = slip["info"]

    def esc(value):
        return html.escape(str(value or ""))

    if logo_bytes:
        encoded_logo = base64.b64encode(logo_bytes).decode("ascii")
        logo_html = (
            f'<img class="uploaded-logo" '
            f'src="data:{esc(logo_mime)};base64,{encoded_logo}">'
        )
    else:
        logo_html = """
        <div class="default-brand">
          <svg viewBox="0 0 50 65" aria-hidden="true">
            <path d="M3 59 L25 3 L47 59 L34 59 L25 34 L16 59 Z"
                  fill="#49328f"></path>
            <circle cx="25" cy="63" r="3" fill="#49328f"></circle>
          </svg>
          <b>AMBAK<sup>®</sup></b>
        </div>
        """

    top_rows = [
        ("Employee Code", "employee_code", "Bank Name", "bank_name",
         "Payable Days", "payable_days"),
        ("Employee Name", "employee_name", "Bank A/c No.", "bank_account",
         "Arrear Days", "arrear_days"),
        ("Designation", "designation", "IFSC Code", "ifsc",
         "LWOP", "lwop"),
        ("Department", "department", "PAN", "pan",
         "Arrear LWOP", "arrear_lwop"),
    ]

    meta_html = []
    for label1, key1, label2, key2, label3, key3 in top_rows:
        meta_html.append(
            "<tr>"
            f"<td>{esc(label1)}</td><td class='right'>{esc(info.get(key1, ''))}</td>"
            f"<td>{esc(label2)}</td><td class='right'>{esc(info.get(key2, ''))}</td>"
            f"<td>{esc(label3)}</td><td class='right'>{esc(info.get(key3, ''))}</td>"
            "</tr>"
        )

    for label, key in [
        ("Location", "location"),
        ("Date of Joining", "date_of_joining"),
        ("Date of Leaving", "date_of_leaving"),
    ]:
        meta_html.append(
            "<tr>"
            f"<td>{esc(label)}</td>"
            f"<td class='right'>{esc(info.get(key, ''))}</td>"
            "<td colspan='4'></td>"
            "</tr>"
        )

    pay_html = [
        "<tr class='pay-header'>"
        "<th>Earnings</th><th>Amount</th><th>Arrear</th>"
        "<th>Total Amount</th><th>Deductions</th><th>Amount</th>"
        "</tr>"
    ]

    row_count = max(len(slip["earnings"]), len(slip["deductions"]))
    for i in range(row_count):
        if i < len(slip["earnings"]):
            earning = slip["earnings"][i]
            earning_cells = (
                f"<td>{esc(earning['label'])}</td>"
                f"<td class='right'>{format_money(earning['amount'])}</td>"
                f"<td class='right'>{format_money(earning['arrear'])}</td>"
                f"<td class='right'>{format_money(earning['total'])}</td>"
            )
        else:
            earning_cells = "<td></td><td></td><td></td><td></td>"

        if i < len(slip["deductions"]):
            deduction = slip["deductions"][i]
            deduction_cells = (
                f"<td>{esc(deduction['label'])}</td>"
                f"<td class='right'>{format_money(deduction['amount'])}</td>"
            )
        else:
            deduction_cells = "<td></td><td></td>"

        pay_html.append(f"<tr>{earning_cells}{deduction_cells}</tr>")

    pay_html.append(
        "<tr class='total-row'>"
        "<td colspan='3' class='center'>Gross Pay</td>"
        f"<td class='right'>{format_money(slip['gross'])}</td>"
        "<td>Gross Deduction</td>"
        f"<td class='right'>{format_money(slip['gross_deduction'])}</td>"
        "</tr>"
    )

    css = """
    <style>
      * { box-sizing: border-box; }
      body {
        margin: 0;
        background: #f0f0f0;
        color: #111;
        font-family: Arial, Helvetica, sans-serif;
      }
      .page {
        width: 100%;
        max-width: 842px;
        min-height: 722px;
        margin: 8px auto;
        padding: 14px 17px 10px;
        background: white;
        box-shadow: 0 2px 10px #bbb;
      }
      .header {
        height: 120px;
        position: relative;
        text-align: center;
      }
      .brand {
        position: absolute;
        left: 0;
        top: 0;
        width: 195px;
        height: 60px;
        text-align: left;
      }
      .uploaded-logo {
        width: 190px;
        height: 57px;
        object-fit: contain;
        object-position: left center;
      }
      .default-brand {
        display: flex;
        align-items: center;
        gap: 8px;
        height: 60px;
      }
      .default-brand svg { width: 42px; height: 57px; }
      .default-brand b { font-size: 25px; color: #111; }
      .default-brand sup { font-size: 9px; }
      .ambak sup { font-size: 10px; }
      .heading {
        position: absolute;
        inset: 0;
        text-align: center;
      }
      .ambak {
        font-size: 22px;
        line-height: 25px;
        font-weight: bold;
      }
      .company {
        margin-top: 4px;
        font-size: 16px;
        line-height: 20px;
        font-weight: bold;
      }
      .address {
        margin-top: 4px;
        font-size: 12px;
        line-height: 17px;
      }
      .title {
        margin-top: 5px;
        font-size: 15px;
        line-height: 19px;
        font-weight: bold;
      }
      table {
        width: 100%;
        border-collapse: collapse;
        table-layout: fixed;
      }
      .meta td, .pay th, .pay td {
        border: 1px solid #111;
        padding: 2px 6px;
        vertical-align: middle;
      }
      .meta td {
        height: 23px;
        font-size: 13px;
      }
      .right { text-align: right; }
      .center { text-align: center; }
      .pay th, .pay td {
        height: 21px;
        font-size: 12.5px;
      }
      .pay th { text-align: center; font-weight: bold; }
      .pay th:first-child, .pay th:nth-child(5) { text-align: left; }
      .total-row td { font-weight: bold; }
      .net {
        display: inline-block;
        margin-top: 11px;
        border: 2px solid #111;
        padding: 4px 8px;
        font-size: 14px;
        font-weight: bold;
      }
      .footer {
        margin-top: 14px;
        text-align: center;
        font-size: 12.5px;
      }
    </style>
    """

    page_html = (
        "<!doctype html><html><head><meta charset='utf-8'>"
        + css
        + "</head><body><div class='page'>"
        + "<div class='header'>"
        + f"<div class='brand'>{logo_html}</div>"
        + "<div class='heading'>"
        + "<div class='ambak'>AMBAK<sup>®</sup></div>"
        + "<div class='company'>TENB FINTECH PRIVATE LIMITED</div>"
        + f"<div class='address'>{esc(ADDRESS)}</div>"
        + "<div class='title'>FULL AND FINAL SLIP FOR THE MONTH OF "
        + esc(slip["month"])
        + "</div></div></div>"
        + "<table class='meta'>"
        + "<colgroup>"
        + "<col style='width:16.34%'><col style='width:24.50%'>"
        + "<col style='width:13.61%'><col style='width:22.03%'>"
        + "<col style='width:11.88%'><col style='width:11.64%'>"
        + "</colgroup><tbody>"
        + "".join(meta_html)
        + "</tbody></table>"
        + "<table class='pay'><colgroup>"
        + "<col style='width:36.39%'><col style='width:9.41%'>"
        + "<col style='width:8.54%'><col style='width:12.38%'>"
        + "<col style='width:24.38%'><col style='width:8.90%'>"
        + "</colgroup><tbody>"
        + "".join(pay_html)
        + "</tbody></table>"
        + "<div class='net'>Net Pay: "
        + esc(format_money(slip["net"]))
        + " ("
        + esc(slip["net_words"])
        + ")</div>"
        + "<div class='footer'>This is a system-generated payslip and does not require a signature.</div>"
        + "</div></body></html>"
    )

    return page_html


# ---------------------------------------------------------------------
# File naming
# ---------------------------------------------------------------------

def safe_filename_part(value):
    text = re.sub(r"[^A-Za-z0-9_-]+", "_", str(value or "").strip())
    text = text.strip("_")
    return (text[:60] if text else "Unknown")


def pdf_filename(slip, row_suffix=None):
    info = slip["info"]
    code = safe_filename_part(info.get("employee_code") or "NoCode")
    name = safe_filename_part(info.get("employee_name") or "Employee")

    filename = f"{code}_{name}_Full_and_Final"
    if row_suffix:
        filename += f"_{safe_filename_part(row_suffix)}"

    return filename + ".pdf"


# ---------------------------------------------------------------------
# Streamlit app
# ---------------------------------------------------------------------

st.set_page_config(
    page_title="AMBAK Full & Final Payslip Generator",
    layout="wide",
)

st.title("AMBAK — Full & Final Payslip Generator")
st.write(
    "Upload an employee-wise Excel workbook, check the column mapping, "
    "preview an employee's payslip, and download individual PDFs."
)
st.caption(
    "This app runs locally on your computer. Employee and bank information "
    "is processed in memory and is not sent to a hosted service."
)

uploaded = st.file_uploader(
    "Upload the Excel workbook",
    type=["xlsx", "xlsm", "xls"],
)

if uploaded is None:
    st.info("Upload an Excel workbook to begin.")
    st.stop()

file_bytes = uploaded.getvalue()

try:
    excel_file = pd.ExcelFile(BytesIO(file_bytes))
except Exception as exc:
    st.error(f"Could not read this Excel file: {exc}")
    st.stop()

if not excel_file.sheet_names:
    st.error("No worksheets were found in this workbook.")
    st.stop()

left_col, right_col = st.columns(2)

with left_col:
    sheet_name = st.selectbox("Worksheet", excel_file.sheet_names)

with right_col:
    header_row = int(st.number_input(
        "Header row in Excel (1 = first row)",
        min_value=1,
        max_value=100,
        value=1,
        step=1,
    ))

try:
    dataframe = pd.read_excel(
        BytesIO(file_bytes),
        sheet_name=sheet_name,
        header=header_row - 1,
        dtype=object,
    )
except Exception as exc:
    st.error(
        f"Could not read worksheet '{sheet_name}' with header row "
        f"{header_row}: {exc}"
    )
    st.stop()

dataframe.columns = [str(column).strip() for column in dataframe.columns]

if dataframe.empty or len(dataframe.columns) == 0:
    st.error("The selected worksheet appears to be empty.")
    st.stop()

month_default = infer_month_from_filename(uploaded.name)
month = st.text_input(
    "Payslip month shown in the title (for example, OCTOBER-2026)",
    value=month_default,
).strip()

logo_upload = st.file_uploader(
    "Optional: upload a cropped AMBAK logo image for a closer logo match",
    type=["png", "jpg", "jpeg"],
    key="ambak_logo",
)

logo_bytes = logo_upload.getvalue() if logo_upload else None
logo_mime = (
    logo_upload.type
    if logo_upload and logo_upload.type
    else "image/png"
)

with st.expander("Check the first rows of the worksheet"):
    try:
        raw_preview = pd.read_excel(
            BytesIO(file_bytes),
            sheet_name=sheet_name,
            header=None,
            nrows=8,
            dtype=object,
        )
        st.dataframe(raw_preview, use_container_width=True)
    except Exception as exc:
        st.warning(f"Could not show the raw worksheet preview: {exc}")

scope_hash = hashlib.sha256(
    file_bytes + f"{sheet_name}|{header_row}".encode("utf-8")
).hexdigest()[:10]
scope = re.sub(r"[^A-Za-z0-9_]+", "_", str(sheet_name))
scope = f"{scope_hash}_{scope}_{header_row}"

mapping = {}

with st.expander("Review or adjust Excel column mapping", expanded=True):
    st.caption(
        "The app auto-matches common column names. Check the selections. "
        "Leave a field unmapped if your workbook does not contain it. "
        "Unmapped earning or deduction amounts are treated as zero."
    )

    st.markdown("**Employee and payment details**")
    info_columns = st.columns(3)

    for i, (key, label, aliases) in enumerate(INFO_FIELDS):
        with info_columns[i % 3]:
            mapping[key] = build_mapping_control(
                label, key, aliases, dataframe.columns, scope
            )

    st.markdown("**Earnings: map the amount and arrear columns**")
    st.caption(
        "Total Amount on the PDF is calculated as Amount + Arrear."
    )

    for item_id, label, aliases in EARNING_ITEMS:
        amount_col, arrear_col = st.columns(2)

        with amount_col:
            mapping[f"earn_{item_id}_amount"] = build_mapping_control(
                f"{label} — Amount",
                f"earn_{item_id}_amount",
                amount_aliases(aliases),
                dataframe.columns,
                scope,
            )

        with arrear_col:
            mapping[f"earn_{item_id}_arrear"] = build_mapping_control(
                f"{label} — Arrear",
                f"earn_{item_id}_arrear",
                arrear_aliases(aliases),
                dataframe.columns,
                scope,
            )

    st.markdown("**Deductions**")
    deduction_columns = st.columns(2)

    for i, (item_id, label, aliases) in enumerate(DEDUCTION_ITEMS):
        with deduction_columns[i % 2]:
            mapping[f"ded_{item_id}"] = build_mapping_control(
                label,
                f"ded_{item_id}",
                aliases,
                dataframe.columns,
                scope,
            )

    st.markdown("**Optional totals**")
    st.caption(
        "If mapped, these totals are taken from Excel. Otherwise, the app "
        "calculates them from the displayed earning and deduction lines."
    )

    total_columns = st.columns(3)
    for i, (key, label, aliases) in enumerate(OPTIONAL_TOTAL_FIELDS):
        with total_columns[i]:
            mapping[key] = build_mapping_control(
                label, key, aliases, dataframe.columns, scope
            )

if not mapping.get("employee_name"):
    st.error(
        "Map the Employee Name field before generating payslips."
    )
    st.stop()

if not month:
    st.error("Enter the month to show in the payslip title.")
    st.stop()

if not mapping.get("employee_code"):
    st.warning(
        "Employee Code is not mapped. Payslips will still generate, "
        "but the Employee Code field will be blank."
    )

employee_records = []

for row_position in range(len(dataframe)):
    row = dataframe.iloc[row_position]
    employee_name = clean_cell(get_value(row, mapping, "employee_name"))
    employee_code = clean_cell(get_value(row, mapping, "employee_code"))

    if not employee_name:
        continue

    if employee_name.strip().lower() in {"total", "grand total", "subtotal"}:
        continue

    employee_records.append((row_position, row))

if not employee_records:
    st.error(
        "No employee rows were found. Check the selected worksheet, "
        "header row, and Employee Name mapping."
    )
    st.stop()

label_bases = []
for _position, row in employee_records:
    code = clean_cell(get_value(row, mapping, "employee_code"))
    name = clean_cell(get_value(row, mapping, "employee_name"))
    label_bases.append(f"{code} — {name}" if code else name)

label_counts = Counter(label_bases)
employee_labels = []

for base_label, (row_position, _row) in zip(label_bases, employee_records):
    if label_counts[base_label] > 1:
        excel_row_number = row_position + header_row + 1
        employee_labels.append(f"{base_label} (Excel row {excel_row_number})")
    else:
        employee_labels.append(base_label)

mapping_json = json.dumps(mapping, sort_keys=True, ensure_ascii=False)
fingerprint = hashlib.sha256(
    file_bytes
    + mapping_json.encode("utf-8")
    + month.encode("utf-8")
    + (logo_bytes or b"")
).hexdigest()

selected_index = st.selectbox(
    "Select an employee to preview and download",
    options=list(range(len(employee_records))),
    format_func=lambda index: employee_labels[index],
    key=f"employee_select_{fingerprint[:14]}",
)

selected_position, selected_row = employee_records[selected_index]
selected_slip = build_slip(selected_row, mapping, month)
selected_pdf = create_pdf(selected_slip, logo_bytes)

excel_row_number = selected_position + header_row + 1
selected_filename = pdf_filename(
    selected_slip, row_suffix=f"row_{excel_row_number}"
)

st.subheader("Payslip preview")

st.download_button(
    "Download this employee's PDF",
    data=selected_pdf,
    file_name=selected_filename,
    mime="application/pdf",
    key=f"download_selected_{fingerprint[:14]}",
)

components.html(
    build_preview_html(selected_slip, logo_bytes, logo_mime),
    height=850,
    scrolling=True,
)

st.divider()
st.subheader("Download separate PDFs for all employees")

st.write(
    f"This creates one individual PDF per employee and packages the PDFs "
    f"into a ZIP file. Employees found: **{len(employee_records)}**."
)

zip_state_key = f"all_pdfs_zip_{fingerprint}"
build_zip_button = st.button(
    "Create all employee PDFs",
    key=f"build_zip_{fingerprint[:14]}",
)

if build_zip_button:
    zip_buffer = BytesIO()
    progress = st.progress(0)

    with st.spinner("Creating individual employee PDFs..."):
        with zipfile.ZipFile(
            zip_buffer, "w", compression=zipfile.ZIP_DEFLATED
        ) as zip_file:
            total = len(employee_records)

            for index, (row_position, row) in enumerate(employee_records):
                slip = build_slip(row, mapping, month)
                pdf_bytes = create_pdf(slip, logo_bytes)

                excel_row_number = row_position + header_row + 1
                filename = pdf_filename(
                    slip, row_suffix=f"row_{excel_row_number}"
                )

                zip_file.writestr(filename, pdf_bytes)
                progress.progress((index + 1) / total)

    st.session_state[zip_state_key] = zip_buffer.getvalue()
    st.success("All individual PDFs are ready.")

if zip_state_key in st.session_state:
    month_slug = safe_filename_part(month.upper())

    st.download_button(
        f"Download {len(employee_records)} separate PDFs as a ZIP",
        data=st.session_state[zip_state_key],
        file_name=f"AMBAK_Full_and_Final_{month_slug}.zip",
        mime="application/zip",
        key=f"download_zip_{fingerprint[:14]}",
    )