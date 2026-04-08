#Invoice Generation Script

from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.pdfgen import canvas
from reportlab.lib.styles import getSampleStyleSheet
from datetime import date
import pandas as pd
import json
import os

#Setting the values:
INVOICE_DATE = str(date.today())
INVOICE_NUMBER = get_next_invoice_number()
INVOICE_DATA_FILE = "LoggedHours.xlsx"
    
PAGE_W, PAGE_H = letter
MARGIN_L = 0.65 * inch
MARGIN_R = PAGE_W - 0.65 * inch

DARK_HEADER = colors.HexColor("#3d3d3d")
LABEL_GRAY  = colors.HexColor("#888888")
LINE_GRAY   = colors.HexColor("#cccccc")
WHITE       = colors.white
BLACK       = colors.black

df = pd.read_excel(INVOICE_DATA_FILE)
COUNTER_FILE = "invoice_counter.json"
df = df[df['Student'] == df['Student']]
df = df[df['Paid'] == False]
df_dict = {name: group for name, group in df.groupby('Student')}

#Setting the values for the Student for the invoice:
def set_values(curr_df):
    of = curr_df['Student'].unique()[0].replace(" ", "") + "_Invoice" + INVOICE_NUMBER + ".pdf"
    bt = curr_df['Bill To'].unique()[0]
    return (of, bt)

#Generating the invoice Number: 
def get_next_invoice_number():
    if os.path.exists(COUNTER_FILE):
        with open(COUNTER_FILE, "r") as f:
            data = json.load(f)
        number = data["last_invoice"] + 1
    else:
        number = 1

    with open(COUNTER_FILE, "w") as f:
        json.dump({"last_invoice": number}, f)

    return f"{number:03d}"

#Helper methods to draw the invoice:
def draw_label(c, text, x, y, size=9, color=LABEL_GRAY, bold=False):
    c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    c.setFillColor(color)
    c.drawString(x, y, text)


def draw_value(c, text, x, y, size=9, color=BLACK, bold=False):
    c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    c.setFillColor(color)
    c.drawString(x, y, text)


def draw_right(c, text, x, y, size=9, color=BLACK, bold=False):
    c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    c.setFillColor(color)
    c.drawRightString(x, y, text)


def draw_multiline(c, text, x, y, line_h=14, size=9, color=BLACK):
    c.setFont("Helvetica", size)
    c.setFillColor(color)
    for line in text.strip().splitlines():
        c.drawString(x, y, line)
        y -= line_h
    return y


def money(value):
    return f"$ {value:,.2f}"

#Drawing out the invoice: 
def generate_invoice(curr_info):
    c = canvas.Canvas(curr_info.OUTPUT_FILE, pagesize=letter)
    y = PAGE_H  # top of page

    # ── TITLE ────────────────────────────────
    c.setFont("Helvetica", 24)
    c.setFillColor(BLACK)
    c.drawRightString(MARGIN_R, y - 0.65 * inch, "Private Tutoring Invoice")

    c.setFont("Helvetica", 12)
    c.setFillColor(LABEL_GRAY)
    c.drawRightString(MARGIN_R, y - 0.95 * inch, f"# {INVOICE_NUMBER}")

    # ── BILL TO / SHIP TO ────────────────────
    y_addr = y - 1.45 * inch

    draw_label(c, "Bill To:", MARGIN_L, y_addr, size=10, color=LABEL_GRAY, bold=True)
    draw_label(c, "Payable To:", PAGE_W / 2, y_addr, size=10, color=LABEL_GRAY, bold=True)
    draw_multiline(c, curr_info.BILL_TO, MARGIN_L, y_addr - 18, color=BLACK)
    draw_multiline(c, "Adideb Nag", PAGE_W / 2, y_addr - 18, color=BLACK)

    # ── META FIELDS ──────────────────────────
    y_meta = y_addr - 0.95 * inch
    meta_label_x = MARGIN_L
    meta_value_x = MARGIN_L + .75 * inch
    meta_line_h  = 18

    for label, value in [
        ("Date:", INVOICE_DATE),
    ]:
        draw_label(c, label, meta_label_x, y_meta, bold=True, color=LABEL_GRAY)
        draw_value(c, value, meta_value_x, y_meta, color=BLACK)
        y_meta -= meta_line_h

    # ── LINE-ITEM TABLE ───────────────────────
    y_table = y_meta - 0.35 * inch
    row_h = 22

    # Header row
    c.setFillColor(DARK_HEADER)
    c.rect(MARGIN_L, y_table - row_h + 4, MARGIN_R - MARGIN_L, row_h, fill=1, stroke=0)

    col_item  = MARGIN_L + 0.12 * inch
    col_qty   = MARGIN_R - 3.3 * inch
    col_price = MARGIN_R - 2.1 * inch
    col_amt   = MARGIN_R - 0.5 * inch

    header_y = y_table - 10
    for text, x, right in [
        ("Date of Tutoring",        col_item,  False),
        ("Number of Hours",         col_qty,   True),
        ("Unit Price",  col_price, True),
        ("Total",      col_amt,   True),
    ]:
        c.setFont("Helvetica-Bold", 9)
        c.setFillColor(WHITE)
        if right:
            c.drawRightString(x, header_y, text)
        else:
            c.drawString(x, header_y, text)

    # Data rows
    y_row = y_table - row_h - 6
    balance = 0.0

    for date2, hours, rate, total in curr_info.LINE_ITEMS:
        balance += float(total)

        c.setFont("Helvetica", 9)
        c.setFillColor(BLACK)
        c.drawString(col_item, y_row, date2)
        c.drawRightString(col_qty, y_row, str(hours))
        c.drawRightString(col_price, y_row, money(float(rate)))
        c.drawRightString(col_amt, y_row, money(float(total)))

        y_row -= row_h

    # Divider line
    c.setStrokeColor(LINE_GRAY)
    c.setLineWidth(0.5)
    c.line(MARGIN_L, y_row + 14, MARGIN_R, y_row + 14)

    y_totals = y_row + 2
    label_x  = MARGIN_R - 1.5 * inch
    value_x  = MARGIN_R - 0.5 * inch
    totals_line_h = 18

    y_totals -= totals_line_h
    draw_right(c, "Balance Due: ", label_x, y_totals, bold=True, color=LABEL_GRAY, size=9)
    draw_right(c, money(balance), MARGIN_R - 0.5 * inch, y_totals, bold=True, color=BLACK, size=10)
    

    c.save()
    print(f"Invoice saved to: {curr_info.OUTPUT_FILE}")

#Running through students to select students and generating invoices for each student:
def generate_invoices():
    for s in df['Student'].unique():
        curr_df = df_dict[s].copy()
        
        of, bt = set_values(curr_df)
        curr_info = StudentInfo(of, bt)
        
        curr_df = curr_df[['Date', 'Hours', 'Rate']]
        curr_df['Total'] = curr_df['Hours'] * curr_df['Rate']

        curr_info.setLineItems(curr_df)

        generate_invoice(curr_info)

class StudentInfo:
    def __init__(self, of, bt):
        self.OUTPUT_FILE = of
        self.BILL_TO = bt

    def setLineItems(self, curr_df):
        self.LINE_ITEMS = [tuple(row) for row in curr_df.astype(str).itertuples(index=False)]


generate_invoices()