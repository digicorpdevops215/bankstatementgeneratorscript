"""
Bank Statement Tax Report Generator
------------------------------------
Extracts financial data from a bank statement image (JPG/PNG) using OCR,
then generates a fully-formatted Excel tax report with pie charts and bar graphs
saved to the same directory.

Requirements:
    pip install openpyxl matplotlib pillow pytesseract

    Also install Tesseract OCR:
    - Ubuntu/Debian: sudo apt-get install tesseract-ocr
    - macOS: brew install tesseract
    - Windows: Download from https://github.com/UB-Mannheim/tesseract/wiki

Usage:
    python bank_tax_report_generator_fixed.py
    → You will be prompted to enter the path to your image file.

    Or pass the path directly:
    python bank_tax_report_generator_fixed.py /path/to/statement.png
"""

import os
import sys
import re
import tempfile
from pathlib import Path
from typing import Dict, List, Tuple, Optional

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage

try:
    from PIL import Image
    import pytesseract
    HAS_OCR = True
except ImportError:
    HAS_OCR = False
    print("⚠️  Warning: pytesseract not installed. OCR features disabled.")
    print("   Install with: pip install pytesseract pillow")


# ─────────────────────────────────────────────
# AUTO-CONFIGURE TESSERACT PATH
# ─────────────────────────────────────────────
def setup_tesseract() -> bool:
    """Auto-detect and configure Tesseract executable path."""
    if not HAS_OCR:
        return False
    
    # Check if tesseract is already accessible
    try:
        pytesseract.get_tesseract_version()
        return True  # Already configured or in PATH
    except Exception:
        pass
    
    # Try common installation paths
    if sys.platform.startswith('win'):
        # Windows paths
        possible_paths = [
            r'C:\Program Files\Tesseract-OCR\tesseract.exe',
            r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
            r'C:\Tesseract-OCR\tesseract.exe',
            os.path.expanduser(r'~\AppData\Local\Tesseract-OCR\tesseract.exe'),
        ]
        for path in possible_paths:
            if os.path.exists(path):
                pytesseract.pytesseract.tesseract_cmd = path
                print(f"✓ Found Tesseract at: {path}")
                return True
        
        print("\n❌ Tesseract not found on Windows!")
        print("   Download from: https://github.com/UB-Mannheim/tesseract/wiki")
        print("   After installing, the script will auto-detect it.")
        return False
        
    elif sys.platform == 'darwin':
        # macOS paths
        possible_paths = [
            '/opt/homebrew/bin/tesseract',  # M1/M2 Mac
            '/usr/local/bin/tesseract',      # Intel Mac
        ]
        for path in possible_paths:
            if os.path.exists(path):
                pytesseract.pytesseract.tesseract_cmd = path
                print(f"✓ Found Tesseract at: {path}")
                return True
        
        print("\n❌ Tesseract not found on macOS!")
        print("   Install with: brew install tesseract")
        return False
        
    else:
        # Linux paths
        possible_paths = [
            '/usr/bin/tesseract',
            '/usr/local/bin/tesseract',
        ]
        for path in possible_paths:
            if os.path.exists(path):
                print(f"✓ Found Tesseract at: {path}")
                return True
        
        print("\n❌ Tesseract not found on Linux!")
        print("   Install with: sudo apt-get install tesseract-ocr")
        return False


# ─────────────────────────────────────────────
# COLOUR PALETTE (industry-standard financial)
# ─────────────────────────────────────────────
C = {
    "ink":       "1A1A2E",
    "cream":     "FAF7F0",
    "paper":     "F5F0E8",
    "border":    "D0C8B0",
    "gold":      "D4A853",
    "accent":    "C8522A",
    "positive":  "3A6B45",
    "negative":  "8B2E2E",
    "muted":     "7A7060",
    "white":     "FFFFFF",
    "light_grn": "E8F5E9",
    "light_red": "FFEBEE",
    "light_gld": "FFF8E1",
    "header_bg": "1A1A2E",
}

INCOME_HEX = ["3A6B45", "6AAB7A", "A8D5A2", "C8E6B8"]
EXPENSE_HEX = ["8B2E2E", "C0504D", "E07B5A", "E8A87C", "F0C897", "D4A853", "9B7B4A"]


# ─────────────────────────────────────────────
# STEP 1 — EXTRACT TEXT FROM IMAGE USING OCR
# ─────────────────────────────────────────────
def extract_text_from_image(image_path: str) -> str:
    """Extract text from image using Tesseract OCR."""
    if not HAS_OCR:
        raise RuntimeError("pytesseract not installed. Install with: pip install pytesseract pillow")
    
    img = Image.open(image_path)
    text = pytesseract.image_to_string(img)
    return text


# ─────────────────────────────────────────────
# STEP 2 — PARSE BANK STATEMENT TEXT
# ─────────────────────────────────────────────
def parse_bank_statement(text: str) -> Dict:
    """
    Parse extracted OCR text and structure into income/expense data.
    This is a simplified parser - you may need to adjust regex patterns
    for your specific bank statement format.
    """
    lines = text.split('\n')
    
    data = {
        'period': 'Unknown Period',
        'income': [],
        'expenses': [],
        'total_income': 0.0,
        'total_expenses': 0.0,
        'notes': 'Auto-extracted from bank statement image'
    }
    
    # Try to find period/month
    for line in lines[:20]:
        # Look for month year patterns
        month_match = re.search(
            r'(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{4})',
            line, re.I
        )
        if month_match:
            data['period'] = f"{month_match.group(1)} {month_match.group(2)}"
            break
    
    # Find sections
    in_income_section = False
    in_expense_section = False
    
    # Pattern to match dollar amounts: $1,234.56 or 1,234.56 or 1234.56
    amount_pattern = r'\$?([\d,]+\.\d{2})'
    
    for line in lines:
        line_upper = line.upper()
        
        # Section detection
        if 'DEPOSIT' in line_upper and ('ADDITION' in line_upper or 'INCOME' in line_upper):
            in_income_section = True
            in_expense_section = False
            continue
        elif 'CHECK' in line_upper and 'DEDUCTION' in line_upper:
            in_income_section = False
            in_expense_section = True
            continue
        elif 'TOTAL' in line_upper:
            # Reset sections at total rows
            in_income_section = False
            in_expense_section = False
            continue
        
        # Try to parse line items
        # Format: Description  Items  Amount
        match = re.search(r'([A-Za-z][\w\s/.-]+?)\s+(\d+)\s+' + amount_pattern, line)
        if match:
            desc = match.group(1).strip()
            items = int(match.group(2))
            amount = float(match.group(3).replace(',', ''))
            
            if in_income_section:
                data['income'].append({
                    'description': desc,
                    'items': items,
                    'amount': amount
                })
            elif in_expense_section:
                data['expenses'].append({
                    'description': desc,
                    'items': items,
                    'amount': amount
                })
    
    # Calculate totals
    data['total_income'] = sum(item['amount'] for item in data['income'])
    data['total_expenses'] = sum(item['amount'] for item in data['expenses'])
    
    return data


# ─────────────────────────────────────────────
# STEP 3 — GENERATE MATPLOTLIB CHARTS → PNG
# ─────────────────────────────────────────────
def hex_to_rgb_float(h: str) -> Tuple[float, float, float]:
    """Convert hex color to RGB float tuple."""
    h = h.lstrip("#")
    return tuple(int(h[i:i+2], 16) / 255 for i in (0, 2, 4))


def make_charts(data: Dict, out_dir: str) -> Dict[str, str]:
    """Generate all charts and return {name: filepath}."""
    income_labels = [r["description"] for r in data["income"]]
    income_amounts = [r["amount"] for r in data["income"]]
    expense_labels = [r["description"] for r in data["expenses"]]
    expense_amounts = [r["amount"] for r in data["expenses"]]

    inc_colors = [hex_to_rgb_float(INCOME_HEX[i % len(INCOME_HEX)]) for i in range(len(income_labels))]
    exp_colors = [hex_to_rgb_float(EXPENSE_HEX[i % len(EXPENSE_HEX)]) for i in range(len(expense_labels))]

    chart_files = {}

    # ── Chart 1: Income Donut ──
    if income_amounts:
        fig, ax = plt.subplots(figsize=(7, 5), facecolor="#FAF7F0")
        wedges, texts, autotexts = ax.pie(
            income_amounts,
            labels=None,
            autopct="%1.1f%%",
            colors=inc_colors,
            startangle=140,
            wedgeprops=dict(width=0.55, edgecolor="#FAF7F0", linewidth=2),
            pctdistance=0.75,
        )
        for at in autotexts:
            at.set_fontsize(8)
            at.set_color("white")
            at.set_fontweight("bold")
        ax.legend(
            wedges, [f"{l}  ${a:,.2f}" for l, a in zip(income_labels, income_amounts)],
            loc="lower center", bbox_to_anchor=(0.5, -0.18),
            ncol=2, fontsize=8, framealpha=0, labelcolor="#1A1A2E",
        )
        ax.set_title("Income by Source", fontsize=13, fontweight="bold",
                     color="#1A1A2E", pad=14)
        total_txt = f"${data['total_income']:,.2f}"
        ax.text(0, 0, total_txt, ha="center", va="center",
                fontsize=11, fontweight="bold", color="#3A6B45")
        plt.tight_layout()
        p = os.path.join(out_dir, "_chart_income_donut.png")
        fig.savefig(p, dpi=150, bbox_inches="tight", facecolor="#FAF7F0")
        plt.close(fig)
        chart_files["income_donut"] = p

    # ── Chart 2: Expense Donut ──
    if expense_amounts:
        fig, ax = plt.subplots(figsize=(7, 5), facecolor="#FAF7F0")
        wedges, texts, autotexts = ax.pie(
            expense_amounts,
            labels=None,
            autopct="%1.1f%%",
            colors=exp_colors,
            startangle=140,
            wedgeprops=dict(width=0.55, edgecolor="#FAF7F0", linewidth=2),
            pctdistance=0.75,
        )
        for at in autotexts:
            at.set_fontsize(8)
            at.set_color("white")
            at.set_fontweight("bold")
        ax.legend(
            wedges, [f"{l}  ${a:,.2f}" for l, a in zip(expense_labels, expense_amounts)],
            loc="lower center", bbox_to_anchor=(0.5, -0.18),
            ncol=2, fontsize=8, framealpha=0, labelcolor="#1A1A2E",
        )
        ax.set_title("Expenses by Category", fontsize=13, fontweight="bold",
                     color="#1A1A2E", pad=14)
        total_txt = f"${data['total_expenses']:,.2f}"
        ax.text(0, 0, total_txt, ha="center", va="center",
                fontsize=11, fontweight="bold", color="#8B2E2E")
        plt.tight_layout()
        p = os.path.join(out_dir, "_chart_expense_donut.png")
        fig.savefig(p, dpi=150, bbox_inches="tight", facecolor="#FAF7F0")
        plt.close(fig)
        chart_files["expense_donut"] = p

    # ── Chart 3: Comparison Bar (side-by-side) ──
    all_labels = income_labels + expense_labels
    all_amounts_inc = income_amounts + [0] * len(expense_labels)
    all_amounts_exp = [0] * len(income_labels) + expense_amounts

    if all_labels:
        fig, ax = plt.subplots(figsize=(10, 4), facecolor="#FAF7F0")
        x = range(len(all_labels))
        width = 0.35
        
        bars_inc = ax.bar([i - width/2 for i in x], all_amounts_inc, width,
                          label="Income", color=hex_to_rgb_float(INCOME_HEX[0]),
                          edgecolor="#FAF7F0", linewidth=1.5)
        bars_exp = ax.bar([i + width/2 for i in x], all_amounts_exp, width,
                          label="Expense", color=hex_to_rgb_float(EXPENSE_HEX[0]),
                          edgecolor="#FAF7F0", linewidth=1.5)
        
        ax.set_xlabel("Category", fontsize=10, fontweight="bold", color="#1A1A2E")
        ax.set_ylabel("Amount ($)", fontsize=10, fontweight="bold", color="#1A1A2E")
        ax.set_title("Income vs. Expense — All Categories", fontsize=13,
                     fontweight="bold", color="#1A1A2E", pad=14)
        ax.set_xticks(x)
        ax.set_xticklabels(all_labels, rotation=45, ha="right", fontsize=8)
        ax.legend(loc="upper left", fontsize=9, framealpha=0.9)
        ax.set_facecolor("#FAF7F0")
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        plt.tight_layout()
        p = os.path.join(out_dir, "_chart_comparison.png")
        fig.savefig(p, dpi=150, bbox_inches="tight", facecolor="#FAF7F0")
        plt.close(fig)
        chart_files["comparison"] = p

    # ── Chart 4: Volume Bar ──
    volume_labels = income_labels + expense_labels
    volume_items = [r["items"] for r in data["income"]] + [r["items"] for r in data["expenses"]]
    volume_colors = inc_colors + exp_colors

    if volume_labels:
        fig, ax = plt.subplots(figsize=(10, 3.5), facecolor="#FAF7F0")
        bars = ax.bar(volume_labels, volume_items, color=volume_colors,
                      edgecolor="#FAF7F0", linewidth=1.5)
        ax.set_xlabel("Category", fontsize=10, fontweight="bold", color="#1A1A2E")
        ax.set_ylabel("Number of Transactions", fontsize=10, fontweight="bold", color="#1A1A2E")
        ax.set_title("Transaction Volume by Category", fontsize=13,
                     fontweight="bold", color="#1A1A2E", pad=14)
        ax.set_xticklabels(volume_labels, rotation=45, ha="right", fontsize=8)
        ax.set_facecolor("#FAF7F0")
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        plt.tight_layout()
        p = os.path.join(out_dir, "_chart_volume.png")
        fig.savefig(p, dpi=150, bbox_inches="tight", facecolor="#FAF7F0")
        plt.close(fig)
        chart_files["volume"] = p

    return chart_files


# ─────────────────────────────────────────────
# STEP 4 — BUILD MULTI-SHEET EXCEL WITH CHARTS
# ─────────────────────────────────────────────
def build_excel(data: Dict, chart_files: Dict[str, str], output_path: str):
    """Build a professional multi-sheet Excel workbook."""
    wb = Workbook()
    
    # Remove default sheet
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]
    
    # Create sheets
    ws_summary = wb.create_sheet("Executive Summary")
    ws_income = wb.create_sheet("Income Detail")
    ws_expense = wb.create_sheet("Expense Detail")
    ws_tax = wb.create_sheet("Tax Notes")
    ws_charts = wb.create_sheet("Charts")

    period = data.get('period', 'Unknown Period')

    # Helper functions for styling
    def font(**kwargs) -> Font:
        defaults = {"name": "Arial", "size": 10, "color": C["ink"]}
        defaults.update(kwargs)
        return Font(**defaults)

    def fill(color: str) -> PatternFill:
        return PatternFill(start_color=color, end_color=color, fill_type="solid")

    def align(horizontal: str = "left", vertical: str = "center", wrap: bool = False) -> Alignment:
        return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap)

    def thin_border(position: Optional[str] = None) -> Border:
        thin = Side(style="thin", color=C["border"])
        if position == "bottom":
            return Border(bottom=thin)
        elif position == "all":
            return Border(left=thin, right=thin, top=thin, bottom=thin)
        return Border()

    # ════════════════════════════════════════════
    #  SHEET 1: EXECUTIVE SUMMARY
    # ════════════════════════════════════════════
    ws = ws_summary
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 35

    # Header
    ws.merge_cells("B1:E1")
    ws["B1"].value = f"EXECUTIVE SUMMARY  ·  {period.upper()}"
    ws["B1"].font = Font(bold=True, size=14, color=C["white"], name="Arial")
    ws["B1"].fill = fill(C["ink"])
    ws["B1"].alignment = align("center", "center")
    ws.row_dimensions[1].height = 28
    for c in range(3, 6):
        ws.cell(row=1, column=c).fill = fill(C["ink"])

    r = 3
    # Key metrics
    metrics = [
        ("Total Income", data['total_income'], C["positive"], C["light_grn"]),
        ("Total Expenses", data['total_expenses'], C["negative"], C["light_red"]),
        ("Net Position", data['total_income'] - data['total_expenses'],
         C["positive"] if data['total_income'] >= data['total_expenses'] else C["negative"],
         C["light_grn"] if data['total_income'] >= data['total_expenses'] else C["light_red"]),
    ]

    for label, value, text_color, bg_color in metrics:
        # Label
        c = ws.cell(row=r, column=2, value=label)
        c.font = font(bold=True, size=11)
        c.fill = fill(C["paper"])
        c.alignment = align("left", "center")
        
        # Value
        c = ws.cell(row=r, column=3, value=value)
        c.number_format = '"$"#,##0.00'
        c.font = font(bold=True, size=12, color=text_color)
        c.fill = fill(bg_color)
        c.alignment = align("right", "center")
        
        ws.row_dimensions[r].height = 24
        r += 1

    r += 1

    # Income summary
    ws.cell(row=r, column=2, value="Income Sources").font = font(bold=True, size=11)
    ws.cell(row=r, column=2).fill = fill(C["paper"])
    r += 1
    for item in data['income']:
        ws.cell(row=r, column=2, value=f"  • {item['description']}").font = font(size=9)
        ws.cell(row=r, column=3, value=item['amount']).number_format = '"$"#,##0.00'
        ws.cell(row=r, column=3).font = font(size=9)
        ws.cell(row=r, column=3).alignment = align("right", "center")
        r += 1

    r += 1

    # Expense summary
    ws.cell(row=r, column=2, value="Expense Categories").font = font(bold=True, size=11)
    ws.cell(row=r, column=2).fill = fill(C["paper"])
    r += 1
    for item in data['expenses']:
        ws.cell(row=r, column=2, value=f"  • {item['description']}").font = font(size=9)
        ws.cell(row=r, column=3, value=item['amount']).number_format = '"$"#,##0.00'
        ws.cell(row=r, column=3).font = font(size=9)
        ws.cell(row=r, column=3).alignment = align("right", "center")
        r += 1

    # ════════════════════════════════════════════
    #  SHEET 2: INCOME DETAIL
    # ════════════════════════════════════════════
    ws = ws_income
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 35
    ws.column_dimensions["C"].width = 15
    ws.column_dimensions["D"].width = 18

    # Header
    ws.merge_cells("B1:D1")
    ws["B1"].value = f"INCOME DETAIL  ·  {period.upper()}"
    ws["B1"].font = Font(bold=True, size=14, color=C["white"], name="Arial")
    ws["B1"].fill = fill(C["ink"])
    ws["B1"].alignment = align("center", "center")
    ws.row_dimensions[1].height = 28
    for c in range(3, 5):
        ws.cell(row=1, column=c).fill = fill(C["ink"])

    # Column headers
    r = 3
    for ci, label in enumerate(["Description", "Items", "Amount"], start=2):
        c = ws.cell(row=r, column=ci, value=label)
        c.font = font(bold=True, size=10)
        c.fill = fill(C["paper"])
        c.alignment = align("center", "center")
        c.border = thin_border("bottom")
    r += 1

    # Data rows
    for item in data['income']:
        ws.cell(row=r, column=2, value=item['description']).font = font(size=10)
        ws.cell(row=r, column=3, value=item['items']).alignment = align("center", "center")
        c = ws.cell(row=r, column=4, value=item['amount'])
        c.number_format = '"$"#,##0.00'
        c.alignment = align("right", "center")
        r += 1

    # Total
    r += 1
    ws.cell(row=r, column=2, value="TOTAL INCOME").font = font(bold=True, size=11)
    ws.cell(row=r, column=2).fill = fill(C["light_grn"])
    c = ws.cell(row=r, column=4, value=data['total_income'])
    c.number_format = '"$"#,##0.00'
    c.font = font(bold=True, size=11, color=C["positive"])
    c.fill = fill(C["light_grn"])
    c.alignment = align("right", "center")

    # ════════════════════════════════════════════
    #  SHEET 3: EXPENSE DETAIL
    # ════════════════════════════════════════════
    ws = ws_expense
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 35
    ws.column_dimensions["C"].width = 15
    ws.column_dimensions["D"].width = 18

    # Header
    ws.merge_cells("B1:D1")
    ws["B1"].value = f"EXPENSE DETAIL  ·  {period.upper()}"
    ws["B1"].font = Font(bold=True, size=14, color=C["white"], name="Arial")
    ws["B1"].fill = fill(C["ink"])
    ws["B1"].alignment = align("center", "center")
    ws.row_dimensions[1].height = 28
    for c in range(3, 5):
        ws.cell(row=1, column=c).fill = fill(C["ink"])

    # Column headers
    r = 3
    for ci, label in enumerate(["Description", "Items", "Amount"], start=2):
        c = ws.cell(row=r, column=ci, value=label)
        c.font = font(bold=True, size=10)
        c.fill = fill(C["paper"])
        c.alignment = align("center", "center")
        c.border = thin_border("bottom")
    r += 1

    # Data rows
    for item in data['expenses']:
        ws.cell(row=r, column=2, value=item['description']).font = font(size=10)
        ws.cell(row=r, column=3, value=item['items']).alignment = align("center", "center")
        c = ws.cell(row=r, column=4, value=item['amount'])
        c.number_format = '"$"#,##0.00'
        c.alignment = align("right", "center")
        r += 1

    # Total
    r += 1
    ws.cell(row=r, column=2, value="TOTAL EXPENSES").font = font(bold=True, size=11)
    ws.cell(row=r, column=2).fill = fill(C["light_red"])
    c = ws.cell(row=r, column=4, value=data['total_expenses'])
    c.number_format = '"$"#,##0.00'
    c.font = font(bold=True, size=11, color=C["negative"])
    c.fill = fill(C["light_red"])
    c.alignment = align("right", "center")

    # ════════════════════════════════════════════
    #  SHEET 4: TAX NOTES
    # ════════════════════════════════════════════
    ws = ws_tax
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 45

    # Header
    ws.merge_cells("B1:E1")
    ws["B1"].value = f"TAX CONSIDERATIONS  ·  {period.upper()}"
    ws["B1"].font = Font(bold=True, size=14, color=C["white"], name="Arial")
    ws["B1"].fill = fill(C["ink"])
    ws["B1"].alignment = align("center", "center")
    ws.row_dimensions[1].height = 28
    for c in range(3, 6):
        ws.cell(row=1, column=c).fill = fill(C["ink"])

    # Column headers
    r = 3
    for ci, label in enumerate(["Description", "Type", "Amount", "Tax Notes"], start=2):
        c = ws.cell(row=r, column=ci, value=label)
        c.font = font(bold=True, size=10)
        c.fill = fill(C["paper"])
        c.alignment = align("center", "center")
        c.border = thin_border("bottom")
    r += 1

    # Tax notes
    tax_notes_income = [
        "Report as ordinary income; may be subject to self-employment tax",
        "Investment income — consider capital gains treatment",
        "Could qualify for exclusion if from specific sources",
        "Check if classified as passive or active income",
    ]
    tax_notes_expense = [
        "Potentially deductible as business expense; verify eligibility",
        "May include deductible payments (rent, insurance, payroll)",
        "Bank fees — may be deductible for business accounts",
        "Clarify nature — could be deductible if business-related",
    ]

    all_items = (
        [(r_data, "INCOME", C["light_grn"], C["positive"])
         for r_data in data["income"]] +
        [(r_data, "EXPENSE", C["light_red"], C["negative"])
         for r_data in data["expenses"]]
    )

    note_idx_inc = 0
    note_idx_exp = 0

    for i, (row_data, t_type, bg, fg) in enumerate(all_items):
        alt_bg = C["cream"] if i % 2 == 0 else C["white"]
        if t_type == "INCOME":
            note = tax_notes_income[note_idx_inc % len(tax_notes_income)]
            note_idx_inc += 1
        else:
            note = tax_notes_expense[note_idx_exp % len(tax_notes_expense)]
            note_idx_exp += 1

        for ci, (val, fmt, aln_h, fnt_kw) in enumerate([
            (row_data["description"], None, "left", {}),
            (t_type, None, "center", {"bold": True, "size": 8, "color": fg}),
            (row_data["amount"], '"$"#,##0.00', "right", {}),
            (note, None, "left", {"size": 8, "color": C["muted"], "italic": True}),
        ], start=2):
            c = ws.cell(row=r, column=ci, value=val)
            c.fill = fill(alt_bg if ci != 3 else bg)
            c.alignment = align(aln_h, "center", wrap=(ci == 5))
            c.border = thin_border("bottom")
            c.font = font(**fnt_kw) if fnt_kw else font(size=10)
            if fmt:
                c.number_format = fmt
        r += 1

    # Disclaimer
    r += 1
    ws.merge_cells(f"B{r}:E{r+1}")
    disclaimer = ws[f"B{r}"]
    disclaimer.value = (
        "⚠  DISCLAIMER: This report is auto-generated from bank statement summary data. "
        "Consult a licensed CPA or tax professional before filing. "
        "Individual transactions may require further classification and supporting documentation."
    )
    disclaimer.font = font(size=9, color=C["muted"], italic=True)
    disclaimer.fill = fill(C["paper"])
    disclaimer.alignment = align("left", "center", wrap=True)
    ws.row_dimensions[r].height = 28
    ws.row_dimensions[r + 1].height = 20

    # ════════════════════════════════════════════
    #  SHEET 5: CHARTS
    # ════════════════════════════════════════════
    ws = ws_charts
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2

    # Header
    ws.merge_cells("B1:M1")
    ws["B1"].value = f"CHARTS & VISUALIZATIONS  ·  {period.upper()}"
    ws["B1"].font = Font(bold=True, size=14, color=C["white"], name="Arial")
    ws["B1"].fill = fill(C["ink"])
    ws["B1"].alignment = align("center", "center")
    ws.row_dimensions[1].height = 28
    for c in range(3, 14):
        ws.cell(row=1, column=c).fill = fill(C["ink"])

    # Embed charts
    positions = {
        "income_donut": ("B", 3, 330, 210),
        "expense_donut": ("H", 3, 330, 210),
        "comparison": ("B", 25, 660, 240),
        "volume": ("B", 45, 660, 220),
    }
    for key, (col_ltr, row_start, w_px, h_px) in positions.items():
        if key in chart_files and os.path.exists(chart_files[key]):
            img = XLImage(chart_files[key])
            img.width = w_px
            img.height = h_px
            anchor = f"{col_ltr}{row_start}"
            ws.add_image(img, anchor)

    # Chart labels
    labels_info = [
        ("B2", "Income by Source"),
        ("H2", "Expenses by Category"),
        ("B24", "Income vs. Expense — All Categories"),
        ("B44", "Transaction Volume by Category"),
    ]
    for cell_addr, label in labels_info:
        cell = ws[cell_addr]
        cell.value = label
        cell.font = Font(bold=True, size=10, color=C["ink"], name="Arial")
        cell.fill = fill(C["paper"])

    # ── Save ──
    wb.save(output_path)
    print(f"\n✅  Excel report saved to:\n    {output_path}")


# ─────────────────────────────────────────────
# MANUAL DATA ENTRY
# ─────────────────────────────────────────────
def manual_data_entry() -> Dict:
    """Allow user to manually enter financial data."""
    data = {
        'period': input("Statement period (e.g., 'August 2024'): ").strip() or "Unknown",
        'income': [],
        'expenses': [],
        'notes': 'Manually entered data'
    }
    
    print("\n─── INCOME ENTRIES ───")
    while True:
        desc = input("Income description (or press Enter to finish): ").strip()
        if not desc:
            break
        try:
            items = int(input("  Number of items: ") or "0")
            amount = float(input("  Amount: $").replace(',', ''))
            data['income'].append({'description': desc, 'items': items, 'amount': amount})
        except ValueError:
            print("  Invalid input, skipping...")
    
    print("\n─── EXPENSE ENTRIES ───")
    while True:
        desc = input("Expense description (or press Enter to finish): ").strip()
        if not desc:
            break
        try:
            items = int(input("  Number of items: ") or "0")
            amount = float(input("  Amount: $").replace(',', ''))
            data['expenses'].append({'description': desc, 'items': items, 'amount': amount})
        except ValueError:
            print("  Invalid input, skipping...")
    
    data['total_income'] = sum(item['amount'] for item in data['income'])
    data['total_expenses'] = sum(item['amount'] for item in data['expenses'])
    
    return data


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
def main():
    print("=" * 60)
    print("  Bank Statement → Tax Report Generator (OCR)")
    print("=" * 60)

    # ── Get image path ──
    if len(sys.argv) > 1:
        image_path = sys.argv[1].strip()
    else:
        image_path = input("\nEnter the full path to your bank statement image (JPG or PNG):\n> ").strip().strip('"').strip("'")

    image_path = os.path.expanduser(image_path)

    if not os.path.exists(image_path):
        print(f"\n❌  File not found: {image_path}")
        sys.exit(1)

    # ── Output path: same directory as input image ──
    image_dir = os.path.dirname(os.path.abspath(image_path))
    image_stem = Path(image_path).stem
    output_path = os.path.join(image_dir, f"{image_stem}_tax_report.xlsx")

    print(f"\n📷  Image:  {image_path}")
    print(f"📄  Output: {output_path}")

    # ── Configure Tesseract ──
    ocr_available = setup_tesseract()
    
    # Check if user wants to use manual data entry instead of OCR
    if not ocr_available:
        print("\n⚠️  OCR not available. Using manual data entry mode.")
        data = manual_data_entry()
    else:
        print("\n⚠️  OCR extraction may not be 100% accurate for all statement formats.")
        choice = input("Do you want to (1) Try OCR auto-extraction or (2) Enter data manually? [1/2]: ").strip()
        
        if choice == '2':
            print("\n📝  Manual data entry mode")
            data = manual_data_entry()
        else:
            # ── Step 1: Extract text via OCR ──
            print("\n🔄  Extracting text from image using OCR...")
            try:
                text = extract_text_from_image(image_path)
                print(f"    ✓ Extracted {len(text)} characters")
                
                # ── Step 2: Parse data ──
                print("\n📊  Parsing financial data...")
                data = parse_bank_statement(text)
                print(f"    ✓ Period: {data.get('period', 'N/A')}")
                print(f"    ✓ Income rows: {len(data.get('income', []))}")
                print(f"    ✓ Expense rows: {len(data.get('expenses', []))}")
                
                if not data['income'] and not data['expenses']:
                    print("\n⚠️  No data extracted. OCR may have failed.")
                    print("Falling back to manual entry...")
                    data = manual_data_entry()
            except Exception as e:
                print(f"\n❌  OCR extraction failed: {e}")
                print("Falling back to manual entry...")
                data = manual_data_entry()

    print(f"\n💰  Total Income: ${data.get('total_income', 0):,.2f}")
    print(f"💸  Total Expenses: ${data.get('total_expenses', 0):,.2f}")

    # ── Step 3: Generate charts ──
    print("\n📊  Generating charts...")
    with tempfile.TemporaryDirectory() as tmp_dir:
        chart_files = make_charts(data, tmp_dir)
        print(f"    ✓ {len(chart_files)} charts created")

        # ── Step 4: Build Excel ──
        print("\n📝  Building Excel workbook...")
        build_excel(data, chart_files, output_path)

    print("\n🎉  Done! Open the .xlsx file to view your tax report.")
    print(f"    → {output_path}")


if __name__ == "__main__":
    main()
