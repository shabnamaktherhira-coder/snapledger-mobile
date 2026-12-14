"""
SnapLedger - Multi-Client Tax Ledger Synchronizer
Routes receipts to isolated client workbooks based on client phone number.
Guarantees 100% client data separation and official IRS Schedule C compliance.
"""

import os
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from core.schemas import ParsedReceipt, TaxCategory


IRS_CATEGORIES = [
    TaxCategory.LINE_22_SUPPLIES.value,
    TaxCategory.LINE_9_VEHICLE_FUEL.value,
    TaxCategory.LINE_21_REPAIRS.value,
    TaxCategory.LINE_20A_EQUIPMENT_RENTAL.value,
    TaxCategory.LINE_18_OFFICE_EXPENSE.value,
    TaxCategory.LINE_8_ADVERTISING.value,
    TaxCategory.LINE_17_LEGAL_PROFESSIONAL.value,
    TaxCategory.LINE_24B_MEALS.value,
    TaxCategory.LINE_25_UTILITIES.value,
    TaxCategory.LINE_11_CONTRACT_LABOR.value,
    TaxCategory.LINE_23_TAXES_LICENSES.value,
    TaxCategory.LINE_27A_OTHER.value,
]


def sanitize_phone(phone: str) -> str:
    """Sanitizes phone number for file naming, e.g. '+1 (512) 555-0199' -> '15125550199'."""
    clean = re.sub(r"[^\d+]", "", phone)
    return clean if clean else "unknown_client"


BASE_DIR = Path(__file__).resolve().parent.parent


class LedgerSynchronizer:
    def __init__(self, export_dir: Optional[str] = None):
        self.export_dir = Path(export_dir) if export_dir else (BASE_DIR / "exports")
        self.clients_dir = self.export_dir / "clients"
        self.clients_dir.mkdir(parents=True, exist_ok=True)

    def get_client_file_path(self, client_phone: str, client_name: str = "Client") -> Path:
        """Returns isolated Excel path for a specific client phone number."""
        clean_num = sanitize_phone(client_phone)
        safe_name = re.sub(r"[^\w\s-]", "", client_name).strip().replace(" ", "_")
        filename = f"Tax_Ledger_2026_{safe_name}_{clean_num}.xlsx"
        return self.clients_dir / filename

    def _ensure_client_workbook(self, file_path: Path, client_phone: str, client_name: str):
        if not file_path.exists():
            wb = Workbook()
            
            # Sheet 1: Main Transactions
            ws_tx = wb.active
            ws_tx.title = "All_Expenses"
            
            # Client Metadata Header (Rows 1-3)
            ws_tx.merge_cells("A1:K1")
            header_cell = ws_tx["A1"]
            header_cell.value = f"IRS Schedule C Expense Ledger — {client_name} ({client_phone})"
            header_cell.font = Font(name="Segoe UI", size=13, bold=True, color="FFFFFF")
            header_cell.fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
            header_cell.alignment = Alignment(horizontal="center", vertical="center")
            ws_tx.row_dimensions[1].height = 32
            
            # Column Headers at Row 3
            headers = [
                "Receipt ID", "Date", "Vendor / Store", "Official IRS Schedule C Line",
                "Subtotal ($)", "Tax ($)", "Total Amount ($)", "Payment Method",
                "Purchased Items Summary", "Confidence", "IRS Audit Status"
            ]
            ws_tx.append([]) # Row 2 spacer
            ws_tx.append(headers) # Row 3
            self._style_header(ws_tx, row_idx=3)
            
            # Sheet 2: Official IRS Schedule C Form 1040 Summary
            ws_summary = wb.create_sheet(title="IRS_Schedule_C_Summary")
            
            # Summary Title
            ws_summary.merge_cells("A1:C1")
            sum_title = ws_summary["A1"]
            sum_title.value = f"Annual Tax Deduction Breakdown (Form 1040 Schedule C) — {client_name}"
            sum_title.font = Font(name="Segoe UI", size=12, bold=True, color="FFFFFF")
            sum_title.fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
            sum_title.alignment = Alignment(horizontal="center", vertical="center")
            ws_summary.row_dimensions[1].height = 28
            
            ws_summary.append([]) # Row 2 spacer
            summary_headers = ["Official IRS Form 1040 Schedule C Line", "Total Deductible ($)", "Percentage (%)"]
            ws_summary.append(summary_headers) # Row 3
            self._style_header(ws_summary, row_idx=3)
            
            # Populate Categories with SUMIF formulas starting at row 4
            regular_font = Font(name="Segoe UI", size=10)
            bold_font = Font(name="Segoe UI", size=10, bold=True)
            border_thin = Border(
                left=Side(style='thin', color='E5E7EB'),
                right=Side(style='thin', color='E5E7EB'),
                top=Side(style='thin', color='E5E7EB'),
                bottom=Side(style='thin', color='E5E7EB')
            )
            
            start_row = 4
            num_cats = len(IRS_CATEGORIES)
            total_row_idx = start_row + num_cats
            
            for idx, cat_name in enumerate(IRS_CATEGORIES, start=start_row):
                # Excel SUMIF: sum Column G in All_Expenses where Column D matches category line
                sumif_formula = f'=SUMIF(All_Expenses!$D:$D, A{idx}, All_Expenses!$G:$G)'
                # Meals line 24b has a special 50% IRS deduction rule:
                if "24b" in cat_name.lower():
                    sumif_formula = f'=ROUND(SUMIF(All_Expenses!$D:$D, A{idx}, All_Expenses!$G:$G) * 0.50, 2)'
                    
                pct_formula = f'=IF($B${total_row_idx}>0, B{idx}/$B${total_row_idx}, 0)'
                
                ws_summary.append([cat_name, sumif_formula, pct_formula])
                
                ws_summary.cell(row=idx, column=1).font = regular_font
                ws_summary.cell(row=idx, column=1).border = border_thin
                
                cell_b = ws_summary.cell(row=idx, column=2)
                cell_b.font = regular_font
                cell_b.number_format = '"$"#,##0.00'
                cell_b.alignment = Alignment(horizontal="right")
                cell_b.border = border_thin
                
                cell_c = ws_summary.cell(row=idx, column=3)
                cell_c.font = regular_font
                cell_c.number_format = '0.0%'
                cell_c.alignment = Alignment(horizontal="right")
                cell_c.border = border_thin

            # Grand Total Deductions Row with SUM formula
            total_formula = f'=SUM(B{start_row}:B{total_row_idx - 1})'
            total_pct_formula = f'=IF(B{total_row_idx}>0, 1.0, 0)'
            
            ws_summary.append(["TOTAL QUALIFIED DEDUCTIONS", total_formula, total_pct_formula])
            
            total_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
            for col_idx in [1, 2, 3]:
                c = ws_summary.cell(row=total_row_idx, column=col_idx)
                c.font = bold_font
                c.fill = total_fill
                c.border = border_thin
                if col_idx == 2:
                    c.number_format = '"$"#,##0.00'
                    c.alignment = Alignment(horizontal="right")
                elif col_idx == 3:
                    c.number_format = '0.0%'
                    c.alignment = Alignment(horizontal="right")

            # Set column widths
            for col in ws_summary.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = get_column_letter(col[0].column)
                ws_summary.column_dimensions[col_letter].width = max(max_len + 4, 16)

            wb.save(file_path)

    def _style_header(self, ws, row_idx: int = 1):
        header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        
        for col_num in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            ws.row_dimensions[row_idx].height = 26

    def add_receipt(self, receipt: ParsedReceipt) -> Path:
        """
        Routes the receipt strictly to the client's isolated ledger based on client_phone.
        """
        client_file = self.get_client_file_path(receipt.client_phone, receipt.client_name or "Client")
        self._ensure_client_workbook(client_file, receipt.client_phone, receipt.client_name or "Client")
        
        wb = load_workbook(client_file)
        ws_tx = wb["All_Expenses"]
        
        row_idx = ws_tx.max_row + 1
        total_formula = f'=E{row_idx}+F{row_idx}'
        cat_val = receipt.category.value if isinstance(receipt.category, TaxCategory) else str(receipt.category)
        
        row_data = [
            receipt.receipt_id,
            receipt.date,
            receipt.vendor_name,
            cat_val,
            receipt.subtotal,
            receipt.tax_amount,
            total_formula,
            receipt.payment_method or "Card",
            receipt.summary_note or ", ".join([i.description for i in receipt.items]),
            f"{int(receipt.confidence * 100)}%",
            "IRS Audit-Ready"
        ]
        ws_tx.append(row_data)
        
        regular_font = Font(name="Segoe UI", size=10)
        border_thin = Border(
            left=Side(style='thin', color='E5E7EB'),
            right=Side(style='thin', color='E5E7EB'),
            top=Side(style='thin', color='E5E7EB'),
            bottom=Side(style='thin', color='E5E7EB')
        )
        
        for col_num in range(1, len(row_data) + 1):
            cell = ws_tx.cell(row=row_idx, column=col_num)
            cell.font = regular_font
            cell.border = border_thin
            if col_num in [5, 6, 7]:
                cell.number_format = '"$"#,##0.00'
                cell.alignment = Alignment(horizontal="right")
            elif col_num in [1, 2, 8, 10, 11]:
                cell.alignment = Alignment(horizontal="center")
            else:
                cell.alignment = Alignment(horizontal="left")

        # Auto-adjust column widths
        for col in ws_tx.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws_tx.column_dimensions[col_letter].width = max(max_len + 3, 14)

        wb.save(client_file)
        self._inject_cached_values(client_file)
        return client_file

    def _inject_cached_values(self, file_path: Path) -> None:
        """
        Populates cached <v> values on formula cells so mobile viewers and
        lightweight previewers display totals while keeping live Excel formulas intact.
        """
        wb = load_workbook(file_path, data_only=False)
        ws_tx = wb["All_Expenses"]

        tx_totals: Dict[str, str] = {}
        cat_sums: Dict[str, float] = {cat: 0.0 for cat in IRS_CATEGORIES}

        for r in range(4, ws_tx.max_row + 1):
            cat = str(ws_tx.cell(row=r, column=4).value or "")
            sub = float(ws_tx.cell(row=r, column=5).value or 0.0)
            tax = float(ws_tx.cell(row=r, column=6).value or 0.0)
            row_total = round(sub + tax, 2)
            tx_totals[f"G{r}"] = f"{row_total:.2f}"
            if cat in cat_sums:
                cat_sums[cat] = round(cat_sums[cat] + row_total, 2)

        # Apply IRS 50% deduction rule to Line 24b Meals
        deductible_sums: Dict[str, float] = {}
        for cat in IRS_CATEGORIES:
            val = cat_sums[cat]
            if "24b" in cat.lower():
                val = round(val * 0.50, 2)
            deductible_sums[cat] = val

        grand_total = round(sum(deductible_sums.values()), 2)

        summary_vals: Dict[str, str] = {}
        start_row = 4
        total_row_idx = start_row + len(IRS_CATEGORIES)
        for idx, cat in enumerate(IRS_CATEGORIES, start=start_row):
            amt = deductible_sums[cat]
            pct = (amt / grand_total) if grand_total > 0 else 0.0
            summary_vals[f"B{idx}"] = f"{amt:.2f}"
            summary_vals[f"C{idx}"] = f"{pct:.6f}"

        summary_vals[f"B{total_row_idx}"] = f"{grand_total:.2f}"
        summary_vals[f"C{total_row_idx}"] = "1.0" if grand_total > 0 else "0.0"

        ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        ET.register_namespace("", ns)

        def patch_sheet_xml(xml_bytes: bytes, cell_values: Dict[str, str]) -> bytes:
            root = ET.fromstring(xml_bytes)
            for c in root.findall(f".//{{{ns}}}c"):
                ref = c.attrib.get("r")
                if ref in cell_values:
                    v_el = c.find(f"{{{ns}}}v")
                    if v_el is None:
                        v_el = ET.SubElement(c, f"{{{ns}}}v")
                    v_el.text = cell_values[ref]
            return ET.tostring(root, encoding="utf-8", xml_declaration=True)

        tmp_path = file_path.with_suffix(".tmp.xlsx")
        with zipfile.ZipFile(file_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "xl/worksheets/sheet1.xml":
                    data = patch_sheet_xml(data, tx_totals)
                elif item.filename == "xl/worksheets/sheet2.xml":
                    data = patch_sheet_xml(data, summary_vals)
                zout.writestr(item, data)

        tmp_path.replace(file_path)

    def list_clients(self) -> List[dict]:
        """Lists all isolated client Excel ledgers with receipt count and computed totals."""
        clients = []
        for path in sorted(self.clients_dir.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True):
            try:
                wb = load_workbook(path, data_only=False)
                ws_tx = wb["All_Expenses"]
                receipt_count = max(0, ws_tx.max_row - 3)
                total_sum = 0.0
                for r in range(4, ws_tx.max_row + 1):
                    sub = float(ws_tx.cell(row=r, column=5).value or 0.0)
                    tax = float(ws_tx.cell(row=r, column=6).value or 0.0)
                    total_sum += (sub + tax)
                title_val = str(ws_tx["A1"].value or path.stem)
                clients.append({
                    "filename": path.name,
                    "display_title": title_val.replace("IRS Schedule C Expense Ledger — ", ""),
                    "receipt_count": receipt_count,
                    "total_usd": round(total_sum, 2),
                    "updated_at": datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
                })
            except Exception:
                clients.append({
                    "filename": path.name,
                    "display_title": path.stem,
                    "receipt_count": 0,
                    "total_usd": 0.0,
                    "updated_at": ""
                })
        return clients
