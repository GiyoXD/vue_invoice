import logging
import openpyxl
from datetime import datetime
from typing import Dict, Any, Union
from core.models import InvoiceDocument

logger = logging.getLogger(__name__)

class MetadataSheetBuilder:
    """
    Builder responsible for creating and populating the hidden 'DeepSheet' 
    which stores metadata for stable referencing in Excel formulas.
    """

    @staticmethod
    def build(workbook: openpyxl.Workbook, invoice_data: InvoiceDocument):
        """
        Injects a hidden 'DeepSheet' containing metadata.
        
        Row-based layout for easy VLOOKUP:
        - Column A: label (invoice_no, ref_no, date, net, gross)
        - Column B: value
        
        Usage: =VLOOKUP("net", DeepSheet!A:B, 2, FALSE)
        """
        SHEET_NAME = "DeepSheet"
        
        # Create or get sheet - ENSURE CLEAN OVERRIDE
        if SHEET_NAME in workbook.sheetnames:
            del workbook[SHEET_NAME]
        ws = workbook.create_sheet(SHEET_NAME)
        
        # Set to very hidden
        ws.sheet_state = 'veryHidden'
        
        # --- Extract values from invoice_data ---
        inv_no = ""
        ref_no = ""
        inv_date = ""
        
        # source 1: invoice_info
        if invoice_data.invoice_info:
            inv_no = invoice_data.invoice_info.col_inv_no
            ref_no = invoice_data.invoice_info.col_inv_ref
            inv_date = invoice_data.invoice_info.col_inv_date
        
        # source 2: InvoiceDocument detail_rows
        if not (inv_no and ref_no and inv_date):
            for row in invoice_data.detail_rows:
                if not inv_no and row.col_inv_no:
                    inv_no = str(row.col_inv_no)
                if not ref_no and row.col_inv_ref:
                    ref_no = str(row.col_inv_ref)
                if not inv_date and row.col_inv_date:
                    inv_date = str(row.col_inv_date)
                if inv_no and ref_no and inv_date:
                    break

        # --- NEW: Ensure inv_date is a native Date/Datetime object for Excel ---
        if inv_date and isinstance(inv_date, str):
            try:
                # Handle ISO format (e.g. "2026-03-20" or "2026-03-20T00:00:00")
                if 'T' in inv_date:
                    inv_date = datetime.fromisoformat(inv_date)
                else:
                    # Try YYYY-MM-DD
                    inv_date = datetime.strptime(inv_date, "%Y-%m-%d")
            except ValueError as e:
                logger.warning(f"Failed to parse date string '{inv_date}': {e}")
                # Fallback: leave as string if parsing fails

        # source 3: footer_data.grand_total for net/gross/amount
        net_val = ""
        gross_val = ""
        amount_val = ""
        grand_total = invoice_data.footer_data.grand_total
        try:
            if grand_total.col_net is not None and grand_total.col_net != "":
                net_val = float(grand_total.col_net)
        except (ValueError, TypeError):
            net_val = ""
        try:
            if grand_total.col_gross is not None and grand_total.col_gross != "":
                gross_val = float(grand_total.col_gross)
        except (ValueError, TypeError):
            gross_val = ""
        try:
            if grand_total.col_amount is not None and grand_total.col_amount != "":
                amount_val = float(grand_total.col_amount)
        except (ValueError, TypeError):
            amount_val = ""

        # --- Write row-based layout (Col A = label, Col B = value) ---
        rows = [
            ("ref_no",     ref_no),
            ("invoice_no", inv_no),
            ("date",       inv_date),
            ("net",        net_val),
            ("gross",      gross_val),
            ("amount",     amount_val),
        ]
        for row_idx, (label, value) in enumerate(rows, 1):
            ws.cell(row=row_idx, column=1, value=label)
            cell = ws.cell(row=row_idx, column=2, value=value)
            if label == "date" and isinstance(value, datetime):
                cell.number_format = 'yyyy-mm-dd'
        
        logger.debug(f"Injected veryHidden '{SHEET_NAME}' with metadata: Inv={inv_no}, Ref={ref_no}, Date={inv_date}, Net={net_val}, Gross={gross_val}, Amount={amount_val}")
