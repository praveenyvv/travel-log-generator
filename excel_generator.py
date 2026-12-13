import copy
import io
import os
from datetime import datetime
import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage

REFERENCE_TEMPLATE_PATH = os.path.join(
    os.path.dirname(__file__),
    'reference',
    '09-10-2026 & 10-10-2026--Travel voucher.xlsx'
)


def _parse_date(date_val):
    """Parse YYYY-MM-DD or DD-MM-YYYY into a datetime object."""
    if isinstance(date_val, datetime):
        return date_val
    s = str(date_val or '').strip()
    if '-' in s:
        parts = s.split('-')
        if len(parts) == 3:
            try:
                p = [int(x) for x in parts]
                if p[0] > 1000:
                    return datetime(p[0], p[1], p[2])
                return datetime(p[2], p[1], p[0])
            except ValueError:
                pass
    return datetime.now()


def _copy_cell_style(src, dst):
    """Copy full cell style from src cell to dst cell."""
    if src.has_style:
        dst.font = copy.copy(src.font)
        dst.border = copy.copy(src.border)
        dst.fill = copy.copy(src.fill)
        dst.number_format = src.number_format
        dst.alignment = copy.copy(src.alignment)


def create_voucher_workbook(data, template_path=None):
    """
    Creates an Excel workbook (.xlsx) by cloning the exact original company
    travel voucher template sheet ('09-10-2026'), preserving all logo images,
    colors, fonts (Trebuchet MS), column widths, row heights, borders,
    number formats, and approval blocks.
    """
    if template_path is None:
        template_path = REFERENCE_TEMPLATE_PATH

    wb = openpyxl.load_workbook(template_path)
    base_ws = wb['09-10-2026']

    # Rename original template sheets temporarily so user sheet names never collide
    original_sheets = []
    for i, sname in enumerate(list(wb.sheetnames)):
        tmp_name = f"__tmpl_{i}__"
        wb[sname].title = tmp_name
        original_sheets.append(tmp_name)

    # Extract original image bytes so every cloned sheet gets a fresh stream
    base_images = []
    for img in base_ws._images:
        img_bytes = img._data()
        base_images.append((img_bytes, copy.deepcopy(img.anchor), img.width, img.height))

    days = data.get('days', [])
    if not days:
        days = [{
            'date': datetime.now().strftime('%Y-%m-%d'),
            'sheetName': datetime.now().strftime('%d-%m-%Y'),
            'advances': 0,
            'legs': []
        }]

    employee_name = data.get('employeeName', 'Sai Krishna Meesala')
    reporting_manager = data.get('reportingManager', 'Kedar Narvekar')
    default_customer = data.get('customerName', 'NOVAMESH, COFORGE')
    month_dt = _parse_date(data.get('monthOfExpenses', '2026-10-10'))

    used_titles = set()

    for day_idx, day_info in enumerate(days):
        raw_title = day_info.get('sheetName') or day_info.get('date') or f'Day {day_idx + 1}'
        sheet_title = str(raw_title).replace('/', '-').replace('\\', '-').replace(':', '-').replace('*', '-').replace('?', '-').replace('[', '-').replace(']', '-')[:31]
        if sheet_title in used_titles or sheet_title in original_sheets:
            sheet_title = f"{sheet_title[:27]}_{day_idx + 1}"
        used_titles.add(sheet_title)

        # Clone exact template sheet
        ws = wb.copy_worksheet(base_ws)
        ws.title = sheet_title

        # Copy all embedded images (e.g., Meganet logo) with fresh byte streams
        for img_bytes, anchor, width, height in base_images:
            new_img = OpenpyxlImage(io.BytesIO(img_bytes))
            new_img.anchor = copy.deepcopy(anchor)
            new_img.width = width
            new_img.height = height
            ws.add_image(new_img)

        # Update top metadata (keeping exact original fonts & formats)
        ws['E3'].value = employee_name
        ws['E4'].value = reporting_manager
        ws['E5'].value = month_dt
        ws['E5'].number_format = 'mmm-yy'

        day_dt = _parse_date(day_info.get('date', ''))
        legs = day_info.get('legs', [])
        num_legs = len(legs)

        # In base_ws ('09-10-2026'), rows 9..20 are the 12 table rows before footer (row 21 = SUBTOTAL).
        # We reserve row 20 as the spacer row before SUBTOTAL on row 21, so 11 legs fit natively in rows 9..19.
        # If num_legs > 11, we shift the footer down by (num_legs - 11) rows.
        max_native_legs = 11
        extra_rows = max(0, num_legs - max_native_legs)

        if extra_rows > 0:
            # 1. Identify and unmerge footer merges (start row >= 21)
            footer_merges = []
            for rng in list(ws.merged_cells.ranges):
                if rng.min_row >= 21:
                    footer_merges.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
                    ws.unmerge_cells(str(rng))

            # 2. Copy footer rows (21..44) down by extra_rows (bottom-up to avoid overwriting)
            max_footer_row = 44
            for r in range(max_footer_row, 20, -1):
                dst_r = r + extra_rows
                ws.row_dimensions[dst_r].height = ws.row_dimensions[r].height
                for c in range(1, 26):
                    src_cell = ws.cell(r, c)
                    dst_cell = ws.cell(dst_r, c)
                    dst_cell.value = src_cell.value
                    _copy_cell_style(src_cell, dst_cell)

            # 3. Re-apply shifted footer merges
            for min_r, min_c, max_r, max_c in footer_merges:
                ws.merge_cells(
                    start_row=min_r + extra_rows,
                    start_column=min_c,
                    end_row=max_r + extra_rows,
                    end_column=max_c
                )

            # 4. Format the newly added data rows (20 .. 20 + extra_rows - 1) using row 10's exact style
            for r in range(20, 20 + extra_rows):
                ws.row_dimensions[r].height = ws.row_dimensions[10].height
                for c in range(1, 26):
                    _copy_cell_style(ws.cell(10, c), ws.cell(r, c))
                    ws.cell(r, c).value = None

            # 5. Also ensure spacer row (20 + extra_rows) has row 20's style
            spacer_r = 20 + extra_rows
            ws.row_dimensions[spacer_r].height = ws.row_dimensions[20].height
            for c in range(1, 26):
                _copy_cell_style(base_ws.cell(20, c), ws.cell(spacer_r, c))
                ws.cell(spacer_r, c).value = None

        # Clear all data rows (9 .. 19 + extra_rows) before writing
        last_data_area_row = 19 + extra_rows
        for r in range(9, last_data_area_row + 1):
            for c in range(2, 22):
                ws.cell(r, c).value = None
            # Ensure R:T is merged for every data row
            rt_merged = any(
                rng.min_row == r and rng.max_row == r and rng.min_col == 18 and rng.max_col == 20
                for rng in ws.merged_cells.ranges
            )
            if not rt_merged:
                try:
                    ws.merge_cells(start_row=r, start_column=18, end_row=r, end_column=20)
                except Exception:
                    pass

        # Write leg rows starting at Row 9
        daily_subtotal = 0.0
        for idx, leg in enumerate(legs, 1):
            r = 8 + idx
            row_dt = _parse_date(leg.get('date')) if leg.get('date') else day_dt
            ws.cell(r, 2).value = idx                           # B: Sr. No
            ws.cell(r, 3).value = row_dt                        # C: Date
            ws.cell(r, 3).number_format = '[$-409]d/mmm/yy'
            ws.cell(r, 4).value = leg.get('customer') or default_customer  # D: Customer
            ws.cell(r, 5).value = leg.get('from', '')           # E: From
            ws.cell(r, 6).value = leg.get('to', '')             # F: To
            ws.cell(r, 9).value = leg.get('purpose', '')        # I: Purpose

            mode = str(leg.get('mode', '')).lower().strip()
            amount = float(leg.get('amount', 0) or 0)
            km = leg.get('km', '')

            if mode in ('bike', 'motorcycle'):
                ws.cell(r, 7).value = 'Bike'
                if km not in (None, ''):
                    try:
                        ws.cell(r, 8).value = float(km)
                    except (ValueError, TypeError):
                        ws.cell(r, 8).value = km
                ws.cell(r, 15).value = amount  # O: Bike
            elif mode == 'car':
                ws.cell(r, 7).value = 'Car'
                if km not in (None, ''):
                    try:
                        ws.cell(r, 8).value = float(km)
                    except (ValueError, TypeError):
                        ws.cell(r, 8).value = km
                ws.cell(r, 16).value = amount  # P: Car
            elif mode == 'flight':
                ws.cell(r, 11).value = amount  # K: Flight
            elif mode == 'bus':
                ws.cell(r, 12).value = amount  # L: Bus
            elif mode == 'auto':
                ws.cell(r, 13).value = amount  # M: Auto
            elif mode == 'taxi':
                ws.cell(r, 14).value = amount  # N: Taxi
            elif mode == 'train':
                ws.cell(r, 17).value = amount  # Q: Train
            elif mode == 'lodging':
                ws.cell(r, 10).value = amount  # J: Lodging
            else:
                ws.cell(r, 18).value = amount  # R:T: Food/Hamali/Others

            ws.cell(r, 21).value = amount      # U: TOTAL
            daily_subtotal += amount

        # Update Footer Totals (Row 21, 22, 23 shifted by extra_rows)
        subtotal_row = 21 + extra_rows
        advances_row = 22 + extra_rows
        reimbursement_row = 23 + extra_rows

        advances_val = float(day_info.get('advances', 0) or 0)
        reimbursement_val = max(0.0, daily_subtotal - advances_val)

        ws.cell(subtotal_row, 21).value = daily_subtotal
        ws.cell(advances_row, 21).value = advances_val
        ws.cell(reimbursement_row, 21).value = reimbursement_val

    # Remove original template sheets
    for orig_name in original_sheets:
        if orig_name in wb.sheetnames:
            wb.remove(wb[orig_name])

    return wb
