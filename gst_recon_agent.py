"""
GST Reconciliation Agent
Exact 5-column reconciliation between 1st Excel (GSTR) and 2nd Excel (Tally/Books).
Matches:
  1. Legal Name / Party Name (with ≥90% fuzzy match)
  2. Taxable Value
  3. IGST
  4. CGST
  5. SGST
Sorted ascending by Taxable Value. Outputs only unmatched records with clear reasons.
"""

import os
import difflib
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd

def clean_str(val):
    if val is None or pd.isna(val):
        return ""
    return str(val).strip()

def clean_num(val):
    if val is None or pd.isna(val) or val == "":
        return 0.0
    try:
        if isinstance(val, (int, float)):
            return round(float(val), 2)
        s = str(val).replace(",", "").strip()
        return round(float(s), 2)
    except:
        return 0.0

def clean_name(s):
    if not s:
        return ""
    s = str(s).lower().strip()
    s = re.sub(r'\bpvt\.?\s*ltd\.?\b', 'private limited', s)
    s = re.sub(r'\bltd\.?\b', 'limited', s)
    s = re.sub(r'[^a-z0-9\s]', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()

def name_similarity(n1, n2):
    c1 = clean_name(n1)
    c2 = clean_name(n2)
    if c1 == c2:
        return 1.0
    if not c1 or not c2:
        return 0.0

    # SequenceMatcher ratio
    ratio = difflib.SequenceMatcher(None, c1, c2).ratio()

    # Token overlap ratio
    tokens1 = set(c1.split())
    tokens2 = set(c2.split())
    if tokens1 and tokens2:
        token_ratio = (2.0 * len(tokens1.intersection(tokens2))) / (len(tokens1) + len(tokens2))
        ratio = max(ratio, token_ratio)

    # Substring check
    if (c1 in c2 or c2 in c1) and min(len(c1), len(c2)) >= 4:
        ratio = max(ratio, 0.92)

    return ratio

def generate_blank_templates(dir_path="."):
    """Generates the 2 blank template files."""
    os.makedirs(dir_path, exist_ok=True)
    
    # 1st Excel Template
    file1 = os.path.join(dir_path, "1st_Excel_GSTR_Template.xlsx")
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "GSTR_Data"
    headers1 = ["Invoice Date", "Invoice Number", "Legal Name", "Taxable Value", "IGST", "CGST", "SGST"]
    ws1.append(headers1)
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    for col_num in range(1, len(headers1) + 1):
        cell = ws1.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws1.column_dimensions[get_column_letter(col_num)].width = 18
    wb1.save(file1)

    # 2nd Excel Template
    file2 = os.path.join(dir_path, "2nd_Excel_Tally_Template.xlsx")
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "Tally_Data"
    headers2 = ["Voucher Date", "Voucher No.", "Party Name", "Taxable Value", "IGST", "CGST", "SGST"]
    ws2.append(headers2)
    header_fill2 = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    for col_num in range(1, len(headers2) + 1):
        cell = ws2.cell(row=1, column=col_num)
        cell.fill = header_fill2
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws2.column_dimensions[get_column_letter(col_num)].width = 18
    wb2.save(file2)

    return file1, file2

def parse_sheet_rows(file_path, is_sheet1=True):
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active
    all_rows = list(ws.iter_rows(values_only=True))
    if not all_rows or len(all_rows) < 2:
        return []

    # Detect header row
    header_row_idx = 0
    col_map = {}
    for r_idx, r in enumerate(all_rows[:10]):
        row_str = " ".join([clean_str(c).lower() for c in r])
        if ('taxable' in row_str or 'name' in row_str) and ('igst' in row_str or 'cgst' in row_str or 'date' in row_str):
            header_row_idx = r_idx
            break

    header = [clean_str(c).lower() for c in all_rows[header_row_idx]]
    for idx, h in enumerate(header):
        if 'invoice date' in h or 'voucher date' in h or 'date' in h:
            col_map.setdefault('date', idx)
        elif 'invoice number' in h or 'voucher no' in h or 'number' in h or 'no.' in h or 'no' in h:
            col_map.setdefault('doc_no', idx)
        elif 'legal name' in h or 'party name' in h or 'particular' in h or 'name' in h:
            col_map.setdefault('name', idx)
        elif 'taxable value' in h or 'taxable' in h or 'value' in h:
            col_map.setdefault('taxable', idx)
        elif 'igst' in h or 'integrated' in h:
            col_map.setdefault('igst', idx)
        elif 'cgst' in h or 'central' in h:
            col_map.setdefault('cgst', idx)
        elif 'sgst' in h or 'state' in h:
            col_map.setdefault('sgst', idx)

    records = []
    source_name = "1st Sheet (GSTR)" if is_sheet1 else "2nd Sheet (Tally)"
    for r_idx, r in enumerate(all_rows[header_row_idx + 1:], start=header_row_idx + 2):
        if not any(r):
            continue
        row_text = " ".join([clean_str(c).lower() for c in r])
        if any(term in row_text for term in ['opening balance', 'closing balance', 'grand total', 'total']):
            continue

        name = clean_str(r[col_map.get('name', 2)]) if col_map.get('name') is not None and col_map.get('name') < len(r) else ""
        if not name:
            continue

        taxable = clean_num(r[col_map.get('taxable', 3)]) if col_map.get('taxable') is not None and col_map.get('taxable') < len(r) else 0.0
        igst = clean_num(r[col_map.get('igst', 4)]) if col_map.get('igst') is not None and col_map.get('igst') < len(r) else 0.0
        cgst = clean_num(r[col_map.get('cgst', 5)]) if col_map.get('cgst') is not None and col_map.get('cgst') < len(r) else 0.0
        sgst = clean_num(r[col_map.get('sgst', 6)]) if col_map.get('sgst') is not None and col_map.get('sgst') < len(r) else 0.0
        doc_no = clean_str(r[col_map.get('doc_no', 1)]) if col_map.get('doc_no') is not None and col_map.get('doc_no') < len(r) else ""
        date_val = clean_str(r[col_map.get('date', 0)]) if col_map.get('date') is not None and col_map.get('date') < len(r) else ""

        records.append({
            'source': source_name,
            'row_idx': r_idx,
            'date': date_val[:10] if date_val else "",
            'doc_no': doc_no,
            'name': name,
            'taxable': taxable,
            'igst': igst,
            'cgst': cgst,
            'sgst': sgst,
            'matched': False
        })

    return records

def reconcile_sheets(file1_path, file2_path, name_threshold=0.90, tolerance=0.5):
    """
    Reconciles 1st Sheet against 2nd Sheet following the 5-column rule:
      1. Legal Name == Party Name (with ≥90% fuzzy match)
      2. Taxable Value == Taxable Value
      3. IGST == IGST
      4. CGST == CGST
      5. SGST == SGST
    Both sheets sorted ascending by Taxable Value.
    Matched rows are excluded from result.
    Only unmatched rows are returned with reasons.
    """
    s1_rows = parse_sheet_rows(file1_path, is_sheet1=True)
    s2_rows = parse_sheet_rows(file2_path, is_sheet1=False)

    total_s1 = len(s1_rows)
    total_s2 = len(s2_rows)

    # 1. Sort both lists by Taxable Value ascending
    s1_rows.sort(key=lambda x: x['taxable'])
    s2_rows.sort(key=lambda x: x['taxable'])

    for r in s1_rows: r['matched'] = False
    for r in s2_rows: r['matched'] = False

    # 2. Step 1: Complete Match across all 5 columns (Name ≥ 90% AND Taxable, IGST, CGST, SGST match)
    matched_count = 0
    for r1 in s1_rows:
        for r2 in s2_rows:
            if r2['matched']:
                continue
            sim = name_similarity(r1['name'], r2['name'])
            if sim >= name_threshold:
                taxable_match = abs(r1['taxable'] - r2['taxable']) <= tolerance
                igst_match = abs(r1['igst'] - r2['igst']) <= tolerance
                cgst_match = abs(r1['cgst'] - r2['cgst']) <= tolerance
                sgst_match = abs(r1['sgst'] - r2['sgst']) <= tolerance

                if taxable_match and igst_match and cgst_match and sgst_match:
                    r1['matched'] = True
                    r2['matched'] = True
                    matched_count += 1
                    break

    # 3. Collect Unmatched records with crisp reasons
    unmatched_results = []

    # Evaluate unmatched in 1st sheet against 2nd sheet
    for r1 in s1_rows:
        if r1['matched']:
            continue
        cands = [r2 for r2 in s2_rows if name_similarity(r1['name'], r2['name']) >= name_threshold]
        if cands:
            cand = cands[0]
            reason = f"Party name matched (≥90%), but Taxable Value/Tax mismatch (2nd Sheet has Taxable: ₹{cand['taxable']}, IGST: ₹{cand['igst']}, CGST: ₹{cand['cgst']}, SGST: ₹{cand['sgst']})"
        else:
            reason = "This is not in 2nd sheet"

        unmatched_results.append({
            'Source Sheet': '1st Sheet (GSTR)',
            'Date': r1['date'],
            'Invoice / Voucher No': r1['doc_no'],
            'Party / Legal Name': r1['name'],
            'Taxable Value': r1['taxable'],
            'IGST': r1['igst'],
            'CGST': r1['cgst'],
            'SGST': r1['sgst'],
            'Reason': reason
        })

    # Evaluate unmatched in 2nd sheet against 1st sheet
    for r2 in s2_rows:
        if r2['matched']:
            continue
        cands = [r1 for r1 in s1_rows if name_similarity(r2['name'], r1['name']) >= name_threshold]
        if cands:
            cand = cands[0]
            reason = f"Party name matched (≥90%), but Taxable Value/Tax mismatch (1st Sheet has Taxable: ₹{cand['taxable']}, IGST: ₹{cand['igst']}, CGST: ₹{cand['cgst']}, SGST: ₹{cand['sgst']})"
        else:
            reason = "This is not in 1st sheet"

        unmatched_results.append({
            'Source Sheet': '2nd Sheet (Tally)',
            'Date': r2['date'],
            'Invoice / Voucher No': r2['doc_no'],
            'Party / Legal Name': r2['name'],
            'Taxable Value': r2['taxable'],
            'IGST': r2['igst'],
            'CGST': r2['cgst'],
            'SGST': r2['sgst'],
            'Reason': reason
        })

    return {
        'total_sheet1': total_s1,
        'total_sheet2': total_s2,
        'matched_count': matched_count,
        'discrepancies': unmatched_results,
        'count_discrepancies': len(unmatched_results)
    }

def export_result_excel(results, output_path="Reconciliation_Result.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Unmatched_Discrepancies"

    headers = [
        "Source Sheet", "Date", "Invoice / Voucher No", "Party / Legal Name",
        "Taxable Value (₹)", "IGST (₹)", "CGST (₹)", "SGST (₹)", "Reason"
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    thin_border = Border(
        left=Side(style='thin', color='E2E8F0'),
        right=Side(style='thin', color='E2E8F0'),
        top=Side(style='thin', color='E2E8F0'),
        bottom=Side(style='thin', color='E2E8F0')
    )

    for r_idx, item in enumerate(results['discrepancies'], start=2):
        row_vals = [
            item['Source Sheet'],
            item['Date'],
            item['Invoice / Voucher No'],
            item['Party / Legal Name'],
            item['Taxable Value'],
            item['IGST'],
            item['CGST'],
            item['SGST'],
            item['Reason']
        ]
        ws.append(row_vals)
        for col_idx in range(1, len(row_vals) + 1):
            cell = ws.cell(row=r_idx, column=col_idx)
            cell.font = Font(name="Segoe UI", size=9)
            cell.border = thin_border
            if col_idx in [5, 6, 7, 8]:
                cell.number_format = '#,##0.00'
                cell.alignment = Alignment(horizontal="right")
            elif col_idx in [1, 2, 3]:
                cell.alignment = Alignment(horizontal="center")

    col_widths = [16, 12, 22, 28, 16, 14, 14, 14, 50]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(output_path)
    print(f"Result Excel saved to {output_path}")

if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description="Reconcile 1st Sheet against 2nd Sheet (5 Columns)")
    parser.add_argument('--init-templates', action='store_true', help="Generate 2 blank templates")
    parser.add_argument('--sheet1', help="Path to 1st Excel (GSTR)")
    parser.add_argument('--sheet2', help="Path to 2nd Excel (Tally)")
    parser.add_argument('--out', default='Reconciliation_Result.xlsx', help="Output Excel path")
    args = parser.parse_args()

    if args.init_templates:
        f1, f2 = generate_blank_templates()
        print(f"Generated templates:\n  1. {f1}\n  2. {f2}")
    elif args.sheet1 and args.sheet2:
        res = reconcile_sheets(args.sheet1, args.sheet2)
        print(f"1st Sheet Rows: {res['total_sheet1']}")
        print(f"2nd Sheet Rows: {res['total_sheet2']}")
        print(f"Matched Rows (Excluded from result): {res['matched_count']}")
        print(f"Total Discrepancies: {res['count_discrepancies']}")
        export_result_excel(res, args.out)
    else:
        print("Please provide --sheet1 and --sheet2, or --init-templates")
