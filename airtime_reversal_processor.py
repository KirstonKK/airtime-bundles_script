"""
Airtime & Bundles Reversal Processor
=====================================
Automates cross-referencing of failed ExpressPay transactions against 
PAY_PEN_PROCESS to generate reversal files.

Output matches the exact format of the manual reversal template:
  AMOUNT | ACCOUNT TO DEBIT | DEBIT ACCOUNT NAME | ACCOUNT TO CREDIT | 
  CREDIT ACCOUNT NAME | NARRATION | SESSION ID
"""

import pandas as pd
import os
import re
import json
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XlImage
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker


# Constants
EXPRESSPAY_ACCOUNT = 1020001515537
EXPRESSPAY_NAME = "EXPRESSPAY GHANA LIMITED"
STATS_LOG_FILE = "dashboard_stats.json"


def load_expresspay_extract(file_path):
    """Load ExpressPay extract CSV file."""
    print(f"Loading ExpressPay Extract: {file_path}")
    df = pd.read_csv(file_path)
    print(f"  Total transactions: {len(df)}")
    return df


def load_pay_pen_process(file_path):
    """Load PAY_PEN_PROCESS CSV file."""
    print(f"Loading PAY_PEN_PROCESS: {file_path}")
    # Skip the first row which is just a title
    df = pd.read_csv(file_path, skiprows=1)
    print(f"  Total payment records: {len(df)}")
    return df


def filter_failed_transactions(expresspay_df):
    """
    Filter for failed transactions (FULFILMENT_TIMEOUT, Third party Timeout, Invalid Request, Insufficient Funds).
    RETRY_LIMIT_REACHED are repetitions of timeouts and are excluded.
    Also excludes any TRACE_IDs that eventually succeeded, and removes duplicates.
    """
    print("\nFiltering failed transactions...")

    failure_types = ['FULFILMENT_TIMEOUT', 'Third party Timeout', 'Invalid Request', 'Insufficient Funds', 'Transaction failed', 'Transaction Pending']
    failed_df = expresspay_df[expresspay_df['RESULT_MSG'].isin(failure_types)].copy()
    fulfilment_count = len(failed_df[failed_df['RESULT_MSG'] == 'FULFILMENT_TIMEOUT'])
    third_party_count = len(failed_df[failed_df['RESULT_MSG'] == 'Third party Timeout'])
    invalid_count = len(failed_df[failed_df['RESULT_MSG'] == 'Invalid Request'])
    insufficient_count = len(failed_df[failed_df['RESULT_MSG'] == 'Insufficient Funds'])
    transaction_failed_count = len(failed_df[failed_df['RESULT_MSG'] == 'Transaction failed'])
    transaction_pending_count = len(failed_df[failed_df['RESULT_MSG'] == 'Transaction Pending'])
    print(f"  FULFILMENT_TIMEOUT transactions: {fulfilment_count}")
    print(f"  Third party Timeout transactions: {third_party_count}")
    print(f"  Invalid Request transactions: {invalid_count}")
    print(f"  Insufficient Funds transactions: {insufficient_count}")
    print(f"  Transaction failed transactions: {transaction_failed_count}")
    print(f"  Transaction Pending transactions: {transaction_pending_count}")

    # Exclude any TRACE_IDs that eventually succeeded
    successful_trace_ids = expresspay_df[
        expresspay_df['RESULT_MSG'] == 'Success'
    ]['TRACE_ID'].unique()
    truly_failed = failed_df[~failed_df['TRACE_ID'].isin(successful_trace_ids)]
    print(f"  Truly failed (never succeeded): {len(truly_failed)}")

    # Remove duplicate TRACE_IDs (keep first occurrence to avoid reversing the same transaction twice)
    before_dedup = len(truly_failed)
    truly_failed = truly_failed.drop_duplicates(subset='TRACE_ID', keep='first')
    dupes_removed = before_dedup - len(truly_failed)
    if dupes_removed > 0:
        print(f"  Duplicates removed: {dupes_removed}")
    print(f"  Unique failed transactions: {len(truly_failed)}")

    return truly_failed


def match_transactions(failed_df, pay_pen_df):
    """
    Match failed transactions with PAY_PEN_PROCESS using TRACE_ID = Narration.
    """
    print("\nMatching transactions...")

    # Clean columns for matching
    pay_pen_df = pay_pen_df.copy()
    pay_pen_df['Narration'] = pay_pen_df['Narration'].astype(str).str.strip()
    failed_df = failed_df.copy()
    failed_df['TRACE_ID'] = failed_df['TRACE_ID'].astype(str).str.strip()

    # Merge on TRACE_ID = Narration
    matched = pd.merge(
        failed_df,
        pay_pen_df,
        left_on='TRACE_ID',
        right_on='Narration',
        how='inner'
    )

    print(f"  Matched transactions: {len(matched)}")

    unmatched_count = len(failed_df) - len(matched)
    if unmatched_count > 0:
        unmatched_ids = set(failed_df['TRACE_ID']) - set(matched['TRACE_ID'])
        print(f"  WARNING: {unmatched_count} failed transactions not found in PAY_PEN_PROCESS")
        for uid in list(unmatched_ids)[:5]:
            print(f"    - {uid}")

    return matched


def build_narration(txn_date_str):
    """
    Build narration string in the format: AirtimeAndBundle dd DDMMYY Rvsd
    Uses the transaction date from the extract.
    """
    try:
        txn_date = pd.to_datetime(txn_date_str)
        date_part = txn_date.strftime('%d%m%y')
    except Exception:
        date_part = datetime.now().strftime('%d%m%y')
    return f"AirtimeAndBundle dd {date_part} Rvsd "


def create_reversal_file(matched_df, output_path, bp_matched_df=None):
    """
    Create the reversal Excel file matching the exact original template format.

    Columns:
      A: AMOUNT
      B: ACCOUNT TO DEBIT  (always ExpressPay collection account)
      C: DEBIT ACCOUNT NAME (always EXPRESSPAY GHANA LIMITED)
      D: ACCOUNT TO CREDIT (customer account from PAY_PEN)
      E: CREDIT ACCOUNT NAME (customer name from PAY_PEN)
      F: NARRATION (AirtimeAndBundle dd DDMMYY Rvsd)
      G: SESSION ID (trace ID with dashes removed)

    Sheet name: today's date e.g. "25 Mar 2026"
    bp_matched_df: optional DataFrame of BP Export failures to append after extract failures.
    """
    print(f"\nGenerating reversal file: {output_path}")

    wb = Workbook()
    ws = wb.active
    ws.title = datetime.now().strftime("%#d %b %Y")

    # Write headers
    headers = [
        "AMOUNT ",
        "ACCOUNT TO DEBIT ",
        "DEBIT ACCOUNT NAME ",
        "ACCOUNT TO CREDIT",
        "CREDIT ACCOUNT NAME ",
        "NARRATION",
        "SESSION ID"
    ]
    center_align = Alignment(horizontal='center')
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True)

    # Handle Amount - could be string or numeric
    matched_df = matched_df.copy()
    if matched_df['Amount'].dtype == 'object':
        matched_df['_amount'] = matched_df['Amount'].str.replace(',', '').astype(float)
    else:
        matched_df['_amount'] = matched_df['Amount'].astype(float)

    # Sort by amount smallest to biggest
    matched_df = matched_df.sort_values('_amount', ascending=True).reset_index(drop=True)

    # Write data rows
    row_num = 2
    for idx in matched_df.index:
        amount = matched_df.loc[idx, '_amount']
        # Convert to int if it's a whole number
        if amount == int(amount):
            amount = int(amount)

        customer_account = matched_df.loc[idx, 'Acc Num1']
        # Get customer name - strip titles like MR, MS, MISS, DR, DR.
        raw_name = str(matched_df.loc[idx, 'Account1 Name']).strip()
        name = raw_name
        for title in ['MR ', 'MRS ', 'MS ', 'MISS ', 'DR. ', 'DR ']:
            if name.upper().startswith(title):
                name = name[len(title):]
                break

        txn_date = str(matched_df.loc[idx, 'TXN_DATE'])
        narration = build_narration(txn_date)
        session_id = str(matched_df.loc[idx, 'TRACE_ID']).replace('-', '')

        ws.cell(row=row_num, column=1, value=amount)
        cell_b = ws.cell(row=row_num, column=2, value=EXPRESSPAY_ACCOUNT)
        cell_b.number_format = '0'
        cell_b.alignment = center_align
        cell_c = ws.cell(row=row_num, column=3, value=EXPRESSPAY_NAME)
        cell_c.alignment = center_align
        cell_d = ws.cell(row=row_num, column=4, value=customer_account)
        cell_d.number_format = '0'
        cell_d.alignment = center_align
        cell_e = ws.cell(row=row_num, column=5, value=name)
        cell_e.alignment = center_align
        cell_f = ws.cell(row=row_num, column=6, value=narration)
        cell_f.alignment = center_align
        cell_g = ws.cell(row=row_num, column=7, value=session_id)
        cell_g.alignment = center_align
        row_num += 1

    extract_count = row_num - 2

    # Append BP Export failures (if any)
    bp_count = 0
    if bp_matched_df is not None and not bp_matched_df.empty:
        bp_df = bp_matched_df.copy()
        if bp_df['Amount'].dtype == 'object':
            bp_df['_amount'] = bp_df['Amount'].str.replace(',', '').astype(float)
        else:
            bp_df['_amount'] = bp_df['Amount'].astype(float)

        bp_df = bp_df.sort_values('_amount', ascending=True).reset_index(drop=True)

        for idx in bp_df.index:
            amount = bp_df.loc[idx, '_amount']
            if amount == int(amount):
                amount = int(amount)

            customer_account = bp_df.loc[idx, 'Acc Num1']
            raw_name = str(bp_df.loc[idx, 'Account1 Name']).strip()
            name = raw_name
            for title in ['MR ', 'MRS ', 'MS ', 'MISS ', 'DR. ', 'DR ']:
                if name.upper().startswith(title):
                    name = name[len(title):]
                    break

            # BP Export uses 'timestamp' for date and 'client_ref' for trace ID
            txn_date = str(bp_df.loc[idx, 'timestamp'])
            narration = build_narration(txn_date)
            session_id = str(bp_df.loc[idx, 'client_ref']).replace('-', '')

            ws.cell(row=row_num, column=1, value=amount)
            cell_b = ws.cell(row=row_num, column=2, value=EXPRESSPAY_ACCOUNT)
            cell_b.number_format = '0'
            cell_b.alignment = center_align
            cell_c = ws.cell(row=row_num, column=3, value=EXPRESSPAY_NAME)
            cell_c.alignment = center_align
            cell_d = ws.cell(row=row_num, column=4, value=customer_account)
            cell_d.number_format = '0'
            cell_d.alignment = center_align
            cell_e = ws.cell(row=row_num, column=5, value=name)
            cell_e.alignment = center_align
            cell_f = ws.cell(row=row_num, column=6, value=narration)
            cell_f.alignment = center_align
            cell_g = ws.cell(row=row_num, column=7, value=session_id)
            cell_g.alignment = center_align
            row_num += 1

        bp_count = len(bp_df)
        print(f"  ExpressPay failures appended: {bp_count}")

    # Adjust column widths
    col_widths = {'A': 10, 'B': 18, 'C': 28, 'D': 18, 'E': 35, 'F': 35, 'G': 38}
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    wb.save(output_path)
    total_count = extract_count + bp_count
    print(f"  Reversal file saved with {total_count} transactions ({extract_count} extract + {bp_count} ExpressPay)")
    return total_count


def load_bp_export(file_path):
    """Load BP Export CSV file from ExpressPay."""
    print(f"Loading ExpressPay file: {file_path}")
    df = pd.read_csv(file_path)
    # Only keep DEBIT rows (actual transactions, not CREDIT commission rows)
    df = df[df['action'] == 'DEBIT'].copy()
    print(f"  Total transactions (DEBIT rows): {len(df)}")
    return df


def filter_bp_export_failures(bp_df, existing_trace_ids=None):
    """
    Filter BP Export for failed transactions (status != 'Successful').
    Excludes any trace IDs already flagged as failures from the FNB extract to avoid duplicates.
    """
    print("\nFiltering ExpressPay failures...")

    failed = bp_df[bp_df['status'] != 'Successful'].copy()
    print(f"  Failed transactions in ExpressPay: {len(failed)}")

    if len(failed) == 0:
        print("  No failures found in ExpressPay.")
        return pd.DataFrame()

    # Remove duplicates within bp-export itself
    before_dedup = len(failed)
    failed = failed.drop_duplicates(subset='client_ref', keep='first')
    dupes_removed = before_dedup - len(failed)
    if dupes_removed > 0:
        print(f"  ExpressPay internal duplicates removed: {dupes_removed}")

    # Remove any that overlap with FNB extract failures (already being reversed)
    if existing_trace_ids is not None and len(existing_trace_ids) > 0:
        before_overlap = len(failed)
        failed = failed[~failed['client_ref'].isin(existing_trace_ids)]
        overlap_removed = before_overlap - len(failed)
        if overlap_removed > 0:
            print(f"  Already in extract failures (duplicates removed): {overlap_removed}")

    print(f"  Unique ExpressPay failures to reverse: {len(failed)}")
    return failed


def match_bp_export_transactions(bp_failed_df, pay_pen_df):
    """
    Match BP Export failed transactions with PAY_PEN_PROCESS using client_ref = Narration.
    """
    print("\nMatching ExpressPay failures against PAY_PEN...")

    pay_pen_df = pay_pen_df.copy()
    pay_pen_df['Narration'] = pay_pen_df['Narration'].astype(str).str.strip()
    bp_failed_df = bp_failed_df.copy()
    bp_failed_df['client_ref'] = bp_failed_df['client_ref'].astype(str).str.strip()

    matched = pd.merge(
        bp_failed_df,
        pay_pen_df,
        left_on='client_ref',
        right_on='Narration',
        how='inner'
    )

    print(f"  Matched ExpressPay failures: {len(matched)}")

    unmatched_count = len(bp_failed_df) - len(matched)
    if unmatched_count > 0:
        unmatched_ids = set(bp_failed_df['client_ref']) - set(matched['client_ref'])
        print(f"  WARNING: {unmatched_count} ExpressPay failures not found in PAY_PEN_PROCESS")
        for uid in list(unmatched_ids)[:5]:
            print(f"    - {uid}")

    return matched


def extract_date_from_filename(filename):
    """Extract the date from an ExpressPay filename (YYYYMMDD at end)."""
    match = re.search(r'(\d{8})\.\w+$', filename)
    if match:
        return match.group(1)
    return None


def sort_expresspay_files_by_date(file_list):
    """Sort ExpressPay files by the date embedded in their filenames."""
    dated_files = []
    for f in file_list:
        date_str = extract_date_from_filename(f)
        if date_str:
            dated_files.append((date_str, f))
        else:
            dated_files.append(('00000000', f))
    dated_files.sort(key=lambda x: x[0])
    return [f for _, f in dated_files]


def process_single_extract(expresspay_file, pay_pen_df, expresspay_df=None):
    """Process a single ExpressPay extract file and return matched transactions."""
    basename = os.path.basename(expresspay_file)
    print(f"\n{'─' * 60}")
    print(f"Processing: {basename}")
    print(f"{'─' * 60}")

    if expresspay_df is None:
        expresspay_df = load_expresspay_extract(expresspay_file)
    failed_df = filter_failed_transactions(expresspay_df)

    print(f"  Summary: {len(expresspay_df)} total | "
          f"{len(expresspay_df[expresspay_df['RESULT_MSG'] == 'Success'])} success | "
          f"{len(failed_df)} failed (timeout) | "
          f"{len(expresspay_df[expresspay_df['RESULT_MSG'] == 'RETRY_LIMIT_REACHED'])} retry (excluded)")

    if len(failed_df) == 0:
        print("  No failed transactions requiring reversal — skipping.")
        return pd.DataFrame()

    matched_df = match_transactions(failed_df, pay_pen_df)

    if len(matched_df) == 0:
        print("  No matches found — skipping.")
        return pd.DataFrame()

    return matched_df


def _pct(part, whole):
    """Percentage rounded to 2dp; 0 when the base is empty."""
    return round(part / whole * 100, 2) if whole > 0 else 0


def compute_transaction_totals(extract_df, bp_df):
    """
    Unique transaction totals for FNB (extract), ExpressPay (export) and the combined view.

    The extract TRACE_ID and the export client_ref are the same transaction reference.
      - FNB extract: RETRY_LIMIT_REACHED rows are duplicates and are dropped; a reference
        that ever succeeded counts as successful.
      - ExpressPay export: DEBIT rows only (the CREDIT row is the commission leg of the same
        transaction), de-duplicated on client_ref. Covers the full day by timestamp.
      - Combined: de-duplicated union of both files. A transaction present in only one file
        is still counted. If the files disagree on the outcome the export wins, because the
        FNB recon file is cut off at EOD.
    """
    ext = extract_df[extract_df['RESULT_MSG'] != 'RETRY_LIMIT_REACHED'].copy()
    ext['_ref'] = ext['TRACE_ID'].astype(str).str.strip().str.lower()
    ext['_ok'] = ext['RESULT_MSG'] == 'Success'
    ext_status = ext.groupby('_ref')['_ok'].max().astype(bool).to_dict()

    bp_status = {}
    if bp_df is not None and not bp_df.empty:
        bp = bp_df.dropna(subset=['client_ref']).copy()
        bp['_ref'] = bp['client_ref'].astype(str).str.strip().str.lower()
        bp['_ok'] = bp['status'] == 'Successful'
        bp_status = bp.groupby('_ref')['_ok'].max().astype(bool).to_dict()

    shared = set(ext_status) & set(bp_status)
    combined = {**ext_status, **bp_status}

    fnb_success = sum(1 for v in ext_status.values() if v)
    ep_success = sum(1 for v in bp_status.values() if v)
    comb_success = sum(1 for v in combined.values() if v)

    return {
        'fnb_total': len(ext_status),
        'fnb_success': fnb_success,
        'fnb_failed': len(ext_status) - fnb_success,
        'ep_total': len(bp_status),
        'ep_success': ep_success,
        'ep_failed': len(bp_status) - ep_success,
        'combined_total': len(combined),
        'combined_success': comb_success,
        'combined_failed': len(combined) - comb_success,
        'overlap': len(shared),
        'export_only': len(set(bp_status) - set(ext_status)),
        'extract_only': len(set(ext_status) - set(bp_status)),
        'conflicts': sum(1 for k in shared if ext_status[k] != bp_status[k]),
    }


def entry_metrics(entry):
    """
    FNB / ExpressPay / Combined figures for a saved stats entry.
    Entries saved before metrics_version 2 are derived the way they were originally reported.
    """
    fnb_success = int(entry.get('successful', 0))
    fnb_failed = int(entry.get('total_failed', 0))
    fnb_total = int(entry.get('total_transactions', fnb_success + fnb_failed))
    if entry.get('metrics_version', 1) >= 2:
        ep_total = int(entry['expresspay_total_transactions'])
        ep_success = int(entry['expresspay_successful'])
        ep_failed = int(entry['expresspay_failed'])
        comb_success = int(entry['combined_successful'])
        comb_failed = int(entry['combined_failed'])
    else:
        ep_success = int(entry.get('expresspay_successful', fnb_success))
        ep_failed = int(entry.get('expresspay_failures', entry.get('expresspay_failed', 0)))
        ep_total = ep_success + ep_failed
        comb_success = fnb_success
        comb_failed = fnb_failed + ep_failed
    comb_total = comb_success + comb_failed
    return {
        'fnb_total': fnb_total, 'fnb_success': fnb_success, 'fnb_failed': fnb_failed,
        'fnb_rate': _pct(fnb_failed, fnb_total),
        'ep_total': ep_total, 'ep_success': ep_success, 'ep_failed': ep_failed,
        'ep_rate': _pct(ep_failed, ep_total),
        'comb_total': comb_total, 'comb_success': comb_success, 'comb_failed': comb_failed,
        'comb_rate': _pct(comb_failed, comb_total),
    }


def save_daily_stats(
    script_dir,
    expresspay_df,
    failed_df,
    total_reversals,
    total_amount,
    totals,
):
    """Save today's processing stats to a persistent JSON log."""
    dashboard_dir = os.path.join(script_dir, 'dashboard')
    if not os.path.exists(dashboard_dir):
        os.makedirs(dashboard_dir)
    log_path = os.path.join(dashboard_dir, STATS_LOG_FILE)

    # Load existing log
    if os.path.exists(log_path):
        with open(log_path, 'r') as f:
            stats_log = json.load(f)
    else:
        stats_log = []

    today = datetime.now().strftime('%Y-%m-%d')

    # Count failure types
    failure_counts = {}
    for ftype in ['FULFILMENT_TIMEOUT', 'Third party Timeout', 'Invalid Request', 'Insufficient Funds', 'Transaction failed', 'Transaction Pending']:
        failure_counts[ftype] = int(len(failed_df[failed_df['RESULT_MSG'] == ftype]))

    retry_count = int(len(expresspay_df[expresspay_df['RESULT_MSG'] == 'RETRY_LIMIT_REACHED']))
    fnb_failure_rate = _pct(totals['fnb_failed'], totals['fnb_total'])
    expresspay_failure_rate = _pct(totals['ep_failed'], totals['ep_total'])
    combined_failure_rate = _pct(totals['combined_failed'], totals['combined_total'])

    entry = {
        'date': today,
        'month': today[:7],
        'metrics_version': 2,
        # FNB recon extract (unique, retry rows excluded)
        'total_transactions': totals['fnb_total'],
        'successful': totals['fnb_success'],
        'total_failed': totals['fnb_failed'],
        'failure_rate': fnb_failure_rate,
        'fnb_failure_rate': fnb_failure_rate,
        # ExpressPay export (unique DEBIT rows)
        'expresspay_total_transactions': totals['ep_total'],
        'expresspay_successful': totals['ep_success'],
        'expresspay_failed': totals['ep_failed'],
        'expresspay_failures': totals['ep_failed'],
        'expresspay_failure_rate': expresspay_failure_rate,
        # Combined (de-duplicated union of both files)
        'combined_total_transactions': totals['combined_total'],
        'combined_successful': totals['combined_success'],
        'combined_failed': totals['combined_failed'],
        'combined_failure_rate': combined_failure_rate,
        'overlap_transactions': totals['overlap'],
        'export_only_transactions': totals['export_only'],
        'extract_only_transactions': totals['extract_only'],
        'status_conflicts': totals['conflicts'],
        'failure_types': failure_counts,
        'retry_excluded': retry_count,
        'reversals_generated': int(total_reversals),
        'reversal_amount': round(float(total_amount), 2)
    }

    # Replace existing entry for today or append
    stats_log = [s for s in stats_log if s['date'] != today]
    stats_log.append(entry)
    stats_log.sort(key=lambda x: x['date'])

    with open(log_path, 'w') as f:
        json.dump(stats_log, f, indent=2)

    return stats_log


def build_dashboard(script_dir, stats_log):
    """Build an Excel dashboard with charts from the accumulated stats log."""
    dashboard_dir = os.path.join(script_dir, 'dashboard')
    if not os.path.exists(dashboard_dir):
        os.makedirs(dashboard_dir)
    dashboard_path = os.path.join(dashboard_dir, 'Reversal_Dashboard.xlsx')
    print(f"\nBuilding dashboard: {dashboard_path}")

    wb = Workbook()

    # ── Colour palette ──
    HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
    TITLE_FONT = Font(bold=True, size=14, color="1F4E79")
    SUBTITLE_FONT = Font(bold=True, size=11, color="1F4E79")
    THIN_BORDER = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    center = Alignment(horizontal='center', vertical='center')
    ALT_FILL = PatternFill(start_color="F2F7FB", end_color="F2F7FB", fill_type="solid")

    # ══════════════════════════════════════════════════════════
    # SHEET 1: Daily Summary Table
    # ══════════════════════════════════════════════════════════
    ws = wb.active
    ws.title = "Daily Summary"
    ws.sheet_properties.tabColor = "1F4E79"

    # Title
    ws.merge_cells('A1:U1')
    title_cell = ws.cell(row=1, column=1, value="Airtime & Bundles Reversal Dashboard")
    title_cell.font = TITLE_FONT
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    ws.merge_cells('A2:U2')
    ws.cell(row=2, column=1, value=f"Last updated: {datetime.now().strftime('%d %b %Y %H:%M')}").font = Font(italic=True, color="808080")
    ws.cell(row=2, column=1).alignment = Alignment(horizontal='center')

    ws.freeze_panes = 'A5'

    # Headers (row 4)
    headers = [
        "Date",
        "FNB Total Txns", "FNB Successful", "FNB Failed", "FNB Failure Rate %",
        "ExpressPay Total Txns", "ExpressPay Successful", "ExpressPay Failed", "ExpressPay Failure Rate %",
        "Combined Total Txns", "Combined Successful", "Combined Failed", "Combined Failure Rate %",
        "Fulfilment Timeout", "3rd Party Timeout",
        "Invalid Request", "Insufficient Funds", "Transaction Failed", "Transaction Pending", "Reversals", "Reversal Amount (GHS)"
    ]
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = center
        cell.border = THIN_BORDER

    # Data rows
    for row_idx, entry in enumerate(stats_log, 5):
        ft = entry.get('failure_types', {})
        m = entry_metrics(entry)
        try:
            display_date = datetime.strptime(entry.get('date', ''), '%Y-%m-%d')
        except Exception:
            display_date = entry.get('date', '')
        values = [
            display_date,
            m['fnb_total'],
            m['fnb_success'],
            m['fnb_failed'],
            m['fnb_rate'],
            m['ep_total'],
            m['ep_success'],
            m['ep_failed'],
            m['ep_rate'],
            m['comb_total'],
            m['comb_success'],
            m['comb_failed'],
            m['comb_rate'],
            ft.get('FULFILMENT_TIMEOUT', 0),
            ft.get('Third party Timeout', 0),
            ft.get('Invalid Request', 0),
            ft.get('Insufficient Funds', 0),
            ft.get('Transaction failed', 0),
            ft.get('Transaction Pending', 0),
            entry['reversals_generated'],
            entry['reversal_amount']
        ]
        for col_idx, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.alignment = center
            cell.border = THIN_BORDER
            if (row_idx - 5) % 2 == 1:
                cell.fill = ALT_FILL
            # Format percentage
            if col_idx in (5, 9, 13):
                cell.number_format = '0.00"%"'
            # Format currency
            if col_idx == 21:
                cell.number_format = '#,##0.00'
            if col_idx == 1 and hasattr(cell.value, 'strftime'):
                cell.number_format = 'dd mmm yyyy'

    col_widths = [14, 14, 14, 12, 16, 18, 18, 16, 20, 18, 18, 16, 18, 18, 18, 16, 18, 18, 18, 12, 22]
    for i, w in enumerate(col_widths):
        ws.column_dimensions[get_column_letter(i + 1)].width = w

    ws.auto_filter.ref = f"A4:U{4 + len(stats_log)}"

    data_end_row = 4 + len(stats_log)

    # ══════════════════════════════════════════════════════════
    # SHEET 2: Charts (matplotlib images)
    # ══════════════════════════════════════════════════════════
    ws_charts = wb.create_sheet("Charts")
    ws_charts.sheet_properties.tabColor = "2E75B6"

    ws_charts.merge_cells('A1:R1')
    ws_charts.cell(row=1, column=1, value="Reversal Trends & Breakdown").font = TITLE_FONT
    ws_charts.cell(row=1, column=1).alignment = Alignment(horizontal='center')
    ws_charts.row_dimensions[1].height = 30

    if len(stats_log) >= 1:
        latest = stats_log[-1]
        ft = latest.get('failure_types', {})

        # ── Aggregate to weekly when there are more than 7 daily entries ──
        DAILY_THRESHOLD = 7

        def _aggregate_weekly(log):
            from collections import OrderedDict
            weeks = OrderedDict()
            for entry in log:
                dt = datetime.strptime(entry['date'], '%Y-%m-%d')
                week_start = dt - timedelta(days=dt.weekday())  # Monday
                key = week_start.strftime('%m/%d')
                if key not in weeks:
                    weeks[key] = {'fnb_total': 0, 'fnb_success': 0, 'fnb_failed': 0,
                                  'ep_total': 0, 'ep_success': 0, 'ep_failed': 0,
                                  'comb_total': 0, 'comb_success': 0, 'comb_failed': 0,
                                  'reversal_amount': 0.0, 'failure_types': {}}
                w = weeks[key]
                em = entry_metrics(entry)
                for k in ('fnb_total', 'fnb_success', 'fnb_failed', 'ep_total', 'ep_success', 'ep_failed',
                          'comb_total', 'comb_success', 'comb_failed'):
                    w[k] += em[k]
                w['reversal_amount'] += entry['reversal_amount']
                for fk, fv in entry.get('failure_types', {}).items():
                    w['failure_types'][fk] = w['failure_types'].get(fk, 0) + fv
            result = []
            for label, w in weeks.items():
                result.append({
                    'label': label,
                    'successful': w['fnb_success'],
                    'total_failed': w['fnb_failed'],
                    'expresspay_successful': w['ep_success'],
                    'expresspay_failed': w['ep_failed'],
                    'fnb_failure_rate': _pct(w['fnb_failed'], w['fnb_total']),
                    'expresspay_failure_rate': _pct(w['ep_failed'], w['ep_total']),
                    'combined_failure_rate': _pct(w['comb_failed'], w['comb_total']),
                    'reversal_amount': w['reversal_amount'],
                    'failure_types': w['failure_types'],
                })
            return result

        use_weekly = len(stats_log) > DAILY_THRESHOLD
        if use_weekly:
            chart_data = _aggregate_weekly(stats_log)
            labels = [d['label'] for d in chart_data]
            period_label = 'Weekly'
        else:
            labels = [e['date'][5:] for e in stats_log]  # MM-DD
            chart_data = []
            for l, e in zip(labels, stats_log):
                em = entry_metrics(e)
                chart_data.append({
                    'label': l, 'successful': em['fnb_success'], 'total_failed': em['fnb_failed'],
                    'expresspay_successful': em['ep_success'],
                    'expresspay_failed': em['ep_failed'],
                    'fnb_failure_rate': em['fnb_rate'],
                    'expresspay_failure_rate': em['ep_rate'],
                    'combined_failure_rate': em['comb_rate'],
                    'reversal_amount': e['reversal_amount'],
                    'failure_types': e.get('failure_types', {}),
                })
            period_label = 'Daily'

        successful = [d['successful'] for d in chart_data]
        failed = [d['total_failed'] for d in chart_data]
        expresspay_successful = [d.get('expresspay_successful', 0) for d in chart_data]
        expresspay_failed = [d.get('expresspay_failed', 0) for d in chart_data]
        fail_rates = [d.get('combined_failure_rate', 0) for d in chart_data]
        rev_amounts = [d['reversal_amount'] for d in chart_data]

        MAX_TICKS = 8  # never show more than 8 x-axis labels
        import math as _math
        n_pts = len(labels)
        tick_step = max(1, _math.ceil(n_pts / MAX_TICKS))
        tick_positions = list(range(0, n_pts, tick_step))
        tick_labels = [labels[i] for i in tick_positions]

        def _set_xticks(ax):
            ax.set_xticks(tick_positions)
            ax.set_xticklabels(tick_labels, rotation=40, ha='right', fontsize=9)

        fig_w = max(7, min(12, n_pts * 0.6))

        # Professional style settings
        plt.rcParams.update({
            'font.family': 'Segoe UI',
            'font.size': 10,
            'axes.spines.top': False,
            'axes.spines.right': False,
            'axes.grid': True,
            'grid.alpha': 0.25,
            'grid.linestyle': '--',
            'figure.facecolor': 'white',
            'axes.facecolor': '#FAFBFC',
        })

        BLUE = '#2E75B6'
        RED = '#E74C3C'
        ORANGE = '#E67E22'
        GREEN = '#27AE60'
        PURPLE = '#8E44AD'
        GOLD = '#F39C12'

        chart_paths = []
        xr = list(range(n_pts))

        # ── Chart 1: Transaction Volume — single stacked bar per period ──
        FT_KEYS   = ['FULFILMENT_TIMEOUT', 'Third party Timeout', 'Invalid Request', 'Insufficient Funds', 'Transaction failed', 'Transaction Pending']
        FT_LABELS = ['Fulfilment T/O', '3rd Party T/O', 'Invalid Req', 'Insuff. Funds', 'Txn Failed', 'Txn Pending']
        FT_COLORS = [RED, ORANGE, GOLD, PURPLE, '#C0392B', '#1ABC9C']

        fig, ax = plt.subplots(figsize=(fig_w, 4.5))
        ax.bar(xr, successful, label='Successful', color=BLUE, edgecolor='white', linewidth=0.4)
        bottoms = list(successful)
        for fk, fl, fc in zip(FT_KEYS, FT_LABELS, FT_COLORS):
            counts = [d.get('failure_types', {}).get(fk, 0) for d in chart_data]
            if any(v > 0 for v in counts):
                ax.bar(xr, counts, bottom=bottoms, label=fl, color=fc, edgecolor='white', linewidth=0.4)
                bottoms = [b + c for b, c in zip(bottoms, counts)]
        _set_xticks(ax)
        ax.set_title(f'{period_label} FNB Transaction Volume', fontsize=13, fontweight='bold', color='#1F4E79', pad=12)
        ax.set_ylabel('Count')
        ax.yaxis.set_major_locator(mticker.MaxNLocator(integer=True))
        ax.legend(frameon=False, loc='upper right', fontsize=8, ncol=2)
        fig.tight_layout()
        p1 = os.path.join(script_dir, '_chart_volume.png')
        fig.savefig(p1, dpi=150, bbox_inches='tight')
        plt.close(fig)
        chart_paths.append(p1)

        # ── Chart 2: Failure Rate Trend ──
        fig, ax = plt.subplots(figsize=(fig_w, 4.5))
        ax.plot(xr, fail_rates, color=ORANGE, linewidth=2.5,
                marker='o' if n_pts <= 12 else None,
                markersize=6, markerfacecolor='white', markeredgewidth=2,
                markeredgecolor=ORANGE)
        ax.fill_between(xr, fail_rates, alpha=0.08, color=ORANGE)
        # Annotate only the last value
        ax.annotate(f'{fail_rates[-1]:.1f}%', (xr[-1], fail_rates[-1]),
                    textcoords='offset points', xytext=(6, 0), fontsize=9,
                    fontweight='bold', color=ORANGE, va='center')
        _set_xticks(ax)
        ax.set_title(f'{period_label} Combined Failure Rate Trend', fontsize=13, fontweight='bold', color='#1F4E79', pad=12)
        ax.set_ylabel('Failure Rate (%)')
        ax.set_ylim(0, max(fail_rates) * 1.4 if fail_rates else 100)
        fig.tight_layout()
        p2 = os.path.join(script_dir, '_chart_failrate.png')
        fig.savefig(p2, dpi=150, bbox_inches='tight')
        plt.close(fig)
        chart_paths.append(p2)

        # ── Chart 3: Failure Type Breakdown (Donut) — always today's data ──
        fig, ax = plt.subplots(figsize=(7, 4))
        pie_labels = list(ft.keys())
        pie_values = list(ft.values())
        colours = [BLUE, RED, GOLD, GREEN, PURPLE, '#C0392B']
        valid_items = []
        for l, v, c in zip(pie_labels, pie_values, colours):
            try:
                val = float(v)
            except (TypeError, ValueError):
                continue
            if _math.isfinite(val) and val > 0:
                valid_items.append((l, val, c))

        if valid_items:
            nl, nv, nc = zip(*valid_items)
            total_failures = sum(nv)
            wedges, texts, autotexts = ax.pie(
                nv, labels=nl, colors=nc, autopct='%1.1f%%',
                startangle=90, pctdistance=0.75, wedgeprops=dict(width=0.45, edgecolor='white', linewidth=2),
                textprops={'fontsize': 9}
            )
            for at in autotexts:
                at.set_fontweight('bold')
                at.set_fontsize(9)
            ax.text(0, 0, f'{int(total_failures):,}\nTotal', ha='center', va='center', fontsize=14, fontweight='bold', color='#1F4E79')
        else:
            ax.axis('off')
            ax.text(0.5, 0.5, 'No failed transactions\nfor selected date',
                    transform=ax.transAxes, ha='center', va='center',
                    fontsize=12, fontweight='bold', color='#1F4E79')
        ax.set_title(f'Failure Type Breakdown — {latest["date"]}', fontsize=13, fontweight='bold', color='#1F4E79', pad=12)
        fig.tight_layout()
        p3 = os.path.join(script_dir, '_chart_failtype.png')
        fig.savefig(p3, dpi=150, bbox_inches='tight')
        plt.close(fig)
        chart_paths.append(p3)

        # ── Chart 4: Reversal Amount ──
        fig, ax = plt.subplots(figsize=(fig_w, 4.5))
        ax.bar(xr, rev_amounts, color=GREEN, edgecolor='white', linewidth=0.4, width=0.7)
        # Annotate only the last bar
        last_val = rev_amounts[-1]
        ax.text(xr[-1], last_val + max(rev_amounts) * 0.02,
                f'GHS {last_val:,.0f}', ha='center', va='bottom', fontsize=8, fontweight='bold', color=GREEN)
        _set_xticks(ax)
        ax.set_title(f'{period_label} Reversal Amount', fontsize=13, fontweight='bold', color='#1F4E79', pad=12)
        ax.set_ylabel('Amount (GHS)')
        ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f'{x:,.0f}'))
        fig.tight_layout()
        p4 = os.path.join(script_dir, '_chart_revamount.png')
        fig.savefig(p4, dpi=150, bbox_inches='tight')
        plt.close(fig)
        chart_paths.append(p4)

        # Embed images into Charts sheet in a 2x2 grid with proper spacing
        img1 = XlImage(chart_paths[0])
        img1.width = 620
        img1.height = 400
        img1.anchor = 'A3'
        ws_charts.add_image(img1)

        img2 = XlImage(chart_paths[1])
        img2.width = 620
        img2.height = 400
        img2.anchor = 'J3'
        ws_charts.add_image(img2)

        img3 = XlImage(chart_paths[2])
        img3.width = 620
        img3.height = 400
        img3.anchor = 'A28'
        ws_charts.add_image(img3)

        img4 = XlImage(chart_paths[3])
        img4.width = 620
        img4.height = 400
        img4.anchor = 'J28'
        ws_charts.add_image(img4)

    # ══════════════════════════════════════════════════════════
    # SHEET 3: Today's Snapshot (KPI cards as styled cells)
    # ══════════════════════════════════════════════════════════
    ws_snap = wb.create_sheet("Today's Snapshot")
    ws_snap.sheet_properties.tabColor = "27AE60"

    latest = stats_log[-1]
    ft = latest.get('failure_types', {})
    lm = entry_metrics(latest)

    ws_snap.merge_cells('A1:H1')
    ws_snap.cell(row=1, column=1, value=f"Snapshot — {latest['date']}").font = TITLE_FONT
    ws_snap.cell(row=1, column=1).alignment = Alignment(horizontal='center')
    ws_snap.row_dimensions[1].height = 30

    kpi_cards = [
        ("FNB Total Txns", lm['fnb_total'], "1F4E79"),
        ("FNB Successful", lm['fnb_success'], "27AE60"),
        ("FNB Failed", lm['fnb_failed'], "E74C3C"),
        ("ExpressPay Total Txns", lm['ep_total'], "2E86C1"),
        ("ExpressPay Successful", lm['ep_success'], "27AE60"),
        ("ExpressPay Failed", lm['ep_failed'], "C0392B"),
        ("Combined Total Txns", lm['comb_total'], "7D3C98"),
        ("Combined Successful", lm['comb_success'], "27AE60"),
        ("Combined Failed", lm['comb_failed'], "C0392B"),
        ("FNB Failure Rate", f"{lm['fnb_rate']}%", "E67E22"),
        ("ExpressPay Failure Rate", f"{lm['ep_rate']}%", "AF601A"),
        ("Combined Failure Rate", f"{lm['comb_rate']}%", "7D3C98"),
        ("Reversals Generated", latest['reversals_generated'], "2E75B6"),
        ("Reversal Amount", f"GHS {latest['reversal_amount']:,.2f}", "8E44AD"),
        ("Fulfilment Timeout", ft.get('FULFILMENT_TIMEOUT', 0), "3498DB"),
        ("3rd Party Timeout", ft.get('Third party Timeout', 0), "E74C3C"),
        ("Invalid Request", ft.get('Invalid Request', 0), "F39C12"),
        ("Insufficient Funds", ft.get('Insufficient Funds', 0), "E74C3C"),
        ("Transaction Failed", ft.get('Transaction failed', 0), "C0392B"),
        ("Transaction Pending", ft.get('Transaction Pending', 0), "1ABC9C"),
    ]

    for i, (label, value, colour) in enumerate(kpi_cards):
        col = (i % 3) * 3 + 1
        row = 3 + (i // 3) * 3

        # Label cell
        label_cell = ws_snap.cell(row=row, column=col, value=label)
        label_cell.font = Font(bold=True, size=10, color="FFFFFF")
        label_cell.fill = PatternFill(start_color=colour, end_color=colour, fill_type="solid")
        label_cell.alignment = center
        ws_snap.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)

        # Value cell
        value_cell = ws_snap.cell(row=row + 1, column=col, value=value)
        value_cell.font = Font(bold=True, size=16, color=colour)
        value_cell.alignment = center
        ws_snap.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)

    for i in range(1, 10):
        ws_snap.column_dimensions[get_column_letter(i)].width = 16

    try:
        wb.save(dashboard_path)
        print(f"  Dashboard saved with {len(stats_log)} day(s) of data")
    except PermissionError:
        print(f"\n  WARNING: Could not save dashboard — the file is open in Excel.")
        print(f"  Please close '{os.path.basename(dashboard_path)}' and run the script again.")

    # Clean up temporary chart images
    for tmp in ['_chart_volume.png', '_chart_failrate.png', '_chart_failtype.png', '_chart_revamount.png']:
        tmp_path = os.path.join(script_dir, tmp)
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


def build_monthly_report(script_dir, stats_log, reference_date=None):
    """Build the previous month's combined FNB and ExpressPay report from saved daily stats."""
    if reference_date is None:
        reference_date = datetime.now()

    report_month_end = reference_date.replace(day=1) - timedelta(days=1)
    report_month_key = report_month_end.strftime('%Y-%m')
    report_label = report_month_end.strftime('%B %Y')

    month_entries = [entry for entry in stats_log if entry.get('date', '').startswith(report_month_key)]
    month_entries.sort(key=lambda x: x['date'])

    if not month_entries:
        print(f"\nNo dashboard stats found for {report_label} — skipping monthly report.")
        return None

    dashboard_dir = os.path.join(script_dir, 'dashboard')
    if not os.path.exists(dashboard_dir):
        os.makedirs(dashboard_dir)

    report_path = os.path.join(dashboard_dir, f"Monthly_Report_{report_month_end.strftime('%Y_%m')}.xlsx")
    print(f"\nBuilding monthly report: {report_path}")

    wb = Workbook()
    ws = wb.active
    ws.title = report_month_end.strftime('%b %Y')

    HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
    TITLE_FONT = Font(bold=True, size=14, color="1F4E79")
    THIN_BORDER = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    center = Alignment(horizontal='center', vertical='center')
    ALT_FILL = PatternFill(start_color="F2F7FB", end_color="F2F7FB", fill_type="solid")

    ws.merge_cells('A1:Q1')
    title_cell = ws.cell(row=1, column=1, value=f"Monthly Combined Report — {report_label}")
    title_cell.font = TITLE_FONT
    title_cell.alignment = center

    ws.merge_cells('A2:Q2')
    subtitle_cell = ws.cell(
        row=2,
        column=1,
        value="FNB figures come from the recon extract (retry rows excluded); ExpressPay figures come from the export (unique DEBIT rows); combined figures are the de-duplicated union of both files."
    )
    subtitle_cell.font = Font(italic=True, color="808080")
    subtitle_cell.alignment = center

    ws.freeze_panes = 'A5'

    headers = [
        "Date",
        "FNB Total",
        "FNB Successful",
        "FNB Failed",
        "FNB Failure Rate %",
        "ExpressPay Total",
        "ExpressPay Successful",
        "ExpressPay Failed",
        "ExpressPay Failure Rate %",
        "Combined Total",
        "Combined Successful",
        "Combined Failed",
        "Combined Failure Rate %",
        "Reversals",
        "Reversal Amount (GHS)",
    ]
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = center
        cell.border = THIN_BORDER

    for row_idx, entry in enumerate(month_entries, 5):
        m = entry_metrics(entry)

        values = [
            entry['date'],
            m['fnb_total'],
            m['fnb_success'],
            m['fnb_failed'],
            m['fnb_rate'],
            m['ep_total'],
            m['ep_success'],
            m['ep_failed'],
            m['ep_rate'],
            m['comb_total'],
            m['comb_success'],
            m['comb_failed'],
            m['comb_rate'],
            int(entry.get('reversals_generated', 0)),
            float(entry.get('reversal_amount', 0)),
        ]

        for col_idx, value in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = center
            cell.border = THIN_BORDER
            if (row_idx - 5) % 2 == 1:
                cell.fill = ALT_FILL
            if col_idx in (5, 9, 13):
                cell.number_format = '0.00"%"'
            if col_idx == 15:
                cell.number_format = '#,##0.00'

    total_row = 5 + len(month_entries)
    metric_rows = [entry_metrics(e) for e in month_entries]
    sums = {k: sum(r[k] for r in metric_rows) for k in (
        'fnb_total', 'fnb_success', 'fnb_failed', 'ep_total', 'ep_success', 'ep_failed',
        'comb_total', 'comb_success', 'comb_failed')}
    reversals_total = sum(int(e.get('reversals_generated', 0)) for e in month_entries)
    reversal_amount_total = sum(float(e.get('reversal_amount', 0)) for e in month_entries)

    total_values = [
        "TOTAL",
        sums['fnb_total'],
        sums['fnb_success'],
        sums['fnb_failed'],
        _pct(sums['fnb_failed'], sums['fnb_total']),
        sums['ep_total'],
        sums['ep_success'],
        sums['ep_failed'],
        _pct(sums['ep_failed'], sums['ep_total']),
        sums['comb_total'],
        sums['comb_success'],
        sums['comb_failed'],
        _pct(sums['comb_failed'], sums['comb_total']),
        reversals_total,
        reversal_amount_total,
    ]
    for col_idx, value in enumerate(total_values, 1):
        cell = ws.cell(row=total_row, column=col_idx, value=value)
        cell.font = Font(bold=True)
        cell.alignment = center
        cell.border = THIN_BORDER
        cell.fill = PatternFill(start_color="EAF2F8", end_color="EAF2F8", fill_type="solid")
        if col_idx in (5, 9, 13):
            cell.number_format = '0.00"%"'
        if col_idx == 15:
            cell.number_format = '#,##0.00'

    for col, width in {
        'A': 14,
        'B': 14,
        'C': 16,
        'D': 12,
        'E': 16,
        'F': 18,
        'G': 20,
        'H': 16,
        'I': 20,
        'J': 16,
        'K': 18,
        'L': 16,
        'M': 18,
        'N': 12,
        'O': 20,
    }.items():
        ws.column_dimensions[col].width = width

    ws.auto_filter.ref = f"A4:O{total_row}"

    wb.save(report_path)
    print(f"  Monthly report saved with {len(month_entries)} day(s) of data")
    return report_path


def main():
    """Main function to run the reversal processor."""
    print("=" * 60)
    print("AIRTIME & BUNDLES REVERSAL PROCESSOR")
    print("=" * 60)
    print(f"Run Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print()

    # Get the script directory
    script_dir = os.path.dirname(os.path.abspath(__file__))

    # Find input files
    input_dir = os.path.join(script_dir, 'input')
    if not os.path.exists(input_dir):
        os.makedirs(input_dir)
    expresspay_files = [f for f in os.listdir(input_dir)
                        if 'EXPRESSPAY_EXTRACT' in f and f.endswith('.csv')]
    pay_pen_files = [f for f in os.listdir(input_dir)
                     if 'PAY_PEN_PROCESS' in f and f.endswith('.csv')]
    bp_export_files = [f for f in os.listdir(input_dir)
                       if f.startswith('bp-export') and f.endswith('.csv')]

    if not expresspay_files:
        print("ERROR: No ExpressPay Extract file found!")
        print("Place a CSV with 'EXPRESSPAY_EXTRACT' in the name in the input/ folder.")
        return

    if not pay_pen_files:
        print("ERROR: No PAY_PEN_PROCESS file found!")
        print("Place a CSV with 'PAY_PEN_PROCESS' in the name in the input/ folder.")
        return

    # Sort ExpressPay files by date (oldest first)
    expresspay_files = sort_expresspay_files_by_date(expresspay_files)
    pay_pen_file = os.path.join(input_dir, sorted(pay_pen_files)[-1])

    print(f"Found {len(expresspay_files)} ExpressPay extract file(s) — processing in date order:")
    for f in expresspay_files:
        print(f"  • {f}")
    if bp_export_files:
        print(f"\nExpressPay file(s): {len(bp_export_files)}")
        for f in bp_export_files:
            print(f"  • {f}")
    else:
        print("\nNo ExpressPay file found — skipping vendor-side failure check.")
    print(f"\nPAY_PEN file: {os.path.basename(pay_pen_file)}")

    # Load PAY_PEN once (shared across all extracts)
    pay_pen_df = load_pay_pen_process(pay_pen_file)

    # Process each extract file in date order and collect all matched transactions
    all_matched = []
    for filename in expresspay_files:
        filepath = os.path.join(input_dir, filename)
        expresspay_df = load_expresspay_extract(filepath)

        matched_df = process_single_extract(filepath, pay_pen_df, expresspay_df=expresspay_df)
        if not matched_df.empty:
            all_matched.append(matched_df)

    if not all_matched:
        print("\nNo reversals to generate from extract files.")
        combined_df = pd.DataFrame()
    else:
        combined_df = pd.concat(all_matched, ignore_index=True)

    # ── Process BP Export files (vendor-side failures) ──
    bp_matched_df = pd.DataFrame()
    bp_all_frames = []
    if bp_export_files:
        # Collect trace IDs already flagged from extract failures to avoid duplicates
        extract_trace_ids = set()
        if not combined_df.empty:
            extract_trace_ids = set(combined_df['TRACE_ID'].astype(str).str.strip())

        all_bp_matched = []
        for bp_file in bp_export_files:
            bp_path = os.path.join(input_dir, bp_file)
            print(f"\n{'─' * 60}")
            print(f"Processing ExpressPay: {bp_file}")
            print(f"{'─' * 60}")
            bp_df = load_bp_export(bp_path)
            bp_all_frames.append(bp_df)
            bp_failed = filter_bp_export_failures(bp_df, existing_trace_ids=extract_trace_ids)

            if not bp_failed.empty:
                bp_matched = match_bp_export_transactions(bp_failed, pay_pen_df)
                if not bp_matched.empty:
                    all_bp_matched.append(bp_matched)
                    # Add these trace IDs to prevent duplicates across multiple bp-export files
                    extract_trace_ids.update(bp_matched['client_ref'].astype(str).str.strip())

        if all_bp_matched:
            bp_matched_df = pd.concat(all_bp_matched, ignore_index=True)

    # Check if we have anything to reverse at all
    if combined_df.empty and bp_matched_df.empty:
        print("\nNo reversals to generate from any source!")
        return

    # Generate single output file with today's date
    output_dir = os.path.join(script_dir, 'output')
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    today = datetime.now().strftime('%d%m%Y')
    output_file = os.path.join(output_dir, f'AirtimeBundles_reversal_{today}.xlsx')

    # If no extract failures but bp-export failures exist, create with empty extract df
    if combined_df.empty:
        combined_df = pd.DataFrame(columns=['Amount', 'Acc Num1', 'Account1 Name', 'TXN_DATE', 'TRACE_ID'])

    total_reversals = create_reversal_file(combined_df, output_file, bp_matched_df=bp_matched_df)

    # Calculate total amount
    total_amount = 0
    if not combined_df.empty and 'Amount' in combined_df.columns and len(combined_df) > 0:
        if combined_df['Amount'].dtype == 'object':
            total_amount += combined_df['Amount'].str.replace(',', '').astype(float).sum()
        else:
            total_amount += combined_df['Amount'].astype(float).sum()
    if not bp_matched_df.empty and 'Amount' in bp_matched_df.columns:
        if bp_matched_df['Amount'].dtype == 'object':
            total_amount += bp_matched_df['Amount'].str.replace(',', '').astype(float).sum()
        else:
            total_amount += bp_matched_df['Amount'].astype(float).sum()

    # Count ExpressPay failures for stats
    bp_export_failures = len(bp_matched_df) if not bp_matched_df.empty else 0

    # Combine all ExpressPay data for stats
    all_expresspay = []
    for filename in expresspay_files:
        filepath = os.path.join(input_dir, filename)
        all_expresspay.append(pd.read_csv(filepath))
    combined_expresspay = pd.concat(all_expresspay, ignore_index=True)

    # Rebuild combined failed for stats (unique truly-failed across all files)
    combined_failed = filter_failed_transactions(combined_expresspay)

    # Unique transaction totals: FNB extract, ExpressPay export and the de-duplicated combined view
    bp_all_df = pd.concat(bp_all_frames, ignore_index=True) if bp_all_frames else pd.DataFrame()
    totals = compute_transaction_totals(combined_expresspay, bp_all_df)

    # Save stats and build dashboard
    stats_log = save_daily_stats(
        script_dir,
        combined_expresspay,
        combined_failed,
        total_reversals,
        total_amount,
        totals,
    )
    build_dashboard(script_dir, stats_log)

    if datetime.now().day == 1:
        build_monthly_report(script_dir, stats_log)

    # Print summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Files processed:                  {len(expresspay_files)} extract + {len(bp_export_files)} ExpressPay")
    print(f"FNB extract (unique):             {totals['fnb_total']} total | {totals['fnb_success']} successful | {totals['fnb_failed']} failed ({_pct(totals['fnb_failed'], totals['fnb_total'])}%)")
    print(f"ExpressPay export (unique):       {totals['ep_total']} total | {totals['ep_success']} successful | {totals['ep_failed']} failed ({_pct(totals['ep_failed'], totals['ep_total'])}%)")
    print(f"Combined (unique union):          {totals['combined_total']} total | {totals['combined_success']} successful | {totals['combined_failed']} failed ({_pct(totals['combined_failed'], totals['combined_total'])}%)")
    print(f"  In both files: {totals['overlap']} | export only: {totals['export_only']} | extract only: {totals['extract_only']} | status conflicts: {totals['conflicts']}")
    print(f"Extract reversals:                {total_reversals - bp_export_failures}")
    print(f"ExpressPay reversals:             {bp_export_failures}")
    print(f"Total reversals generated:        {total_reversals}")
    print(f"Total reversal amount:            GHS {total_amount:,.2f}")
    print(f"Output file: {output_file}")
    print("=" * 60)


if __name__ == "__main__":
    main()
