from flask import Blueprint, render_template, request, session, redirect, url_for, jsonify, send_file
import pandas as pd
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


admin_bp = Blueprint('admin_bp', __name__, template_folder='templates')


@admin_bp.route('/admin/login', methods=['GET', 'POST'])
def admin_login():
    if request.method == 'POST':
        data = request.get_json() if request.is_json else request.form
        username = data.get('username', '').strip()
        password = data.get('password', '').strip()

        if username == "admin" and password == "thrift@admin2026":
            session['admin_logged_in'] = True
            session['admin_user'] = username
            return jsonify({"status": "success", "message": "అడ్మిన్ లాగిన్ విజయవంతమైంది!"})
        return jsonify({"status": "error", "message": "తప్పు యూజర్‌నేమ్ లేదా పాస్‌వర్డ్!"})

    return render_template('admin_login.html')


@admin_bp.route('/admin/logout', methods=['POST'])
def admin_logout():
    session.pop('admin_logged_in', None)
    session.pop('admin_user', None)
    return jsonify({"status": "success", "message": "లాగౌట్ అయ్యారు."})


def _build_dashboard_data(df_master_all: pd.DataFrame, df_trans: pd.DataFrame):
    if 'BANK SENT' in df_master_all.columns:
        not_sent_mask = df_master_all['BANK SENT'].astype(str).str.strip().str.upper() == 'NOT SENT'
        df_not_sent = df_master_all[not_sent_mask].copy()
        df_master = df_master_all[~not_sent_mask].copy()
    else:
        df_not_sent = pd.DataFrame()
        df_master = df_master_all.copy()

    not_sent_list = []
    not_sent_banks_set = set()
    if not df_not_sent.empty:
        for _, r in df_not_sent.iterrows():
            bank_val = str(r.get('FILE NAME') or r.get('Bank Name') or 'Other').strip() or 'Other'
            not_sent_banks_set.add(bank_val)
            not_sent_list.append({
                "sno": str(r.get('SNO') or '').strip(),
                "bank_sno": str(r.get('BANK_SNO') or r.get('BANK SNO') or '').strip(),
                "name": str(r.get('Name Of Benificiary') or r.get('Name Of Beneficiary') or '').strip(),
                "cf_name": str(r.get('NAME OF CF') or r.get('Name Of CF') or 'Unknown CF').strip(),
                "bank_name": bank_val,
                "acc_no": str(r.get('Bank Account Number') or '').strip().lstrip("'"),
                "rd1": str(r.get('RD 1') or '').strip(),
                "remarks": str(r.get('BANK_REMARKS') or r.get('BANK REMARKS') or '').strip(),
                "bank_sent": str(r.get('BANK SENT') or 'NOT SENT').strip()
            })

    not_sent_count = len(not_sent_list)
    not_sent_banks = sorted(not_sent_banks_set)

    empty_payload = {
        "df_master": pd.DataFrame(),
        "df_not_sent": df_not_sent,
        "df_merged": pd.DataFrame(),
        "total": 0,
        "completed": 0,
        "pending": 0,
        "total_govt_share": 0.0,
        "batch_summary": {},
        "bank_summary": {},
        "batch_wise_matrix": {},
        "cf_bank_matrix": {},
        "completed_batches_count": 0,
        "total_batches_count": 0,
        "not_sent_count": not_sent_count,
        "not_sent_list": not_sent_list,
        "not_sent_banks": not_sent_banks,
        "batch_df": pd.DataFrame(),
        "bank_df": pd.DataFrame(),
        "batch_bank_df": pd.DataFrame(),
        "cf_bank_batch_df": pd.DataFrame(),
    }

    if df_master.empty:
        return empty_payload

    bank_col = 'FILE NAME' if 'FILE NAME' in df_master.columns else (
        'File Name' if 'File Name' in df_master.columns else df_master.columns[min(36, len(df_master.columns) - 1)]
    )
    cf_col = 'NAME OF CF' if 'NAME OF CF' in df_master.columns else (
        'Name Of CF' if 'Name Of CF' in df_master.columns else df_master.columns[min(34, len(df_master.columns) - 1)]
    )
    rd_col = 'RD 1' if 'RD 1' in df_master.columns else None

    df_master['Bank_Name'] = df_master[bank_col].astype(str).str.strip().replace('', 'Other')
    df_master['CF_Name'] = df_master[cf_col].astype(str).str.strip().replace('', 'Unknown CF')
    df_master['RD_Account'] = df_master[rd_col].astype(str).str.strip() if rd_col else ''

    t_rd_col = 'RD ACCOUNT_1 (Beneficiary Contribution)' if 'RD ACCOUNT_1 (Beneficiary Contribution)' in df_trans.columns else None
    t_batch_col = 'BATCH_NUMBER' if 'BATCH_NUMBER' in df_trans.columns else (
        'BATCH NO' if 'BATCH NO' in df_trans.columns else ('Batch' if 'Batch' in df_trans.columns else None)
    )

    if not df_trans.empty and t_rd_col:
        df_trans = df_trans.copy()
        df_trans['RD_Account'] = df_trans[t_rd_col].astype(str).str.strip()
        df_trans['Batch_No'] = df_trans[t_batch_col].astype(str).str.strip() if t_batch_col else '0'
        df_trans['Govt_Share'] = pd.to_numeric(df_trans.get('Govt_Share', 0), errors='coerce').fillna(0)

        completed_trans = df_trans[df_trans['Govt_Share'] > 0].groupby(
            ['RD_Account', 'Batch_No'], as_index=False
        ).agg(Govt_Share_Amt=('Govt_Share', 'sum'))
        completed_trans['Is_Completed'] = True

        df_merged = pd.merge(df_master, completed_trans, on=['RD_Account'], how='left')
        df_merged['Batch_No'] = df_merged['Batch_No'].fillna('0')
        df_merged['Govt_Share_Amt'] = df_merged['Govt_Share_Amt'].fillna(0)
    else:
        df_merged = df_master.copy()
        df_merged['Is_Completed'] = False
        df_merged['Batch_No'] = '0'
        df_merged['Govt_Share_Amt'] = 0

    df_merged['Is_Completed'] = df_merged['Is_Completed'].fillna(False)
    df_merged['Batch_No'] = df_merged['Batch_No'].astype(str).str.replace('.0', '', regex=False).replace('', '0')
    df_merged['Status_Val'] = df_merged['Is_Completed'].astype(int)

    total_beneficiaries = len(df_merged)
    total_completed_all = int(df_merged['Status_Val'].sum())
    total_pending_all = total_beneficiaries - total_completed_all
    total_govt_share_all = float(df_merged['Govt_Share_Amt'].sum())

    batch_df = df_merged.groupby('Batch_No').agg(
        total=('RD_Account', 'count'),
        completed=('Status_Val', 'sum'),
        govt_share=('Govt_Share_Amt', 'sum')
    ).reset_index()
    batch_df['pending'] = batch_df['total'] - batch_df['completed']

    batch_summary = {
        str(row['Batch_No']): {
            "total": int(row['total']),
            "completed": int(row['completed']),
            "pending": int(row['pending']),
            "govt_share": float(row['govt_share'])
        }
        for _, row in batch_df.iterrows()
    }

    bank_df = df_merged.groupby('Bank_Name').agg(
        total=('RD_Account', 'count'),
        completed=('Status_Val', 'sum'),
        govt_share=('Govt_Share_Amt', 'sum')
    ).reset_index()
    bank_df['pending'] = bank_df['total'] - bank_df['completed']

    bank_summary = {
        str(row['Bank_Name']): {
            "total": int(row['total']),
            "completed": int(row['completed']),
            "pending": int(row['pending']),
            "govt_share": float(row['govt_share'])
        }
        for _, row in bank_df.iterrows()
    }

    batch_bank_df = df_merged.groupby(['Batch_No', 'Bank_Name']).agg(
        total=('RD_Account', 'count'),
        completed=('Status_Val', 'sum'),
        govt_share=('Govt_Share_Amt', 'sum')
    ).reset_index()
    batch_bank_df['pending'] = batch_bank_df['total'] - batch_bank_df['completed']

    batch_wise_matrix = {}
    for batch_no, group in batch_bank_df.groupby('Batch_No'):
        batch_wise_matrix[str(batch_no)] = {
            'banks': group.to_dict(orient='records'),
            'sub_total': {
                'total': int(group['total'].sum()),
                'completed': int(group['completed'].sum()),
                'pending': int(group['pending'].sum()),
                'govt_share': float(group['govt_share'].sum())
            }
        }

    completed_batches_count = sum(
        1 for _, stats in batch_summary.items() if stats["pending"] == 0 and stats["total"] > 0
    )
    total_batches_count = len(batch_summary)

    cf_bank_batch_df = df_merged.groupby(['CF_Name', 'Bank_Name', 'Batch_No']).agg(
        total=('RD_Account', 'count'),
        completed=('Status_Val', 'sum'),
        govt_share=('Govt_Share_Amt', 'sum')
    ).reset_index()
    cf_bank_batch_df['pending'] = cf_bank_batch_df['total'] - cf_bank_batch_df['completed']

    cf_bank_matrix = {}
    for cf_name, group in cf_bank_batch_df.groupby('CF_Name'):
        cf_bank_matrix[str(cf_name)] = {
            'rows': group.to_dict(orient='records'),
            'sub_total': {
                'total': int(group['total'].sum()),
                'completed': int(group['completed'].sum()),
                'pending': int(group['pending'].sum()),
                'govt_share': float(group['govt_share'].sum())
            }
        }

    return {
        "df_master": df_master,
        "df_not_sent": df_not_sent,
        "df_merged": df_merged,
        "total": total_beneficiaries,
        "completed": total_completed_all,
        "pending": total_pending_all,
        "total_govt_share": total_govt_share_all,
        "batch_summary": batch_summary,
        "bank_summary": bank_summary,
        "batch_wise_matrix": batch_wise_matrix,
        "cf_bank_matrix": cf_bank_matrix,
        "completed_batches_count": completed_batches_count,
        "total_batches_count": total_batches_count,
        "not_sent_count": not_sent_count,
        "not_sent_list": not_sent_list,
        "not_sent_banks": not_sent_banks,
        "batch_df": batch_df,
        "bank_df": bank_df,
        "batch_bank_df": batch_bank_df,
        "cf_bank_batch_df": cf_bank_batch_df,
    }


@admin_bp.route('/admin/dashboard')
def admin_dashboard():
    from app import get_sheets_client, SPREADSHEET_NAME
    if not session.get('admin_logged_in'):
        return redirect(url_for('admin_bp.admin_login'))

    try:
        client = get_sheets_client()
        spreadsheet = client.open(SPREADSHEET_NAME)

        master_sheet = spreadsheet.worksheet("NEW THRIFT DATA")
        trans_sheet = spreadsheet.worksheet("Transactions_Year1")

        df_master_all = pd.DataFrame(master_sheet.get_all_records())
        df_trans = pd.DataFrame(trans_sheet.get_all_records())

        if df_master_all.empty:
            return render_template(
                'admin_dashboard.html',
                total=0, completed=0, pending=0, total_govt_share=0,
                batch_summary={}, bank_summary={}, batch_wise_matrix={},
                cf_bank_matrix={}, completed_batches_count=0, total_batches_count=0,
                not_sent_count=0, not_sent_list=[], not_sent_banks=[]
            )

        data = _build_dashboard_data(df_master_all, df_trans)
        return render_template(
            'admin_dashboard.html',
            total=data["total"],
            completed=data["completed"],
            pending=data["pending"],
            total_govt_share=data["total_govt_share"],
            batch_summary=data["batch_summary"],
            bank_summary=data["bank_summary"],
            batch_wise_matrix=data["batch_wise_matrix"],
            cf_bank_matrix=data["cf_bank_matrix"],
            completed_batches_count=data["completed_batches_count"],
            total_batches_count=data["total_batches_count"],
            not_sent_count=data["not_sent_count"],
            not_sent_list=data["not_sent_list"],
            not_sent_banks=data["not_sent_banks"]
        )

    except Exception as e:
        print(f"Admin Dashboard Error with Pandas: {repr(e)}")
        return f"లోపం సంభవించింది: {str(e)}"


@admin_bp.route('/admin/export_excel')
def export_admin_excel():
    if not session.get('admin_logged_in'):
        return redirect(url_for('admin_bp.admin_login'))

    try:
        from app import get_sheets_client, SPREADSHEET_NAME
        client = get_sheets_client()
        spreadsheet = client.open(SPREADSHEET_NAME)

        master_sheet = spreadsheet.worksheet("NEW THRIFT DATA")
        trans_sheet = spreadsheet.worksheet("Transactions_Year1")

        df_master_all = pd.DataFrame(master_sheet.get_all_records())
        df_trans = pd.DataFrame(trans_sheet.get_all_records())

        if df_master_all.empty:
            return "డేటా అందుబాటులో లేదు."

        data = _build_dashboard_data(df_master_all, df_trans)
        if data["df_master"].empty:
            return "బ్యాంకుకు పంపిన డేటా అందుబాటులో లేదు."

        batch_df = data["batch_df"]
        bank_df = data["bank_df"]
        batch_bank_df = data["batch_bank_df"]
        cf_bank_batch_df = data["cf_bank_batch_df"]
        df_not_sent = data["df_not_sent"]

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Thrift Summary"
        ws.views.sheetView[0].showGridLines = True

        f_title = Font(name="Calibri", size=15, bold=True, color="1F4E79")
        f_sec = Font(name="Calibri", size=12, bold=True, color="1F4E79")
        f_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        f_bold = Font(name="Calibri", size=11, bold=True)
        fill_navy = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        fill_orange = PatternFill(start_color="D97706", end_color="D97706", fill_type="solid")
        fill_sub = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        border_thin = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )

        ws['A1'] = "TS Powerloom Weavers Thrift Fund Scheme - Summary Report"
        ws['A1'].font = f_title

        r = 3
        ws.cell(row=r, column=1, value="1. Batch-wise Summary").font = f_sec
        r += 1
        b_headers = ["Batch No", "Total", "Completed", "Pending", "Govt Share (₹)", "Completion Rate"]
        for col_idx, h in enumerate(b_headers, 1):
            cell = ws.cell(row=r, column=col_idx, value=h)
            cell.font, cell.fill = f_hdr, fill_navy
            cell.alignment = Alignment(horizontal="center")

        r += 1
        start_b_row = r
        for _, row in batch_df.iterrows():
            ws.cell(row=r, column=1, value=str(row['Batch_No']))
            ws.cell(row=r, column=2, value=int(row['total'])).number_format = '#,##0'
            ws.cell(row=r, column=3, value=int(row['completed'])).number_format = '#,##0'
            ws.cell(row=r, column=4, value=int(row['pending'])).number_format = '#,##0'
            ws.cell(row=r, column=5, value=float(row['govt_share'])).number_format = '#,##0.00'
            ws.cell(row=r, column=6, value=f"=IF(B{r}>0,C{r}/B{r},0)").number_format = '0.0%'
            for c in range(1, 7):
                ws.cell(row=r, column=c).border = border_thin
            r += 1

        ws.cell(row=r, column=1, value="Total").font = f_bold
        ws.cell(row=r, column=2, value=f"=SUM(B{start_b_row}:B{r-1})").font = f_bold
        ws.cell(row=r, column=3, value=f"=SUM(C{start_b_row}:C{r-1})").font = f_bold
        ws.cell(row=r, column=4, value=f"=SUM(D{start_b_row}:D{r-1})").font = f_bold
        ws.cell(row=r, column=5, value=f"=SUM(E{start_b_row}:E{r-1})").font = f_bold
        ws.cell(row=r, column=6, value=f"=IF(B{r}>0,C{r}/B{r},0)").font = f_bold
        for c in range(1, 7):
            ws.cell(row=r, column=c).fill = fill_sub

        r += 3
        ws.cell(row=r, column=1, value="2. Bank-wise Summary").font = f_sec
        r += 1
        bank_headers = ["Bank Name", "Total", "Completed", "Pending", "Govt Share (₹)", "Completion Rate"]
        for col_idx, h in enumerate(bank_headers, 1):
            cell = ws.cell(row=r, column=col_idx, value=h)
            cell.font, cell.fill = f_hdr, fill_navy
            cell.alignment = Alignment(horizontal="center")

        r += 1
        start_bank_row = r
        for _, row in bank_df.iterrows():
            ws.cell(row=r, column=1, value=str(row['Bank_Name']))
            ws.cell(row=r, column=2, value=int(row['total'])).number_format = '#,##0'
            ws.cell(row=r, column=3, value=int(row['completed'])).number_format = '#,##0'
            ws.cell(row=r, column=4, value=int(row['pending'])).number_format = '#,##0'
            ws.cell(row=r, column=5, value=float(row['govt_share'])).number_format = '#,##0.00'
            ws.cell(row=r, column=6, value=f"=IF(B{r}>0,C{r}/B{r},0)").number_format = '0.0%'
            for c in range(1, 7):
                ws.cell(row=r, column=c).border = border_thin
            r += 1

        ws.cell(row=r, column=1, value="Total").font = f_bold
        ws.cell(row=r, column=2, value=f"=SUM(B{start_bank_row}:B{r-1})").font = f_bold
        ws.cell(row=r, column=3, value=f"=SUM(C{start_bank_row}:C{r-1})").font = f_bold
        ws.cell(row=r, column=4, value=f"=SUM(D{start_bank_row}:D{r-1})").font = f_bold
        ws.cell(row=r, column=5, value=f"=SUM(E{start_bank_row}:E{r-1})").font = f_bold
        ws.cell(row=r, column=6, value=f"=IF(B{r}>0,C{r}/B{r},0)").font = f_bold
        for c in range(1, 7):
            ws.cell(row=r, column=c).fill = fill_sub

        r += 3
        ws.cell(row=r, column=1, value="3. Batch & Bank Detailed Breakdown").font = f_sec
        r += 1
        matrix_headers = ["Batch No", "Bank Name", "Total", "Completed", "Pending", "Govt Share (₹)", "Completion Rate"]
        for col_idx, h in enumerate(matrix_headers, 1):
            cell = ws.cell(row=r, column=col_idx, value=h)
            cell.font, cell.fill = f_hdr, fill_navy
            cell.alignment = Alignment(horizontal="center")

        r += 1
        for batch_no, group in batch_bank_df.groupby('Batch_No'):
            start_grp_row = r
            for _, row in group.iterrows():
                ws.cell(row=r, column=1, value=f"Batch {batch_no}")
                ws.cell(row=r, column=2, value=str(row['Bank_Name']))
                ws.cell(row=r, column=3, value=int(row['total'])).number_format = '#,##0'
                ws.cell(row=r, column=4, value=int(row['completed'])).number_format = '#,##0'
                ws.cell(row=r, column=5, value=int(row['pending'])).number_format = '#,##0'
                ws.cell(row=r, column=6, value=float(row['govt_share'])).number_format = '#,##0.00'
                ws.cell(row=r, column=7, value=f"=IF(C{r}>0,D{r}/C{r},0)").number_format = '0.0%'
                for c in range(1, 8):
                    ws.cell(row=r, column=c).border = border_thin
                r += 1

            ws.cell(row=r, column=1, value=f"Total Batch {batch_no}").font = f_bold
            ws.cell(row=r, column=2, value="-").alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=3, value=f"=SUM(C{start_grp_row}:C{r-1})").font = f_bold
            ws.cell(row=r, column=4, value=f"=SUM(D{start_grp_row}:D{r-1})").font = f_bold
            ws.cell(row=r, column=5, value=f"=SUM(E{start_grp_row}:E{r-1})").font = f_bold
            ws.cell(row=r, column=6, value=f"=SUM(F{start_grp_row}:F{r-1})").font = f_bold
            ws.cell(row=r, column=7, value=f"=IF(C{r}>0,D{r}/C{r},0)").font = f_bold
            for c in range(1, 8):
                ws.cell(row=r, column=c).fill = fill_sub
                ws.cell(row=r, column=c).border = border_thin
            r += 1

        r += 3
        ws.cell(row=r, column=1, value="4. CF & Bank-Wise Batch Breakdown").font = f_sec
        r += 1
        cf_headers = ["CF Name", "Bank Name", "Batch No", "Total", "Completed", "Pending", "Govt Share (₹)", "Completion Rate"]
        for col_idx, h in enumerate(cf_headers, 1):
            cell = ws.cell(row=r, column=col_idx, value=h)
            cell.font, cell.fill = f_hdr, fill_navy
            cell.alignment = Alignment(horizontal="center")

        r += 1
        for _, row in cf_bank_batch_df.iterrows():
            ws.cell(row=r, column=1, value=str(row['CF_Name']))
            ws.cell(row=r, column=2, value=str(row['Bank_Name']))
            ws.cell(row=r, column=3, value=str(row['Batch_No']))
            ws.cell(row=r, column=4, value=int(row['total'])).number_format = '#,##0'
            ws.cell(row=r, column=5, value=int(row['completed'])).number_format = '#,##0'
            ws.cell(row=r, column=6, value=int(row['pending'])).number_format = '#,##0'
            ws.cell(row=r, column=7, value=float(row['govt_share'])).number_format = '#,##0.00'
            ws.cell(row=r, column=8, value=f"=IF(D{r}>0,E{r}/D{r},0)").number_format = '0.0%'
            for c in range(1, 9):
                ws.cell(row=r, column=c).border = border_thin
            r += 1

        for col in ws.columns:
            max_len = max(
                (len(str(cell.value or '')) for cell in col if not str(cell.value or '').startswith('=')),
                default=10
            )
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 4, 15)

        ws_ns = wb.create_sheet(title="Not Sent To Bank")
        ws_ns.views.sheetView[0].showGridLines = True
        ws_ns['A1'] = f"Not Sent To Bank Beneficiaries ({len(df_not_sent)} Records)"
        ws_ns['A1'].font = Font(name="Calibri", size=14, bold=True, color="B45309")

        ns_headers = [
            "S.No", "BANK_SNO", "Beneficiary Name", "CF Name",
            "Bank Name", "Bank Account No", "RD 1", "Bank Remarks", "BANK SENT"
        ]
        for col_idx, h in enumerate(ns_headers, 1):
            cell = ws_ns.cell(row=3, column=col_idx, value=h)
            cell.font, cell.fill = f_hdr, fill_orange
            cell.alignment = Alignment(horizontal="center")

        ns_r = 4
        if not df_not_sent.empty:
            for _, row in df_not_sent.iterrows():
                ws_ns.cell(row=ns_r, column=1, value=str(row.get('SNO') or '').strip())
                c_bsno = ws_ns.cell(row=ns_r, column=2, value=str(row.get('BANK_SNO') or row.get('BANK SNO') or '').strip())
                c_bsno.number_format = '@'
                ws_ns.cell(row=ns_r, column=3, value=str(row.get('Name Of Benificiary') or row.get('Name Of Beneficiary') or '').strip())
                ws_ns.cell(row=ns_r, column=4, value=str(row.get('NAME OF CF') or row.get('Name Of CF') or '').strip())
                ws_ns.cell(row=ns_r, column=5, value=str(row.get('FILE NAME') or row.get('Bank Name') or '').strip())

                c_acc = ws_ns.cell(row=ns_r, column=6, value=str(row.get('Bank Account Number') or '').strip().lstrip("'"))
                c_acc.number_format = '@'

                c_rd = ws_ns.cell(row=ns_r, column=7, value=str(row.get('RD 1') or '').strip())
                c_rd.number_format = '@'

                ws_ns.cell(row=ns_r, column=8, value=str(row.get('BANK_REMARKS') or row.get('BANK REMARKS') or '').strip())
                ws_ns.cell(row=ns_r, column=9, value=str(row.get('BANK SENT') or 'NOT SENT').strip())

                for c in range(1, 10):
                    ws_ns.cell(row=ns_r, column=c).border = border_thin
                ns_r += 1

        for col in ws_ns.columns:
            max_len = max((len(str(cell.value or '')) for cell in col), default=10)
            col_letter = get_column_letter(col[0].column)
            ws_ns.column_dimensions[col_letter].width = max(max_len + 4, 14)

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        return send_file(
            output,
            download_name="Thrift_Admin_Summary.xlsx",
            as_attachment=True,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        return f"Excel ఎగుమతిలో లోపం సంభవించింది: {str(e)}"
