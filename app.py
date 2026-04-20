from flask import Flask, render_template, request, jsonify, redirect, url_for
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os, json
from datetime import datetime, date
import copy

app = Flask(__name__)
EXCEL_FILE = os.path.join(os.path.dirname(__file__), 'Accounting_System_Styled.xlsx')

def load_accounts():
    df = pd.read_excel(EXCEL_FILE, sheet_name='Accounts Codes (2)', header=None)
    df.columns = ['code', 'name']
    df = df.dropna(subset=['code'])
    df = df[df['code'] != 'code']
    df['code'] = df['code'].astype(str).str.strip()
    df['name'] = df['name'].astype(str).str.strip()
    return df

def load_entries():
    wb = load_workbook(EXCEL_FILE, data_only=True)
    ws = wb['Entry']
    entries = []
    header_row = None
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if row[0] == 'Date':
            header_row = i
            break
    if not header_row:
        return []
    accounts_df = load_accounts()
    acc_map = dict(zip(accounts_df['code'], accounts_df['name']))

    for row in ws.iter_rows(min_row=header_row+1, values_only=True):
        if row[0] is None and row[1] is None:
            continue
        date_val = row[0]
        if isinstance(date_val, (int, float)):
            try:
                date_val = (datetime(1899, 12, 30) + __import__('datetime').timedelta(days=int(date_val))).strftime('%Y-%m-%d')
            except:
                date_val = str(date_val)
        elif isinstance(date_val, (datetime, date)):
            date_val = date_val.strftime('%Y-%m-%d')

        code = str(row[1]).strip() if row[1] else ''
        acc_name = acc_map.get(code, row[2] if row[2] else '')
        entries.append({
            'date': date_val,
            'code': code,
            'account_name': acc_name,
            'dr': float(row[3]) if row[3] else 0,
            'cr': float(row[4]) if row[4] else 0,
            'journal_no': row[5] or '',
            'explanation': row[6] or '',
            'cost_centre': row[7] or '',
        })
    return entries

def save_entry(entry_data):
    wb = load_workbook(EXCEL_FILE)
    ws = wb['Entry']
    header_row = None
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if row[0] == 'Date':
            header_row = i
            break
    if not header_row:
        return False
    last_row = header_row
    for row in ws.iter_rows(min_row=header_row+1):
        if row[0].value is not None or row[1].value is not None:
            last_row = row[0].row
    new_row = last_row + 1
    ws.cell(new_row, 1, entry_data['date'])
    ws.cell(new_row, 2, entry_data['code'])
    ws.cell(new_row, 4, entry_data['dr'] if entry_data['dr'] else None)
    ws.cell(new_row, 5, entry_data['cr'] if entry_data['cr'] else None)
    ws.cell(new_row, 6, entry_data['journal_no'])
    ws.cell(new_row, 7, entry_data['explanation'])
    ws.cell(new_row, 8, entry_data['cost_centre'])
    wb.save(EXCEL_FILE)
    return True

def load_trial_balance():
    wb = load_workbook(EXCEL_FILE, data_only=True)
    ws = wb['Trial Balance']
    accounts_df = load_accounts()
    acc_map = dict(zip(accounts_df['code'], accounts_df['name']))
    entries = load_entries()
    
    movements = {}
    for e in entries:
        code = e['code']
        if code not in movements:
            movements[code] = {'dr': 0, 'cr': 0}
        movements[code]['dr'] += e['dr']
        movements[code]['cr'] += e['cr']

    rows = []
    for _, acc in accounts_df.iterrows():
        code = str(acc['code'])
        m = movements.get(code, {'dr': 0, 'cr': 0})
        level = len(code) - len(code.lstrip('0123456789'))
        if len(code) == 1: lvl = 1
        elif len(code) == 3: lvl = 2
        elif len(code) == 6: lvl = 3
        else: lvl = 4
        rows.append({
            'code': code,
            'name': acc['name'],
            'level': lvl,
            'mov_dr': m['dr'],
            'mov_cr': m['cr'],
            'bal_dr': max(m['dr'] - m['cr'], 0),
            'bal_cr': max(m['cr'] - m['dr'], 0),
        })
    return rows

def load_income_statement():
    entries = load_entries()
    movements = {}
    for e in entries:
        code = e['code']
        prefix = code[:6] if len(code) >= 6 else code
        if prefix not in movements:
            movements[prefix] = {'dr': 0, 'cr': 0}
        movements[prefix]['dr'] += e['dr']
        movements[prefix]['cr'] += e['cr']

    revenue = sum((v['cr'] - v['dr']) for k, v in movements.items() if k.startswith('4'))
    cogs = sum((v['dr'] - v['cr']) for k, v in movements.items() if k.startswith('301'))
    ga = sum((v['dr'] - v['cr']) for k, v in movements.items() if k.startswith('302'))
    net = revenue - cogs - ga
    return {
        'revenue': revenue,
        'cogs': cogs,
        'ga_expenses': ga,
        'net_income': net
    }

def load_balance_sheet():
    entries = load_entries()
    movements = {}
    for e in entries:
        code = e['code']
        prefix3 = code[:3] if len(code) >= 3 else code
        if prefix3 not in movements:
            movements[prefix3] = {'dr': 0, 'cr': 0}
        movements[prefix3]['dr'] += e['dr']
        movements[prefix3]['cr'] += e['cr']

    def net_dr(prefix):
        return sum((v['dr'] - v['cr']) for k, v in movements.items() if k.startswith(prefix))
    def net_cr(prefix):
        return sum((v['cr'] - v['dr']) for k, v in movements.items() if k.startswith(prefix))

    fixed_assets = net_dr('101')
    banks_cash = net_dr('102')
    customers = net_dr('103')
    misc_debtors = net_dr('104')
    inventory = net_dr('105')
    total_assets = fixed_assets + banks_cash + customers + misc_debtors + inventory

    capital = net_cr('201')
    non_current_liab = net_cr('202')
    current_liab = net_cr('203')
    is_data = load_income_statement()
    net_income = is_data['net_income']
    total_liab_equity = capital + non_current_liab + current_liab + net_income
    balance_check = total_assets - total_liab_equity

    return {
        'fixed_assets': fixed_assets,
        'banks_cash': banks_cash,
        'customers': customers,
        'misc_debtors': misc_debtors,
        'inventory': inventory,
        'total_assets': total_assets,
        'capital': capital,
        'non_current_liab': non_current_liab,
        'current_liab': current_liab,
        'net_income': net_income,
        'total_liab_equity': total_liab_equity,
        'balance_check': balance_check,
    }

@app.route('/')
def index():
    entries = load_entries()
    total_dr = sum(e['dr'] for e in entries)
    total_cr = sum(e['cr'] for e in entries)
    accounts = load_accounts()
    is_data = load_income_statement()
    bs_data = load_balance_sheet()
    return render_template('index.html',
        total_entries=len(entries),
        total_dr=total_dr,
        total_cr=total_cr,
        total_accounts=len(accounts),
        net_income=is_data['net_income'],
        total_assets=bs_data['total_assets'],
        balance_ok=(abs(bs_data['balance_check']) < 0.01)
    )

@app.route('/accounts')
def accounts():
    df = load_accounts()
    search = request.args.get('q', '').strip()
    if search:
        mask = df['code'].str.contains(search, na=False) | df['name'].str.contains(search, na=False)
        df = df[mask]
    return render_template('accounts.html', accounts=df.to_dict('records'), search=search)

@app.route('/accounts/add', methods=['POST'])
def add_account():
    data = request.json
    code = str(data.get('code', '')).strip()
    name = str(data.get('name', '')).strip()
    if not code or not name:
        return jsonify({'success': False, 'error': 'الكود والاسم مطلوبان'})
    # Check duplicate
    df = load_accounts()
    if code in df['code'].values:
        return jsonify({'success': False, 'error': 'الكود موجود بالفعل'})
    wb = load_workbook(EXCEL_FILE)
    ws = wb['Accounts Codes (2)']
    # Find last used row
    last_row = 1
    for row in ws.iter_rows():
        if row[0].value is not None or row[1].value is not None:
            last_row = row[0].row
    ws.cell(last_row + 1, 1, int(code) if code.isdigit() else code)
    ws.cell(last_row + 1, 2, name)
    wb.save(EXCEL_FILE)
    return jsonify({'success': True})

@app.route('/accounts/edit', methods=['POST'])
def edit_account():
    data = request.json
    old_code = str(data.get('old_code', '')).strip()
    new_code = str(data.get('code', '')).strip()
    new_name = str(data.get('name', '')).strip()
    if not new_code or not new_name:
        return jsonify({'success': False, 'error': 'الكود والاسم مطلوبان'})
    wb = load_workbook(EXCEL_FILE)
    ws = wb['Accounts Codes (2)']
    found = False
    for row in ws.iter_rows(min_row=2):
        cell_code = str(row[0].value).strip() if row[0].value is not None else ''
        if cell_code == old_code:
            row[0].value = int(new_code) if new_code.isdigit() else new_code
            row[1].value = new_name
            found = True
            break
    if not found:
        return jsonify({'success': False, 'error': 'الحساب غير موجود'})
    wb.save(EXCEL_FILE)
    return jsonify({'success': True})

@app.route('/accounts/delete', methods=['POST'])
def delete_account():
    data = request.json
    code = str(data.get('code', '')).strip()
    # Check if code used in entries
    entries = load_entries()
    used = any(e['code'] == code for e in entries)
    if used:
        return jsonify({'success': False, 'error': 'لا يمكن الحذف — الحساب مستخدم في قيود يومية'})
    wb = load_workbook(EXCEL_FILE)
    ws = wb['Accounts Codes (2)']
    row_to_delete = None
    for row in ws.iter_rows(min_row=2):
        cell_code = str(row[0].value).strip() if row[0].value is not None else ''
        if cell_code == code:
            row_to_delete = row[0].row
            break
    if not row_to_delete:
        return jsonify({'success': False, 'error': 'الحساب غير موجود'})
    ws.delete_rows(row_to_delete)
    wb.save(EXCEL_FILE)
    return jsonify({'success': True})

@app.route('/entries')
def entries():
    all_entries = load_entries()
    accounts_df = load_accounts()
    search_code = request.args.get('code', '').strip()
    if search_code:
        all_entries = [e for e in all_entries if e['code'] == search_code]
    return render_template('entries.html', entries=all_entries, accounts=accounts_df.to_dict('records'), search_code=search_code)

@app.route('/entries/add', methods=['POST'])
def add_entry():
    data = request.json
    rows = data.get('rows', [])
    wb = load_workbook(EXCEL_FILE)
    ws = wb['Entry']
    header_row = None
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if row[0] == 'Date':
            header_row = i
            break
    last_row = header_row
    for row in ws.iter_rows(min_row=header_row+1):
        if row[0].value is not None or row[1].value is not None:
            last_row = row[0].row
    for r in rows:
        new_row = last_row + 1
        ws.cell(new_row, 1, r.get('date', ''))
        ws.cell(new_row, 2, int(r['code']) if r.get('code','').isdigit() else r.get('code',''))
        ws.cell(new_row, 4, float(r['dr']) if r.get('dr') else None)
        ws.cell(new_row, 5, float(r['cr']) if r.get('cr') else None)
        ws.cell(new_row, 6, r.get('journal_no', ''))
        ws.cell(new_row, 7, r.get('explanation', ''))
        ws.cell(new_row, 8, r.get('cost_centre', ''))
        last_row = new_row
    wb.save(EXCEL_FILE)
    return jsonify({'success': True})

@app.route('/trial-balance')
def trial_balance():
    rows = load_trial_balance()
    return render_template('trial_balance.html', rows=rows)

@app.route('/income-statement')
def income_statement():
    data = load_income_statement()
    return render_template('income_statement.html', data=data)

@app.route('/balance-sheet')
def balance_sheet():
    data = load_balance_sheet()
    return render_template('balance_sheet.html', data=data)

@app.route('/api/accounts')
def api_accounts():
    df = load_accounts()
    q = request.args.get('q', '')
    if q:
        mask = df['code'].str.contains(q, na=False) | df['name'].str.contains(q, na=False)
        df = df[mask]
    return jsonify(df.to_dict('records'))

@app.route('/healthz')
def healthz():
    return jsonify({'status': 'ok'})

@app.errorhandler(404)
def not_found(e):
    return render_template('404.html'), 404

@app.errorhandler(500)
def server_error(e):
    return render_template('404.html', error=str(e)), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5050))
    debug = os.environ.get('FLASK_DEBUG', '0') == '1'
    app.run(host='0.0.0.0', port=port, debug=debug)
