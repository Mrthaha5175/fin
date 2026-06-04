import os

import sqlite3
from datetime import date
import calendar as pycalendar
from io import BytesIO
from functools import wraps

from flask import (
    Flask,
    flash,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from openpyxl import Workbook
from fpdf import FPDF
from werkzeug.security import check_password_hash, generate_password_hash

app = Flask(__name__)
app.secret_key = os.urandom(24)

DB_PATH = os.path.join(os.path.dirname(__file__), 'finance.db')
AUTH_DB_PATH = os.path.join(os.path.dirname(__file__), 'users.db')

def get_db_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def get_auth_db_connection():
    conn = sqlite3.connect(AUTH_DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_auth_db():
    conn = get_auth_db_connection()
    cursor = conn.cursor()
    cursor.execute(
        '''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL
        )
        '''
    )
    conn.commit()

    cursor.execute('SELECT COUNT(1) FROM users')
    if cursor.fetchone()[0] == 0:
        cursor.execute(
            'INSERT INTO users (username, password_hash) VALUES (?, ?)',
            ('admin', generate_password_hash('password')),
        )
        conn.commit()
    conn.close()


def fetch_user(username):
    conn = get_auth_db_connection()
    row = conn.execute('SELECT * FROM users WHERE username = ?', (username,)).fetchone()
    conn.close()
    return dict(row) if row else None


def create_user(username, password):
    conn = get_auth_db_connection()
    try:
        conn.execute(
            'INSERT INTO users (username, password_hash) VALUES (?, ?)',
            (username, generate_password_hash(password)),
        )
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        return False
    conn.close()
    return True


def init_db():
    os.makedirs(os.path.dirname(DB_PATH) or '.', exist_ok=True)
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS finance_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id TEXT NOT NULL,
            transaction_date TEXT NOT NULL,
            month TEXT NOT NULL,
            due_amount REAL NOT NULL DEFAULT 0,
            payment_amount REAL NOT NULL DEFAULT 0,
            notes TEXT
        )
        """
    )
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS monthly_register (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            customer_no TEXT NOT NULL,
            name TEXT NOT NULL,
            loan_amount REAL NOT NULL DEFAULT 0,
            day1 REAL NOT NULL DEFAULT 0,
            day2 REAL NOT NULL DEFAULT 0,
            day3 REAL NOT NULL DEFAULT 0,
            day4 REAL NOT NULL DEFAULT 0,
            day5 REAL NOT NULL DEFAULT 0,
            day6 REAL NOT NULL DEFAULT 0,
            day7 REAL NOT NULL DEFAULT 0,
            day8 REAL NOT NULL DEFAULT 0,
            day9 REAL NOT NULL DEFAULT 0,
            day10 REAL NOT NULL DEFAULT 0,
            total REAL NOT NULL DEFAULT 0,
            month TEXT NOT NULL
        )
        """
    )
    conn.commit()

    cursor.execute('PRAGMA table_info(finance_records)')
    columns = [row[1] for row in cursor.fetchall()]
    if 'client_id' not in columns:
        old_columns = columns
        cursor.execute('ALTER TABLE finance_records RENAME TO finance_records_old')
        cursor.execute(
            """
            CREATE TABLE finance_records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id TEXT NOT NULL,
                transaction_date TEXT NOT NULL,
                month TEXT NOT NULL,
                due_amount REAL NOT NULL DEFAULT 0,
                payment_amount REAL NOT NULL DEFAULT 0,
                notes TEXT
            )
            """
        )

        if 'name' in old_columns and 'transaction_date' in old_columns:
            old_rows = cursor.execute('SELECT id, name, transaction_date, month, due_amount, payment_amount, notes FROM finance_records_old').fetchall()
            for row in old_rows:
                cursor.execute(
                    'INSERT INTO finance_records (id, client_id, transaction_date, month, due_amount, payment_amount, notes) VALUES (?, ?, ?, ?, ?, ?, ?)',
                    (row[0], row[1], row[2], row[3], row[4], row[5], row[6]),
                )
        elif 'name' in old_columns and 'monthly_amount' in old_columns:
            old_rows = cursor.execute('SELECT id, name, month, monthly_amount, paid, notes FROM finance_records_old').fetchall()
            for row in old_rows:
                transaction_date = f"{row[2]}-01"
                cursor.execute(
                    'INSERT INTO finance_records (id, client_id, transaction_date, month, due_amount, payment_amount, notes) VALUES (?, ?, ?, ?, ?, ?, ?)',
                    (row[0], row[1], transaction_date, row[2], row[3], row[4], row[5]),
                )
        else:
            old_rows = cursor.execute('SELECT id, transaction_date, month, due_amount, payment_amount, notes FROM finance_records_old').fetchall()
            for row in old_rows:
                cursor.execute(
                    'INSERT INTO finance_records (id, client_id, transaction_date, month, due_amount, payment_amount, notes) VALUES (?, ?, ?, ?, ?, ?, ?)',
                    (row[0], 'UNKNOWN', row[1], row[2], row[3], row[4], row[5]),
                )

        conn.commit()
        cursor.execute('DROP TABLE finance_records_old')
        conn.commit()

    # Seed sample client records if the table is empty so users see proper output immediately.
    cursor.execute('SELECT COUNT(1) FROM finance_records')
    if cursor.fetchone()[0] == 0:
        sample_records = [
            ('1001', '2026-06-01', '2026-06', 1250.00, 0.00, 'Monthly due'),
            ('1002', '2026-06-02', '2026-06', 1500.00, 500.00, 'Partial payment'),
            ('1003', '2026-06-03', '2026-06', 900.00, 900.00, 'Paid in full'),
            ('1004', '2026-06-04', '2026-06', 2000.00, 1000.00, 'Half paid'),
        ]
        cursor.executemany(
            'INSERT INTO finance_records (client_id, transaction_date, month, due_amount, payment_amount, notes) VALUES (?, ?, ?, ?, ?, ?)',
            sample_records,
        )
        conn.commit()
    conn.close()
    init_auth_db()


def fetch_all_records():
    conn = get_db_connection()
    rows = conn.execute('SELECT * FROM finance_records ORDER BY id').fetchall()
    conn.close()
    return [dict(row) for row in rows]


def fetch_monthly_register_rows():
    conn = get_db_connection()
    rows = conn.execute(
        '''SELECT * FROM monthly_register ORDER BY id'''
    ).fetchall()
    conn.close()
    return [dict(row) for row in rows]


def create_monthly_register_row(customer_no, name, loan_amount, day_values, month):
    total = sum(day_values)
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute(
        '''INSERT INTO monthly_register
           (customer_no, name, loan_amount, day1, day2, day3, day4, day5, day6, day7, day8, day9, day10, total, month)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)''',
        (
            customer_no,
            name,
            loan_amount,
            day_values[0],
            day_values[1],
            day_values[2],
            day_values[3],
            day_values[4],
            day_values[5],
            day_values[6],
            day_values[7],
            day_values[8],
            day_values[9],
            total,
            month,
        ),
    )
    conn.commit()
    new_id = cursor.lastrowid
    conn.close()
    return new_id


def build_monthly_register_data(selected_month):
    records = [r for r in fetch_all_records() if r['month'] == selected_month]
    clients = {}
    for r in records:
        client_id = r['client_id']
        if client_id not in clients:
            clients[client_id] = {
                'customer_no': client_id,
                'name': client_id,
                'loan_amount': 0,
                'payments': {day: 0 for day in range(1, 32)},
                'total_collection': 0,
                'month': selected_month,
            }
        clients[client_id]['loan_amount'] += r['due_amount']
        if r['payment_amount']:
            try:
                day = int(r['transaction_date'][-2:])
            except ValueError:
                day = None
            if day and 1 <= day <= 31:
                clients[client_id]['payments'][day] += r['payment_amount']
                clients[client_id]['total_collection'] += r['payment_amount']
    rows = []
    for client_id, data in clients.items():
        row = {
            'customer_no': data['customer_no'],
            'name': data['name'],
            'loan_amount': data['loan_amount'],
            'month': data['month'],
            'total': data['total_collection'],
        }
        for day in range(1, 32):
            row[f'day{day}'] = data['payments'][day]
        rows.append(row)
    return sorted(rows, key=lambda r: r['customer_no'])


def fetch_record(record_id):
    conn = get_db_connection()
    row = conn.execute('SELECT * FROM finance_records WHERE id = ?', (record_id,)).fetchone()
    conn.close()
    return dict(row) if row else None


def create_record(client_id, transaction_date, month, due_amount, payment_amount, notes):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute(
        'INSERT INTO finance_records (client_id, transaction_date, month, due_amount, payment_amount, notes) VALUES (?, ?, ?, ?, ?, ?)',
        (client_id, transaction_date, month, due_amount, payment_amount, notes),
    )
    conn.commit()
    new_id = cursor.lastrowid
    conn.close()
    return new_id


def update_record(record_id, client_id, transaction_date, month, due_amount, payment_amount, notes):
    conn = get_db_connection()
    conn.execute(
        'UPDATE finance_records SET client_id = ?, transaction_date = ?, month = ?, due_amount = ?, payment_amount = ?, notes = ? WHERE id = ?',
        (client_id, transaction_date, month, due_amount, payment_amount, notes, record_id),
    )
    conn.commit()
    conn.close()


def delete_record(record_id):
    conn = get_db_connection()
    conn.execute('DELETE FROM finance_records WHERE id = ?', (record_id,))
    conn.commit()
    conn.close()


def login_required(view):
    @wraps(view)
    def wrapped_view(*args, **kwargs):
        if not session.get('user'):
            return redirect(url_for('login'))
        return view(*args, **kwargs)

    return wrapped_view


@app.route('/', methods=['GET', 'POST'])
def login():
    if session.get('user'):
        return redirect(url_for('calendar'))

    error = None
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        user = fetch_user(username)

        if user and check_password_hash(user['password_hash'], password):
            session['user'] = username
            return redirect(url_for('calendar'))

        error = 'Invalid username or password'

    return render_template('login.html', error=error)


@app.route('/register', methods=['GET', 'POST'])
def register():
    if session.get('user'):
        return redirect(url_for('dashboard'))

    error = None
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        confirm_password = request.form.get('confirm_password', '')

        if not username or not password or not confirm_password:
            error = 'All fields are required.'
        elif password != confirm_password:
            error = 'Passwords must match.'
        elif fetch_user(username):
            error = 'Username already exists.'
        elif not create_user(username, password):
            error = 'Unable to create user account.'
        else:
            flash('Account created successfully. Please sign in.', 'success')
            return redirect(url_for('login'))

    return render_template('register.html', error=error)


@app.route('/dashboard')
@login_required
def dashboard():
    return redirect(url_for('calendar'))


@app.route('/clients')
@login_required
def clients():
    records = fetch_all_records()
    total_due = sum(record['due_amount'] for record in records)
    total_paid = sum(record['payment_amount'] for record in records)
    total_pending = total_due - total_paid

    # Build per-person summary (aggregated totals)
    person_summary = {}
    for record in records:
        person = record['client_id']
        summary = person_summary.setdefault(person, {'due': 0, 'paid': 0})
        summary['due'] += record['due_amount']
        summary['paid'] += record['payment_amount']

    for summary in person_summary.values():
        summary['pending'] = summary['due'] - summary['paid']

    # Build a unique client ledger: one row per client using aggregated totals
    unique_clients = []
    for client_id, summary in person_summary.items():
        # find the latest record for this client to show a representative date/month/notes
        client_records = [r for r in records if r['client_id'] == client_id]
        # sort by transaction_date (ISO format YYYY-MM-DD sorts correctly as string)
        client_records.sort(key=lambda r: r['transaction_date'] or '', reverse=True)
        latest = client_records[0] if client_records else None

        unique_clients.append({
            'id': latest['id'] if latest else '',
            'client_id': client_id,
            'transaction_date': latest['transaction_date'] if latest else '',
            'month': latest['month'] if latest else '',
            'due_amount': summary['due'],
            'payment_amount': summary['paid'],
            'pending': summary['pending'],
            'notes': latest['notes'] if latest else '',
        })

    return render_template(
        'clients.html',
        records=records,
        clients=unique_clients,
        total_due=total_due,
        total_paid=total_paid,
        total_pending=total_pending,
        person_summary=person_summary,
    )


@app.route('/update', methods=['GET', 'POST'])
@login_required
def update():
    edit_id = request.args.get('edit_id', type=int)
    edit_record = fetch_record(edit_id) if edit_id else None

    if request.method == 'POST':
        record_id = request.form.get('record_id')
        record_id = int(record_id) if record_id else None
        client_id = request.form.get('client_id', '').strip()
        month = request.form.get('month', '').strip()
        transaction_date = request.form.get('transaction_date', '').strip()
        transaction_type = request.form.get('transaction_type', 'due')
        amount = request.form.get('amount', type=float, default=0)
        notes = request.form.get('notes', '').strip()

        if not client_id or not transaction_date or not month:
            flash('Client ID, date, and month are required.', 'error')
            return redirect(url_for('update'))

        due_amount = amount if transaction_type == 'due' else 0
        payment_amount = amount if transaction_type == 'payment' else 0

        if record_id:
            update_record(record_id, client_id, transaction_date, month, due_amount, payment_amount, notes)
            flash('Record updated successfully.', 'success')
        else:
            create_record(client_id, transaction_date, month, due_amount, payment_amount, notes)
            flash('New finance record added.', 'success')

        return redirect(url_for('update'))

    records = fetch_all_records()
    return render_template('update.html', records=records, edit_record=edit_record)


@app.route('/customer/<client_id>', methods=['GET', 'POST'])
@login_required
def customer(client_id):
    if request.method == 'POST':
        transaction_date = request.form.get('transaction_date', '').strip()
        transaction_type = request.form.get('transaction_type', 'due')
        amount = request.form.get('amount', type=float, default=0)
        notes = request.form.get('notes', '').strip()
        month = transaction_date[:7] if transaction_date else date.today().strftime('%Y-%m')

        due_amount = amount if transaction_type == 'due' else 0
        payment_amount = amount if transaction_type == 'payment' else 0
        create_record(client_id, transaction_date, month, due_amount, payment_amount, notes)
        flash('Customer transaction updated.', 'success')
        return redirect(url_for('customer', client_id=client_id))

    records = fetch_all_records()
    customer_records = [record for record in records if record['client_id'] == client_id]
    total_due = sum(record['due_amount'] for record in customer_records)
    total_paid = sum(record['payment_amount'] for record in customer_records)
    total_pending = total_due - total_paid
    return render_template(
        'customer.html',
        client_id=client_id,
        name=client_id,
        records=customer_records,
        total_due=total_due,
        total_paid=total_paid,
        total_pending=total_pending,
    )


@app.route('/delete-record/<int:record_id>', methods=['POST'])
@login_required
def delete_record_route(record_id):
    record = fetch_record(record_id)
    if record:
        delete_record(record_id)
        flash('Record deleted successfully.', 'success')
        next_url = request.form.get('next')
        if next_url:
            return redirect(next_url)
        return redirect(url_for('customer', client_id=record['client_id']))
    flash('Record not found.', 'error')
    return redirect(url_for('dashboard'))


@app.route('/calendar', methods=['GET', 'POST'])
@login_required
def calendar():
    selected_month = request.args.get('month')
    if not selected_month:
        selected_month = date.today().strftime('%Y-%m')

    if request.method == 'POST':
        client_id = request.form.get('client_id', '').strip()
        transaction_date = request.form.get('transaction_date', '').strip()
        transaction_type = request.form.get('transaction_type', 'due')
        amount = request.form.get('amount', type=float, default=0)
        notes = request.form.get('notes', '').strip()

        if not client_id or not transaction_date or amount <= 0:
            flash('Client ID, date, and amount are required.', 'error')
            return redirect(url_for('calendar', month=selected_month))

        month = transaction_date[:7]
        due_amount = amount if transaction_type == 'due' else 0
        payment_amount = amount if transaction_type == 'payment' else 0
        record_id = create_record(client_id, transaction_date, month, due_amount, payment_amount, notes)
        flash(f'Record {record_id} added for {client_id} and is visible on Client Details.', 'success')
        return redirect(url_for('calendar', month=selected_month))

    records = fetch_all_records()
    month_records = [record for record in records if record['month'] == selected_month]

    # Build a per-day view for the selected month. If no records exist for a day,
    # insert a placeholder row showing '-' for amounts so users can mark unpaid days.
    year_str, month_str = selected_month.split('-')
    year = int(year_str)
    month_num = int(month_str)
    days_in_month = pycalendar.monthrange(year, month_num)[1]

    display_records = []
    for day in range(1, days_in_month + 1):
        day_date = f"{selected_month}-{day:02d}"
        records_for_day = [r for r in month_records if r['transaction_date'] == day_date]
        if records_for_day:
            for r in records_for_day:
                # add formatted display fields for template rendering
                r['display_due'] = f"${r['due_amount']:.2f}" if isinstance(r.get('due_amount'), (int, float)) else '-'
                r['display_payment'] = f"${r['payment_amount']:.2f}" if isinstance(r.get('payment_amount'), (int, float)) else '-'
                pending = (r.get('due_amount') or 0) - (r.get('payment_amount') or 0)
                r['display_pending'] = f"${pending:.2f}" if (isinstance(pending, (int, float))) else '-'
                display_records.append(r)
        else:
            display_records.append({
                'id': '',
                'client_id': '-',
                'transaction_date': day_date,
                'month': selected_month,
                'due_amount': None,
                'payment_amount': None,
                'notes': '-',
                'display_due': '-',
                'display_payment': '-',
                'display_pending': '-',
            })

    total_due = sum(record['due_amount'] for record in month_records)
    total_paid = sum(record['payment_amount'] for record in month_records)
    total_pending = total_due - total_paid
    latest_id = month_records[-1]['id'] if month_records else None

    return render_template(
        'calendar.html',
        records=display_records,
        selected_month=selected_month,
        total_due=total_due,
        total_paid=total_paid,
        total_pending=total_pending,
        latest_id=latest_id,
    )


@app.route('/dues')
@login_required
def dues():
    records = fetch_all_records()
    pending = [record for record in records if record['due_amount'] - record['payment_amount'] > 0]
    paid = [record for record in records if record['due_amount'] - record['payment_amount'] <= 0]
    return render_template('dues.html', pending=pending, paid=paid)


@app.route('/daily-sheet', methods=['GET', 'POST'])
@login_required
def daily_sheet():
    selected_date = request.args.get('date')
    if not selected_date:
        selected_date = date.today().strftime('%Y-%m-%d')
    selected_month = request.args.get('month', selected_date[:7])

    if request.method == 'POST':
        form_type = request.form.get('form_type', 'daily_entry')
        if form_type == 'monthly_register':
            customer_no = request.form.get('customer_no', '').strip()
            name = request.form.get('name', '').strip()
            loan_amount = request.form.get('loan_amount', type=float, default=0)
            month = request.form.get('month', '').strip() or selected_month
            day_values = []
            for i in range(1, 11):
                day_values.append(request.form.get(f'day{i}', type=float, default=0) or 0)

            if not customer_no or not name:
                flash('Customer number and name are required for monthly register entries.', 'error')
                return redirect(url_for('daily_sheet', date=selected_date, month=selected_month))

            create_monthly_register_row(customer_no, name, loan_amount, day_values, month)
            flash('Monthly register entry created.', 'success')
            return redirect(url_for('daily_sheet', date=selected_date, month=selected_month))

        transaction_date = request.form.get('transaction_date', '').strip()
        client_id = request.form.get('client_id', '').strip()
        due_amount = request.form.get('due_amount', type=float, default=0)
        payment_amount = request.form.get('payment_amount', type=float, default=0)
        month = request.form.get('month') or (transaction_date[:7] if transaction_date else selected_month)
        notes = request.form.get('notes', '').strip()

        if not client_id or not transaction_date:
            flash('Client ID and date are required.', 'error')
            return redirect(url_for('daily_sheet', date=selected_date, month=selected_month))

        create_record(client_id, transaction_date, month, due_amount, payment_amount, notes)
        flash('Daily entry added.', 'success')
        return redirect(url_for('daily_sheet', date=selected_date, month=selected_month))

    records = fetch_all_records()
    day_records = [r for r in records if r['transaction_date'] == selected_date]
    auto_register_rows = build_monthly_register_data(selected_month)
    register_rows = fetch_monthly_register_rows()
    return render_template('daily_sheet.html', date=selected_date, month=selected_month, records=day_records, register_rows=register_rows, auto_register_rows=auto_register_rows)


@app.route('/download-excel')
@login_required
def download_excel():
    records = fetch_all_records()
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Client Dues'
    sheet.append(['ID', 'Client ID', 'Date', 'Month', 'Due Amount', 'Payment Amount', 'Pending', 'Notes'])

    for record in records:
        sheet.append([
            record['id'],
            record['client_id'],
            record['transaction_date'],
            record['month'],
            record['due_amount'],
            record['payment_amount'],
            record['due_amount'] - record['payment_amount'],
            record['notes'],
        ])

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        download_name='finance_dues.xlsx',
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


@app.route('/download-monthly-register')
@login_required
def download_monthly_register():
    month = request.args.get('month') or date.today().strftime('%Y-%m')
    rows = build_monthly_register_data(month)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Monthly Register'
    headers = ['ID', 'Customer No', 'Name', 'Loan Amount'] + [f'Day {day}' for day in range(1, 32)] + ['Total']
    sheet.append(headers)

    for index, row in enumerate(rows, start=1):
        sheet.append([
            index,
            row['customer_no'],
            row['name'],
            row['loan_amount'],
            *[row[f'day{day}'] for day in range(1, 32)],
            row['total'],
        ])

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        download_name=f'monthly_register_{month}.xlsx',
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


@app.route('/download-pdf')
@login_required
def download_pdf():
    records = fetch_all_records()
    total_due = sum(record['due_amount'] for record in records)
    total_paid = sum(record['payment_amount'] for record in records)
    total_pending = total_due - total_paid

    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_font('Arial', 'B', 16)
    pdf.cell(0, 10, 'Finance Client Dues', ln=True, align='C')
    pdf.ln(4)

    pdf.set_font('Arial', '', 12)
    pdf.cell(0, 8, f'Total due: ${total_due:.2f}', ln=True)
    pdf.cell(0, 8, f'Total paid: ${total_paid:.2f}', ln=True)
    pdf.cell(0, 8, f'Total pending: ${total_pending:.2f}', ln=True)
    pdf.ln(6)

    pdf.set_font('Arial', 'B', 12)
    pdf.cell(10, 8, 'ID', border=1)
    pdf.cell(30, 8, 'Client ID', border=1)
    pdf.cell(30, 8, 'Date', border=1)
    pdf.cell(25, 8, 'Month', border=1)
    pdf.cell(25, 8, 'Due', border=1, align='R')
    pdf.cell(25, 8, 'Paid', border=1, align='R')
    pdf.cell(25, 8, 'Pending', border=1, align='R')
    pdf.ln()

    pdf.set_font('Arial', '', 10)
    for record in records:
        pdf.cell(10, 8, str(record['id']), border=1)
        pdf.cell(30, 8, str(record['client_id']), border=1)
        pdf.cell(30, 8, str(record['transaction_date']), border=1)
        pdf.cell(25, 8, str(record['month']), border=1)
        pdf.cell(25, 8, f"${record['due_amount']:.2f}", border=1, align='R')
        pdf.cell(25, 8, f"${record['payment_amount']:.2f}", border=1, align='R')
        pdf.cell(25, 8, f"${record['due_amount'] - record['payment_amount']:.2f}", border=1, align='R')
        pdf.ln()

    output = BytesIO()
    output.write(pdf.output(dest='S').encode('latin-1'))
    output.seek(0)

    # Append a third page for the daily-entry sheet using the ledger image if available
    # (FPDF writes pages in order; create a fresh PDF with the previous content then add page 3)
    try:
        # create a new PDF object and import existing pages by re-creating the bytes
        # (FPDF doesn't support page import easily, so instead add a new page to the same pdf)
        pdf.add_page()
        bg_path = os.path.join(os.path.dirname(__file__), 'static', 'ledger_bg.jpg')
        if os.path.exists(bg_path):
            try:
                # Place the background image to cover the page (A4 width 210mm)
                pdf.image(bg_path, x=0, y=0, w=210)
            except Exception:
                # If image placement fails, show a simple title instead
                pdf.set_auto_page_break(auto=True, margin=15)
                pdf.set_font('Arial', 'B', 16)
                pdf.cell(0, 10, 'Daily Entry Sheet (background image load failed)', ln=True, align='C')
        else:
            pdf.set_font('Arial', 'B', 16)
            pdf.cell(0, 10, 'Daily Entry Sheet', ln=True, align='C')

        output = BytesIO()
        output.write(pdf.output(dest='S').encode('latin-1'))
        output.seek(0)
    except Exception:
        # Fallback to original output if anything goes wrong
        pass

    return send_file(
        output,
        download_name='finance_dues.pdf',
        as_attachment=True,
        mimetype='application/pdf',
    )


@app.route('/logout')
@login_required
def logout():
    session.clear()
    return redirect(url_for('login'))


if __name__ == '__main__':
    init_db()
    app.run(debug=True)
