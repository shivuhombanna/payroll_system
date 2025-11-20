from flask import Flask, render_template, request, redirect, url_for, session, send_file, flash
import sqlite3, io
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, date
from functools import wraps

# Excel library
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

DB = 'payroll_v2.db'

def get_db():
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    cur = conn.cursor()
    cur.executescript('''
    CREATE TABLE IF NOT EXISTS admins (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE,
        password TEXT
    );
    CREATE TABLE IF NOT EXISTS employees (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        emp_id TEXT UNIQUE,
        name TEXT,
        email TEXT,
        phone TEXT,
        department TEXT,
        basic REAL DEFAULT 0,
        hra REAL DEFAULT 0,
        da REAL DEFAULT 0,
        allowance REAL DEFAULT 0,
        deductions REAL DEFAULT 0,
        pf REAL DEFAULT 0,
        tax REAL DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS attendance (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        employee_id INTEGER,
        date TEXT,
        status TEXT,
        FOREIGN KEY(employee_id) REFERENCES employees(id)
    );
    CREATE TABLE IF NOT EXISTS payrolls (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        employee_id INTEGER,
        year INTEGER,
        month INTEGER,
        basic REAL,
        hra REAL,
        da REAL,
        allowance REAL,
        deductions REAL,
        pf REAL,
        tax REAL,
        gross REAL,
        total_deductions REAL,
        net REAL,
        generated_at TEXT,
        FOREIGN KEY(employee_id) REFERENCES employees(id)
    );
    ''')
    cur.execute('SELECT * FROM admins WHERE username=?', ('nagaraj',))
    if not cur.fetchone():
        cur.execute('INSERT INTO admins (username,password) VALUES (?,?)',
                    ('nagaraj', generate_password_hash('nagaraj123')))
    conn.commit()
    conn.close()

app = Flask(__name__)
app.secret_key = 'change_this_secret_v2'

init_db()

def login_required(role):
    def decorator(f):
        @wraps(f)
        def wrapped(*args, **kwargs):
            if 'user' not in session or session.get('role') != role:
                return redirect(url_for('home'))
            return f(*args, **kwargs)
        return wrapped
    return decorator

@app.route('/')
def home():
    return render_template('home.html')

@app.route('/admin/login', methods=['GET','POST'])
def admin_login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        conn = get_db(); cur = conn.cursor()
        cur.execute('SELECT * FROM admins WHERE username=?', (username,))
        row = cur.fetchone()
        conn.close()
        if row and check_password_hash(row['password'], password):
            session['user'] = username
            session['role'] = 'admin'
            return redirect(url_for('admin_dashboard'))
        flash('Invalid credentials','danger')
    return render_template('admin_login.html')

@app.route('/admin/logout')
def admin_logout():
    session.clear(); return redirect(url_for('home'))

@app.route('/admin')
@login_required('admin')
def admin_dashboard():
    conn = get_db(); cur = conn.cursor()
    cur.execute('SELECT * FROM employees')
    employees = cur.fetchall()
    conn.close()
    return render_template('admin_dashboard.html', employees=employees)

@app.route('/admin/employee/add', methods=['GET','POST'])
@login_required('admin')
def add_employee():
    if request.method=='POST':
        emp_id = request.form['emp_id']
        name = request.form['name']
        email = request.form['email']
        phone = request.form['phone']
        department = request.form['department']
        basic = float(request.form.get('basic') or 0)
        hra = float(request.form.get('hra') or 0)
        da = float(request.form.get('da') or 0)
        allowance = float(request.form.get('allowance') or 0)
        deductions = float(request.form.get('deductions') or 0)
        pf = float(request.form.get('pf') or 0)
        tax = float(request.form.get('tax') or 0)
        conn = get_db(); cur = conn.cursor()
        try:
            cur.execute('INSERT INTO employees (emp_id,name,email,phone,department,basic,hra,da,allowance,deductions,pf,tax) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)',
                        (emp_id,name,email,phone,department,basic,hra,da,allowance,deductions,pf,tax))
            conn.commit()
        except Exception as e:
            flash('Error adding employee: '+str(e),'danger')
        conn.close()
        return redirect(url_for('admin_dashboard'))
    return render_template('add_employee.html')

@app.route('/admin/employee/edit/<int:id>', methods=['GET','POST'])
@login_required('admin')
def edit_employee(id):
    conn = get_db(); cur = conn.cursor()
    if request.method=='POST':
        cur.execute('UPDATE employees SET emp_id=?,name=?,email=?,phone=?,department=?,basic=?,hra=?,da=?,allowance=?,deductions=?,pf=?,tax=? WHERE id=?',
                    (request.form['emp_id'],request.form['name'],request.form['email'],request.form['phone'],request.form['department'],
                     float(request.form.get('basic') or 0), float(request.form.get('hra') or 0), float(request.form.get('da') or 0),
                     float(request.form.get('allowance') or 0), float(request.form.get('deductions') or 0), float(request.form.get('pf') or 0),
                     float(request.form.get('tax') or 0), id))
        conn.commit(); conn.close()
        return redirect(url_for('admin_dashboard'))
    cur.execute('SELECT * FROM employees WHERE id=?', (id,))
    emp = cur.fetchone(); conn.close()
    return render_template('edit_employee.html', emp=emp)

@app.route('/admin/employee/delete/<int:id>')
@login_required('admin')
def delete_employee(id):
    conn = get_db(); cur = conn.cursor()
    cur.execute('DELETE FROM employees WHERE id=?', (id,))
    conn.commit(); conn.close()
    return redirect(url_for('admin_dashboard'))

@app.route('/admin/generate_payroll/<int:emp_id>', methods=['GET','POST'])
@login_required('admin')
def generate_payroll(emp_id):
    conn = get_db(); cur = conn.cursor()
    cur.execute('SELECT * FROM employees WHERE id=?', (emp_id,))
    emp = cur.fetchone()
    if request.method=='POST':
        year = int(request.form['year']); month = int(request.form['month'])
        basic = float(request.form.get('basic') or emp['basic'] or 0)
        hra = float(request.form.get('hra') or emp['hra'] or 0)
        da = float(request.form.get('da') or emp['da'] or 0)
        allowance = float(request.form.get('allowance') or emp['allowance'] or 0)
        deductions = float(request.form.get('deductions') or emp['deductions'] or 0)
        pf = float(request.form.get('pf') or emp['pf'] or 0)
        tax = float(request.form.get('tax') or emp['tax'] or 0)
        gross = basic + hra + da + allowance
        total_deductions = round(deductions + pf + tax,2)
        net = round(gross - total_deductions,2)
        cur.execute('INSERT INTO payrolls (employee_id,year,month,basic,hra,da,allowance,deductions,pf,tax,gross,total_deductions,net,generated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
                    (emp_id,year,month,basic,hra,da,allowance,deductions,pf,tax,gross,total_deductions,net, datetime.now().isoformat()))
        conn.commit()
        conn.close()
        flash('Payroll generated for %s - %s/%s' % (emp['name'], month, year), 'success')
        return redirect(url_for('admin_dashboard'))
    conn.close()
    return render_template('generate_payroll.html', emp=emp, today=date.today())

@app.route('/admin/reports')
@login_required('admin')
def reports():
    conn = get_db(); cur = conn.cursor()
    cur.execute('SELECT year,month, COUNT(*) as count, SUM(net) as total_net FROM payrolls GROUP BY year,month ORDER BY year DESC,month DESC')
    rows = cur.fetchall(); conn.close()
    return render_template('reports.html', rows=rows)

@app.route('/employee/login', methods=['GET','POST'])
def employee_login():
    if request.method=='POST':
        emp_id = request.form['emp_id']; email = request.form['email']
        conn = get_db(); cur = conn.cursor()
        cur.execute('SELECT * FROM employees WHERE emp_id=? AND email=?', (emp_id,email))
        emp = cur.fetchone(); conn.close()
        if emp:
            session['user'] = emp['emp_id']; session['role'] = 'employee'; session['emp_db_id'] = emp['id']
            return redirect(url_for('employee_dashboard'))
        flash('Invalid credentials','danger')
    return render_template('employee_login.html')

@app.route('/employee/logout')
def employee_logout():
    session.clear(); return redirect(url_for('home'))

# ---------------------------------------------------------
# UPDATED EMPLOYEE DASHBOARD WITH ATTENDANCE-SALARY LOGIC
# ---------------------------------------------------------

@app.route('/employee', methods=['GET','POST'])
@login_required('employee')
def employee_dashboard():
    emp_id = session.get('emp_db_id')
    conn = get_db(); cur = conn.cursor()
    message = None

    # Mark attendance
    if request.method=='POST':
        today_str = date.today().isoformat()
        cur.execute('SELECT * FROM attendance WHERE employee_id=? AND date=?', (emp_id, today_str))
        if not cur.fetchone():
            cur.execute('INSERT INTO attendance (employee_id,date,status) VALUES (?,?,?)',
                        (emp_id, today_str, 'Present'))
            conn.commit()
            message = 'Attendance marked for today'
        else:
            message = 'You have already marked attendance for today'

    # Employee data
    cur.execute('SELECT * FROM employees WHERE id=?', (emp_id,))
    emp = cur.fetchone()

    # Payslips
    cur.execute('SELECT id,year,month,net FROM payrolls WHERE employee_id=? ORDER BY year DESC, month DESC LIMIT 6', (emp_id,))
    pays = cur.fetchall()

    # Worked days count
    cur.execute('SELECT COUNT(*) as days FROM attendance WHERE employee_id=? AND strftime("%Y-%m", date)=?',
                (emp_id, date.today().strftime('%Y-%m')))
    days = cur.fetchone()['days']

    # Recent attendance
    cur.execute('SELECT * FROM attendance WHERE employee_id=? ORDER BY date DESC LIMIT 12', (emp_id,))
    attendance_records = cur.fetchall()

    # Get last payroll for attendance-salary calculation
    cur.execute('SELECT net FROM payrolls WHERE employee_id=? ORDER BY year DESC, month DESC LIMIT 1', (emp_id,))
    latest_pay = cur.fetchone()

    attendance_salary = None
    if latest_pay:
        # avoid division by zero
        try:
            per_day_salary = float(latest_pay['net']) / 26
            attendance_salary = round(per_day_salary * days, 2)
        except Exception:
            attendance_salary = None

    conn.close()

    return render_template('employee_dashboard.html',
                           emp=emp,
                           pays=pays,
                           worked_days=days,
                           attendance_records=attendance_records,
                           attendance_salary=attendance_salary,
                           message=message)

@app.route('/employee/profile', methods=['GET','POST'])
@login_required('employee')
def employee_profile():
    emp_id = session.get('emp_db_id')
    conn = get_db(); cur = conn.cursor()
    if request.method=='POST':
        cur.execute('UPDATE employees SET phone=?, email=? WHERE id=?',
                    (request.form['phone'], request.form['email'], emp_id))
        conn.commit()
    cur.execute('SELECT * FROM employees WHERE id=?', (emp_id,))
    emp = cur.fetchone(); conn.close()
    return render_template('employee_profile.html', emp=emp)

@app.route('/employee/payslip/<int:pay_id>')
@login_required('employee')
def download_payslip(pay_id):
    conn = get_db(); cur = conn.cursor()
    cur.execute('SELECT p.*, e.name, e.emp_id FROM payrolls p JOIN employees e ON p.employee_id=e.id WHERE p.id=?', (pay_id,))
    pay = cur.fetchone(); conn.close()
    if not pay:
        return 'Not found', 404
    content = f"""Payslip for {pay['name']} ({pay['emp_id']})
Month: {pay['month']}/{pay['year']}
Basic: {pay['basic']}
HRA: {pay['hra']}
DA: {pay['da']}
Allowance: {pay['allowance']}
Gross: {pay['gross']}
Deductions: {pay['deductions']}
PF: {pay['pf']}
Tax: {pay['tax']}
Total Deductions: {pay['total_deductions']}
Net Salary: {pay['net']}
Generated at: {pay['generated_at']}
"""
    return send_file(io.BytesIO(content.encode()), as_attachment=True,
                     download_name=f"payslip_{pay['emp_id']}_{pay['month']}_{pay['year']}.txt",
                     mimetype='text/plain')

# --------------------------
# Attendance-based payslip (Excel .xlsx)
# --------------------------
@app.route('/employee/payslip/attendance')
@login_required('employee')
def attendance_payslip():
    emp_db_id = session.get('emp_db_id')
    conn = get_db(); cur = conn.cursor()

    # Employee info
    cur.execute('SELECT id, name, emp_id FROM employees WHERE id=?', (emp_db_id,))
    emp = cur.fetchone()
    if not emp:
        conn.close()
        return 'Employee not found', 404

    # Get last generated payroll to determine per-day net salary
    cur.execute('SELECT net, year, month FROM payrolls WHERE employee_id=? ORDER BY year DESC, month DESC LIMIT 1', (emp_db_id,))
    latest_pay = cur.fetchone()

    # Count worked days in current month
    today = date.today()
    ym = today.strftime('%Y-%m')
    cur.execute('SELECT COUNT(*) as days FROM attendance WHERE employee_id=? AND strftime("%Y-%m", date)=?', (emp_db_id, ym))
    days_row = cur.fetchone()
    worked_days = days_row['days'] if days_row else 0

    # Fetch attendance records for current month
    cur.execute('SELECT date, status FROM attendance WHERE employee_id=? AND strftime("%Y-%m", date)=? ORDER BY date ASC', (emp_db_id, ym))
    attendance_rows = cur.fetchall()

    # Fetch last 6 payrolls for reference
    cur.execute('SELECT year,month,net FROM payrolls WHERE employee_id=? ORDER BY year DESC, month DESC LIMIT 6', (emp_db_id,))
    payroll_rows = cur.fetchall()

    if not latest_pay or (latest_pay and latest_pay['net'] is None):
        conn.close()
        flash('No payroll record found to compute per-day salary. Ask admin to generate a payroll at least once.', 'danger')
        return redirect(url_for('employee_dashboard'))

    # Calculate attendance-based pay
    try:
        per_day_salary = float(latest_pay['net']) / 26  # change 26 if needed
        attendance_salary = round(per_day_salary * worked_days, 2)
    except Exception:
        conn.close()
        flash('Error calculating attendance salary.', 'danger')
        return redirect(url_for('employee_dashboard'))

    # Build Excel workbook with openpyxl
    wb = Workbook()
    ws_summary = wb.active
    ws_summary.title = "Summary"

    # Summary headers + values
    summary_items = [
        ("Employee Name", emp['name']),
        ("Employee ID", emp['emp_id']),
        ("Payslip Month", f"{today.month}/{today.year}"),
        ("Reference Payroll (month/year)", f"{latest_pay['month']}/{latest_pay['year']}"),
        ("Reference Net (last payroll)", float(latest_pay['net'])),
        ("Per-day salary (based on last net)", float(f"{per_day_salary:.2f}")),
        ("Worked days (this month)", int(worked_days)),
        ("Attendance Salary (earned)", float(f"{attendance_salary:.2f}")),
        ("Generated at", datetime.now().isoformat())
    ]

    for r, (k, v) in enumerate(summary_items, start=1):
        ws_summary.cell(row=r, column=1, value=k)
        ws_summary.cell(row=r, column=2, value=v)

    # Autosize summary columns (simple)
    for col in (1, 2):
        ws_summary.column_dimensions[get_column_letter(col)].width = 25 if col == 1 else 35

    # Attendance sheet
    ws_att = wb.create_sheet(title="Attendance")
    ws_att.append(["Date", "Status"])
    for a in attendance_rows:
        ws_att.append([a['date'], a['status']])

    # Payroll history sheet
    ws_pay = wb.create_sheet(title="Payroll History")
    ws_pay.append(["Year", "Month", "Net"])
    for p in payroll_rows:
        ws_pay.append([p['year'], p['month'], p['net']])

    # Autosize a few columns in these sheets
    for ws in (ws_att, ws_pay):
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 18

    # Save to BytesIO
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    conn.close()

    filename = f"attendance_payslip_{emp['emp_id']}_{today.month}_{today.year}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

if __name__=='__main__':
    app.run(debug=True, host='0.0.0.0')
