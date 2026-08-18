import sqlite3
import io
import os
from flask import Flask, render_template_string, request, redirect, url_for, session, send_file, send_from_directory
from werkzeug.utils import secure_filename
import openpyxl

app = Flask(__name__)
app.secret_key = 'super_secret_full_finance_app_key'

# تحديد المسار المطلق لبيئة PythonAnywhere
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'webp'}
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# 1. إعداد قاعدة البيانات المحدثة
def init_db():
    db_path = os.path.join(BASE_DIR, 'finance.db')
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS accounts (
            code TEXT PRIMARY KEY
        )
    ''')
    
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS transactions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT NOT NULL,
            date TEXT NOT NULL,
            username TEXT NOT NULL,
            type TEXT NOT NULL,
            amount REAL NOT NULL,
            notes TEXT,
            image_path TEXT,
            FOREIGN KEY (code) REFERENCES accounts (code)
        )
    ''')
    conn.commit()
    conn.close()

init_db()

# 2. تصميم الواجهة (HTML + CSS)
HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>نظام المبيعات والمشتريات الحسابي</title>
    <style>
        :root {
            --primary: #2563eb;
            --success: #10b981;
            --danger: #ef4444;
            --warning: #f59e0b;
            --info: #06b6d4;
            --bg: #f8fafc;
            --card: #ffffff;
            --text: #0f172a;
        }

        body { 
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; 
            background-color: var(--bg); 
            color: var(--text);
            margin: 0; 
            padding: 15px; 
            display: flex;
            justify-content: center;
        }

        .container { 
            width: 100%;
            max-width: 1100px; 
            background: var(--card); 
            padding: 25px; 
            border-radius: 16px; 
            box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.05); 
        }

        h2, h3, h4 { margin-top: 0; color: var(--text); }

        .login-card { 
            max-width: 380px; 
            margin: 50px auto; 
            padding: 30px; 
            border-radius: 12px; 
            background: #ffffff;
            border: 1px solid #e2e8f0;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
            text-align: center;
        }

        .input-group {
            margin-bottom: 12px;
            text-align: right;
        }

        .input-group label {
            display: block;
            font-size: 13px;
            font-weight: 600;
            margin-bottom: 5px;
            color: #64748b;
        }

        input, select { 
            width: 100%;
            padding: 10px 12px; 
            border: 1px solid #cbd5e1; 
            border-radius: 8px; 
            font-size: 14px; 
            box-sizing: border-box;
            outline: none;
            background-color: #fff;
        }

        input:focus, select:focus {
            border-color: var(--primary);
            box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.15);
        }

        .btn { 
            padding: 10px 18px;
            background-color: var(--primary); 
            color: white; 
            border: none; 
            border-radius: 8px;
            font-size: 14px;
            font-weight: bold; 
            cursor: pointer; 
            text-decoration: none;
            display: inline-block;
            text-align: center;
        }

        .btn-success { background-color: var(--success); }
        .btn-danger { background-color: var(--danger); }
        .btn-excel { background-color: #059669; }
        .btn-print { background-color: #4f46e5; }
        .btn-sm { padding: 4px 8px; font-size: 11px; border-radius: 4px; }

        .header-bar { 
            display: flex; 
            justify-content: space-between; 
            align-items: center; 
            background-color: #f1f5f9;
            padding: 12px 20px;
            border-radius: 10px;
            margin-bottom: 20px; 
        }

        .stats-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
            gap: 12px;
            margin-bottom: 25px;
        }

        .stat-card {
            padding: 12px;
            border-radius: 12px;
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            text-align: center;
        }

        .stat-card.sales-cash { border-top: 4px solid var(--success); }
        .stat-card.sales-credit { border-top: 4px solid var(--info); }
        .stat-card.purchases-cash { border-top: 4px solid var(--danger); }
        .stat-card.purchases-credit { border-top: 4px solid var(--warning); }

        .stat-title { font-size: 12px; color: #64748b; font-weight: 600; }
        .stat-value { font-size: 18px; font-weight: bold; margin-top: 5px; }

        .form-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(160px, 1fr));
            gap: 12px;
            background: #f8fafc;
            padding: 18px;
            border-radius: 12px;
            border: 1px solid #f1f5f9;
            margin-bottom: 25px;
        }

        .search-box {
            background: #f0fdf4;
            border: 1px solid #bbf7d0;
            padding: 15px;
            border-radius: 12px;
            margin-bottom: 25px;
        }

        .table-responsive { overflow-x: auto; }

        table { 
            width: 100%; 
            border-collapse: collapse; 
            margin-top: 10px; 
            font-size: 14px; 
        }

        th, td { 
            padding: 12px; 
            text-align: center; 
            border-bottom: 1px solid #e2e8f0;
        }

        th { background-color: #f1f5f9; color: #475569; font-weight: 600; }
        tr:hover { background-color: #f8fafc; }

        .badge-type {
            padding: 4px 8px;
            border-radius: 6px;
            font-weight: bold;
            font-size: 12px;
            display: inline-block;
        }
        .type-sales-cash { background: #d1fae5; color: #065f46; }
        .type-sales-credit { background: #cffaff; color: #155e75; }
        .type-purchases-cash { background: #fee2e2; color: #991b1b; }
        .type-purchases-credit { background: #fef3c7; color: #92400e; }
        
        .action-link {
            font-size: 12px;
            text-decoration: none;
            margin: 0 2px;
            font-weight: bold;
        }
        .action-edit { color: var(--primary); }
        .action-delete { color: var(--danger); }

        .img-preview {
            width: 45px;
            height: 45px;
            object-fit: cover;
            border-radius: 6px;
            border: 1px solid #cbd5e1;
            cursor: pointer;
        }

        @media print {
            body { background: white; padding: 0; }
            .container { box-shadow: none; padding: 0; max-width: 100%; }
            .no-print, .form-grid, .search-box, .action-link, .btn { display: none !important; }
            .header-bar { background: transparent; border-bottom: 2px solid #000; padding: 10px 0; }
            .stats-grid { gap: 10px; margin-bottom: 15px; }
            .stat-card { border: 1px solid #ccc; border-top-width: 4px; padding: 10px; }
            table { border: 1px solid #000; }
            th, td { border: 1px solid #000; padding: 8px; }
            th { background-color: #eee !important; color: #000; }
            .img-preview { width: 80px; height: auto; }
        }
    </style>
</head>
<body>
    <div class="container">
        
        {% if not logged_in %}
            <div class="login-card">
                <h2>دخول نظام الحسابات</h2>
                <p style="color: #64748b; font-size: 13px;">أدخل رمز الحساب واسم المستخدم</p>
                {% if error %}<p style="color:red; font-size:13px;">{{ error }}</p>{% endif %}
                <form method="POST" action="/login">
                    <div class="input-group">
                        <label>رمز الحساب (4 أرقام)</label>
                        <input type="password" name="code" maxlength="4" pattern="[0-9]{4}" placeholder="1234" required autofocus>
                    </div>
                    <div class="input-group">
                        <label>اسم المستخدم</label>
                        <input type="text" name="username" placeholder="اسمك" required>
                    </div>
                    <button type="submit" class="btn" style="width: 100%;">دخول</button>
                </form>
            </div>

        {% else %}
            <div class="header-bar">
                <div>رمز الحساب: <strong>{{ account_code }}</strong> | المستخدم: <strong>{{ current_username }}</strong></div>
                <a href="/logout" class="btn btn-danger no-print" style="padding: 6px 12px; font-size: 12px;">تسجيل الخروج</a>
            </div>

            <!-- إجمالي حركة المبيعات والمشتريات -->
            <h3>ملخص حركة الحساب الإجمالي</h3>
            <div class="stats-grid">
                <div class="stat-card sales-cash">
                    <div class="stat-title">مبيعات نقدية</div>
                    <div class="stat-value" style="color: var(--success);">+{{ "%.2f"|format(totals.sales_cash) }}</div>
                </div>
                <div class="stat-card sales-credit">
                    <div class="stat-title">مبيعات آجلة</div>
                    <div class="stat-value" style="color: var(--info);">+{{ "%.2f"|format(totals.sales_credit) }}</div>
                </div>
                <div class="stat-card purchases-cash">
                    <div class="stat-title">مشتريات نقدية</div>
                    <div class="stat-value" style="color: var(--danger);">-{{ "%.2f"|format(totals.purchases_cash) }}</div>
                </div>
                <div class="stat-card purchases-credit">
                    <div class="stat-title">مشتريات آجلة</div>
                    <div class="stat-value" style="color: var(--warning);">-{{ "%.2f"|format(totals.purchases_credit) }}</div>
                </div>
            </div>

            <!-- نموذج إضافة أو تعديل معاملة -->
            <div class="no-print">
                <h3>{% if edit_item %}تعديل المعاملة{% else %}تسجيل معاملة جديدة{% endif %}</h3>
                <form method="POST" enctype="multipart/form-data" action="{% if edit_item %}/update-transaction/{{ edit_item[0] }}{% else %}/add-transaction{% endif %}" class="form-grid">
                    <div class="input-group">
                        <label>التاريخ</label>
                        <input type="date" name="date" value="{{ edit_item[2] if edit_item else '' }}" required>
                    </div>
                    <div class="input-group">
                        <label>نوع المعاملة</label>
                        <select name="type" required>
                            <option value="sales_cash" {% if edit_item and edit_item[4] == 'sales_cash' %}selected{% endif %}>مبيعات نقدية</option>
                            <option value="sales_credit" {% if edit_item and edit_item[4] == 'sales_credit' %}selected{% endif %}>مبيعات آجلة</option>
                            <option value="purchases_cash" {% if edit_item and edit_item[4] == 'purchases_cash' %}selected{% endif %}>مشتريات نقدية</option>
                            <option value="purchases_credit" {% if edit_item and edit_item[4] == 'purchases_credit' %}selected{% endif %}>مشتريات آجلة</option>
                        </select>
                    </div>
                    <div class="input-group">
                        <label>المبلغ</label>
                        <input type="number" step="0.01" name="amount" placeholder="0.00" value="{{ edit_item[5] if edit_item else '' }}" required>
                    </div>
                    <div class="input-group">
                        <label>ملاحظات (اسم العميل/المورد)</label>
                        <input type="text" name="notes" placeholder="تفاصيل المعاملة..." value="{{ edit_item[6] if edit_item else '' }}">
                    </div>
                    <div class="input-group">
                        <label>رفع صورة (فاتورة/إيصال)</label>
                        <input type="file" name="image" accept="image/*">
                    </div>
                    <button type="submit" class="btn btn-success" style="grid-column: 1 / -1;">
                        {% if edit_item %}حفظ التعديلات{% else %}حفظ المعاملة{% endif %}
                    </button>
                    {% if edit_item %}
                        <a href="/" class="btn" style="grid-column: 1 / -1; background-color: #64748b;">إلغاء التعديل</a>
                    {% endif %}
                </form>
            </div>

            <!-- تصفية وتقارير -->
            <div class="search-box">
                <h4 class="no-print" style="margin-bottom: 10px;">تصفية الحركات وتقارير المبيعات/المشتريات</h4>
                <form method="GET" action="/" class="no-print" style="display: flex; gap: 10px; align-items: flex-end; flex-wrap: wrap;">
                    <div class="input-group" style="margin-bottom: 0; flex: 1; min-width: 140px;">
                        <label>نوع الحركة</label>
                        <select name="search_type">
                            <option value="">كل الحركات</option>
                            <option value="sales_cash" {% if search_type == 'sales_cash' %}selected{% endif %}>مبيعات نقدية</option>
                            <option value="sales_credit" {% if search_type == 'sales_credit' %}selected{% endif %}>مبيعات آجلة</option>
                            <option value="purchases_cash" {% if search_type == 'purchases_cash' %}selected{% endif %}>مشتريات نقدية</option>
                            <option value="purchases_credit" {% if search_type == 'purchases_credit' %}selected{% endif %}>مشتريات آجلة</option>
                        </select>
                    </div>
                    <div class="input-group" style="margin-bottom: 0; flex: 1; min-width: 140px;">
                        <label>تاريخ محدد</label>
                        <input type="date" name="search_date" value="{{ search_date or '' }}">
                    </div>
                    <div class="input-group" style="margin-bottom: 0; flex: 1; min-width: 140px;">
                        <label>أو شهر محدد</label>
                        <input type="month" name="search_month" value="{{ search_month or '' }}">
                    </div>
                    <button type="submit" class="btn">تصفية</button>
                    <a href="/" class="btn" style="background-color: #64748b;">عرض الكل</a>
                    <a href="/export-excel?search_type={{ search_type or '' }}&search_date={{ search_date or '' }}&search_month={{ search_month or '' }}" class="btn btn-excel">تصدير Excel 📊</a>
                    <button type="button" onclick="window.print();" class="btn btn-print">طباعة التقرير 🖨️</button>
                </form>
            </div>

            <!-- جدول المعاملات -->
            <h3>سجل المعاملات</h3>
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>التاريخ</th>
                            <th>المستخدم</th>
                            <th>نوع الحركة</th>
                            <th>المبلغ</th>
                            <th>المرفق</th>
                            <th>ملاحظات</th>
                            <th class="no-print">الإجراءات</th>
                        </tr>
                    </thead>
                    <tbody>
                        {% for item in transactions %}
                        <tr>
                            <td>{{ item[2] }}</td>
                            <td><strong>{{ item[3] }}</strong></td>
                            <td>
                                {% if item[4] == 'sales_cash' %}
                                    <span class="badge-type type-sales-cash">مبيعات نقدية</span>
                                {% elif item[4] == 'sales_credit' %}
                                    <span class="badge-type type-sales-credit">مبيعات آجلة</span>
                                {% elif item[4] == 'purchases_cash' %}
                                    <span class="badge-type type-purchases-cash">مشتريات نقدية</span>
                                {% elif item[4] == 'purchases_credit' %}
                                    <span class="badge-type type-purchases-credit">مشتريات آجلة</span>
                                {% endif %}
                            </td>
                            <td style="font-weight: bold;">{{ "%.2f"|format(item[5]) }}</td>
                            <td>
                                {% if item[7] %}
                                    <a href="/uploads/{{ item[7] }}" target="_blank">
                                        <img src="/uploads/{{ item[7] }}" class="img-preview" alt="مرفق">
                                    </a>
                                {% else %}
                                    <span style="color: #cbd5e1;">بدون</span>
                                {% endif %}
                            </td>
                            <td>{{ item[6] or '-' }}</td>
                            <td class="no-print">
                                <a href="/edit-transaction/{{ item[0] }}" class="action-link action-edit">تعديل</a>
                                <a href="/delete-transaction/{{ item[0] }}" class="action-link action-delete" onclick="return confirm('هل أنت تأكد من الحذف؟');">حذف</a>
                            </td>
                        </tr>
                        {% else %}
                        <tr>
                            <td colspan="7" style="color: #94a3b8; padding: 20px;">لا توجد حركات مسجلة.</td>
                        </tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>
        {% endif %}

    </div>
</body>
</html>
'''

# 3. المسارات (Routes)
@app.route('/')
def index():
    account_code = session.get('account_code')
    current_username = session.get('username')
    search_type = request.args.get('search_type', '').strip()
    search_date = request.args.get('search_date', '').strip()
    search_month = request.args.get('search_month', '').strip()
    edit_id = request.args.get('edit_id')

    if account_code:
        db_path = os.path.join(BASE_DIR, 'finance.db')
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        
        # استعلام المجاميع
        cursor.execute('''
            SELECT 
                SUM(CASE WHEN type = 'sales_cash' THEN amount ELSE 0 END),
                SUM(CASE WHEN type = 'sales_credit' THEN amount ELSE 0 END),
                SUM(CASE WHEN type = 'purchases_cash' THEN amount ELSE 0 END),
                SUM(CASE WHEN type = 'purchases_credit' THEN amount ELSE 0 END)
            FROM transactions WHERE code = ?
        ''', (account_code,))
        row_totals = cursor.fetchone()
        totals = {
            'sales_cash': row_totals[0] or 0.0,
            'sales_credit': row_totals[1] or 0.0,
            'purchases_cash': row_totals[2] or 0.0,
            'purchases_credit': row_totals[3] or 0.0,
        }

        # بناء استعلام البحث
        query = 'SELECT * FROM transactions WHERE code = ?'
        params = [account_code]

        if search_type:
            query += ' AND type = ?'
            params.append(search_type)

        if search_date:
            query += ' AND date = ?'
            params.append(search_date)
        elif search_month:
            query += ' AND date LIKE ?'
            params.append(f"{search_month}%")

        query += ' ORDER BY date DESC, id DESC'
        cursor.execute(query, params)
        transactions = cursor.fetchall()

        edit_item = None
        if edit_id:
            cursor.execute('SELECT * FROM transactions WHERE id = ? AND code = ?', (edit_id, account_code))
            edit_item = cursor.fetchone()

        conn.close()
        
        return render_template_string(
            HTML_TEMPLATE, 
            logged_in=True, 
            account_code=account_code, 
            current_username=current_username, 
            transactions=transactions,
            totals=totals,
            search_type=search_type,
            search_date=search_date,
            search_month=search_month,
            edit_item=edit_item
        )

    return render_template_string(HTML_TEMPLATE, logged_in=False)

@app.route('/login', methods=['POST'])
def login():
    code = request.form.get('code', '').strip()
    username = request.form.get('username', '').strip()

    if len(code) != 4 or not code.isdigit() or not username:
        return render_template_string(HTML_TEMPLATE, logged_in=False, error="يرجى كتابة رمز من 4 أرقام واسم مستخدم!")

    db_path = os.path.join(BASE_DIR, 'finance.db')
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute('INSERT OR IGNORE INTO accounts (code) VALUES (?)', (code,))
    conn.commit()
    conn.close()

    session['account_code'] = code
    session['username'] = username

    return redirect(url_for('index'))

@app.route('/add-transaction', methods=['POST'])
def add_transaction():
    account_code = session.get('account_code')
    username = session.get('username')
    
    if not account_code:
        return redirect(url_for('index'))

    date = request.form.get('date')
    trans_type = request.form.get('type')
    amount = float(request.form.get('amount', 0))
    notes = request.form.get('notes', '')

    file = request.files.get('image')
    image_filename = None

    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        image_filename = f"{account_code}_{filename}"
        file.save(os.path.join(app.config['UPLOAD_FOLDER'], image_filename))

    db_path = os.path.join(BASE_DIR, 'finance.db')
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute('''
        INSERT INTO transactions (code, date, username, type, amount, notes, image_path)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    ''', (account_code, date, username, trans_type, amount, notes, image_filename))
    conn.commit()
    conn.close()

    return redirect(url_for('index'))

@app.route('/edit-transaction/<int:trans_id>')
def edit_transaction(trans_id):
    return redirect(url_for('index', edit_id=trans_id))

@app.route('/update-transaction/<int:trans_id>', methods=['POST'])
def update_transaction(trans_id):
    account_code = session.get('account_code')
    if not account_code:
        return redirect(url_for('index'))

    date = request.form.get('date')
    trans_type = request.form.get('type')
    amount = float(request.form.get('amount', 0))
    notes = request.form.get('notes', '')

    file = request.files.get('image')
    image_filename = None

    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        image_filename = f"{account_code}_{filename}"
        file.save(os.path.join(app.config['UPLOAD_FOLDER'], image_filename))

    db_path = os.path.join(BASE_DIR, 'finance.db')
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()

    if image_filename:
        cursor.execute('''
            UPDATE transactions 
            SET date=?, type=?, amount=?, notes=?, image_path=?
            WHERE id=? AND code=?
        ''', (date, trans_type, amount, notes, image_filename, trans_id, account_code))
    else:
        cursor.execute('''
            UPDATE transactions 
            SET date=?, type=?, amount=?, notes=?
            WHERE id=? AND code=?
        ''', (date, trans_type, amount, notes, trans_id, account_code))

    conn.commit()
    conn.close()

    return redirect(url_for('index'))

@app.route('/delete-transaction/<int:trans_id>')
def delete_transaction(trans_id):
    account_code = session.get('account_code')
    if account_code:
        db_path = os.path.join(BASE_DIR, 'finance.db')
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        cursor.execute('DELETE FROM transactions WHERE id=? AND code=?', (trans_id, account_code))
        conn.commit()
        conn.close()
    return redirect(url_for('index'))

@app.route('/uploads/<filename>')
def uploaded_file(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

@app.route('/export-excel')
def export_excel():
    account_code = session.get('account_code')
    if not account_code:
        return redirect(url_for('index'))

    search_type = request.args.get('search_type', '').strip()
    search_date = request.args.get('search_date', '').strip()
    search_month = request.args.get('search_month', '').strip()

    db_path = os.path.join(BASE_DIR, 'finance.db')
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()

    query = 'SELECT date, username, type, amount, notes FROM transactions WHERE code = ?'
    params = [account_code]

    if search_type:
        query += ' AND type = ?'
        params.append(search_type)

    if search_date:
        query += ' AND date = ?'
        params.append(search_date)
    elif search_month:
        query += ' AND date LIKE ?'
        params.append(f"{search_month}%")

    query += ' ORDER BY date DESC'
    cursor.execute(query, params)
    rows = cursor.fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "تقرير المبيعات والمشتريات"

    ws.append(["التاريخ", "المستخدم", "نوع الحركة", "المبلغ", "ملاحظات"])

    type_labels = {
        'sales_cash': 'مبيعات نقدية',
        'sales_credit': 'مبيعات آجلة',
        'purchases_cash': 'مشتريات نقدية',
        'purchases_credit': 'مشتريات آجلة'
    }

    for row in rows:
        row_list = list(row)
        row_list[2] = type_labels.get(row_list[2], row_list[2])
        ws.append(row_list)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"Sales_Purchases_Report_{account_code}.xlsx"
    )

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('index'))

if __name__ == '__main__':
    app.run(debug=True)