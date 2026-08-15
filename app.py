import sqlite3
import io
import os
from flask import Flask, render_template_string, request, redirect, url_for, session, send_file, send_from_directory
from werkzeug.utils import secure_filename
import openpyxl

app = Flask(__name__)
app.secret_key = 'super_secret_full_finance_app_key'

# مجلد حفظ الصور المرفوعة
UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'webp'}
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# 1. إعداد قاعدة البيانات
def init_db():
    conn = sqlite3.connect('finance.db')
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
            income REAL NOT NULL,
            expense REAL NOT NULL,
            net REAL NOT NULL,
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
    <title>نظام الحسابات المالية المتكامل</title>
    <style>
        :root {
            --primary: #2563eb;
            --success: #10b981;
            --danger: #ef4444;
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
            max-width: 1050px; 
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

        input { 
            width: 100%;
            padding: 10px 12px; 
            border: 1px solid #cbd5e1; 
            border-radius: 8px; 
            font-size: 14px; 
            box-sizing: border-box;
            outline: none;
        }

        input:focus {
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
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 15px;
            margin-bottom: 25px;
        }

        .stat-card {
            padding: 15px;
            border-radius: 12px;
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            text-align: center;
        }

        .stat-card.income { border-top: 4px solid var(--success); }
        .stat-card.expense { border-top: 4px solid var(--danger); }
        .stat-card.net { border-top: 4px solid var(--primary); }

        .stat-title { font-size: 13px; color: #64748b; font-weight: 600; }
        .stat-value { font-size: 20px; font-weight: bold; margin-top: 5px; }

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

        .badge-income { color: var(--success); font-weight: bold; }
        .badge-expense { color: var(--danger); font-weight: bold; }
        .badge-net { color: var(--primary); font-weight: bold; background: #eff6ff; padding: 4px 8px; border-radius: 6px; }
        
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

            <!-- إجمالي الحساب -->
            <h3>ملخص الحساب الإجمالي</h3>
            <div class="stats-grid">
                <div class="stat-card income">
                    <div class="stat-title">إجمالي الدخل الكلي</div>
                    <div class="stat-value" style="color: var(--success);">+{{ "%.2f"|format(total_all.income) }}</div>
                </div>
                <div class="stat-card expense">
                    <div class="stat-title">إجمالي المسحوبات الكلي</div>
                    <div class="stat-value" style="color: var(--danger);">-{{ "%.2f"|format(total_all.expense) }}</div>
                </div>
                <div class="stat-card net">
                    <div class="stat-title">الصافي المتبقي الكلي</div>
                    <div class="stat-value" style="color: var(--primary);">{{ "%.2f"|format(total_all.net) }}</div>
                </div>
            </div>

            <!-- نموذج إضافة أو تعديل معاملة مع رفع صورة -->
            <div class="no-print">
                <h3>{% if edit_item %}تعديل المعاملة المالية{% else %}إضافة معاملة جديدة{% endif %}</h3>
                <form method="POST" enctype="multipart/form-data" action="{% if edit_item %}/update-transaction/{{ edit_item[0] }}{% else %}/add-transaction{% endif %}" class="form-grid">
                    <div class="input-group">
                        <label>التاريخ</label>
                        <input type="date" name="date" value="{{ edit_item[2] if edit_item else '' }}" required>
                    </div>
                    <div class="input-group">
                        <label>كم دخل اليوم (الدخل)</label>
                        <input type="number" step="0.01" name="income" placeholder="0.00" value="{{ edit_item[4] if edit_item else '0' }}" required>
                    </div>
                    <div class="input-group">
                        <label>كم سحب (المسحوبات)</label>
                        <input type="number" step="0.01" name="expense" placeholder="0.00" value="{{ edit_item[5] if edit_item else '0' }}" required>
                    </div>
                    <div class="input-group">
                        <label>ملاحظات</label>
                        <input type="text" name="notes" placeholder="اختياري..." value="{{ edit_item[7] if edit_item else '' }}">
                    </div>
                    <div class="input-group">
                        <label>رفع صورة (إيصال/فاتورة)</label>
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

            <!-- بحث وتصفية -->
            <div class="search-box">
                <h4 class="no-print" style="margin-bottom: 10px;">بحث وتصفية وتصدير</h4>
                <form method="GET" action="/" class="no-print" style="display: flex; gap: 10px; align-items: flex-end; flex-wrap: wrap;">
                    <div class="input-group" style="margin-bottom: 0; flex: 1; min-width: 160px;">
                        <label>تاريخ محدد</label>
                        <input type="date" name="search_date" value="{{ search_date or '' }}">
                    </div>
                    <div class="input-group" style="margin-bottom: 0; flex: 1; min-width: 160px;">
                        <label>أو شهر محدد</label>
                        <input type="month" name="search_month" value="{{ search_month or '' }}">
                    </div>
                    <button type="submit" class="btn">تصفية</button>
                    <a href="/" class="btn" style="background-color: #64748b;">عرض الكل</a>
                    <a href="/export-excel?search_date={{ search_date or '' }}&search_month={{ search_month or '' }}" class="btn btn-excel">تصدير Excel 📊</a>
                    <button type="button" onclick="window.print();" class="btn btn-print">طباعة التقرير 🖨️</button>
                </form>

                {% if search_date or search_month %}
                    <div style="margin-top: 15px; background: white; padding: 10px; border-radius: 8px; border: 1px solid #bbf7d0;">
                        <strong>نتيجة التصفية المحدد:</strong> 
                        الدخل: <span class="badge-income">+{{ "%.2f"|format(total_filtered.income) }}</span> | 
                        المسحوبات: <span class="badge-expense">-{{ "%.2f"|format(total_filtered.expense) }}</span> | 
                        الصافي: <span class="badge-net">{{ "%.2f"|format(total_filtered.net) }}</span>
                    </div>
                {% endif %}
            </div>

            <!-- جدول المعاملات -->
            <h3>سجل المعاملات</h3>
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>التاريخ</th>
                            <th>المستخدم</th>
                            <th>كم دخل اليوم</th>
                            <th>كم سحب</th>
                            <th>الصافي</th>
                            <th>الصورة / المرفق</th>
                            <th>ملاحظات</th>
                            <th class="no-print">الإجراءات</th>
                        </tr>
                    </thead>
                    <tbody>
                        {% for item in transactions %}
                        <tr>
                            <td>{{ item[2] }}</td>
                            <td><strong>{{ item[3] }}</strong></td>
                            <td class="badge-income">+{{ "%.2f"|format(item[4]) }}</td>
                            <td class="badge-expense">-{{ "%.2f"|format(item[5]) }}</td>
                            <td><span class="badge-net">{{ "%.2f"|format(item[6]) }}</span></td>
                            <td>
                                {% if item[8] %}
                                    <a href="/uploads/{{ item[8] }}" target="_blank">
                                        <img src="/uploads/{{ item[8] }}" class="img-preview" alt="مرفق">
                                    </a>
                                    <br>
                                    <a href="/print-image/{{ item[8] }}" target="_blank" class="btn btn-sm btn-print no-print" style="margin-top:4px;">طباعة الصورة 🖨️</a>
                                {% else %}
                                    <span style="color: #cbd5e1;">بدون صورة</span>
                                {% endif %}
                            </td>
                            <td>{{ item[7] or '-' }}</td>
                            <td class="no-print">
                                <a href="/edit-transaction/{{ item[0] }}" class="action-link action-edit">تعديل</a>
                                <a href="/delete-transaction/{{ item[0] }}" class="action-link action-delete" onclick="return confirm('هل أنت تأكد من حذف هذه المعاملة؟');">حذف</a>
                            </td>
                        </tr>
                        {% else %}
                        <tr>
                            <td colspan="8" style="color: #94a3b8; padding: 20px;">لا توجد معاملات مسجلة.</td>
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
    search_date = request.args.get('search_date', '').strip()
    search_month = request.args.get('search_month', '').strip()
    edit_id = request.args.get('edit_id')

    if account_code:
        conn = sqlite3.connect('finance.db')
        cursor = conn.cursor()
        
        cursor.execute('SELECT SUM(income), SUM(expense), SUM(net) FROM transactions WHERE code = ?', (account_code,))
        all_row = cursor.fetchone()
        total_all = {'income': all_row[0] or 0.0, 'expense': all_row[1] or 0.0, 'net': all_row[2] or 0.0}

        query = 'SELECT * FROM transactions WHERE code = ?'
        params = [account_code]

        if search_date:
            query += ' AND date = ?'
            params.append(search_date)
        elif search_month:
            query += ' AND date LIKE ?'
            params.append(f"{search_month}%")

        query += ' ORDER BY date DESC, id DESC'
        cursor.execute(query, params)
        transactions = cursor.fetchall()

        if search_date or search_month:
            filter_query = query.replace('SELECT *', 'SELECT SUM(income), SUM(expense), SUM(net)')
            cursor.execute(filter_query, params)
            f_row = cursor.fetchone()
            total_filtered = {'income': f_row[0] or 0.0, 'expense': f_row[1] or 0.0, 'net': f_row[2] or 0.0}
        else:
            total_filtered = total_all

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
            total_all=total_all,
            total_filtered=total_filtered,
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

    conn = sqlite3.connect('finance.db')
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
    income = float(request.form.get('income', 0))
    expense = float(request.form.get('expense', 0))
    notes = request.form.get('notes', '')
    net = income - expense

    # معالجة رفع الصورة
    file = request.files.get('image')
    image_filename = None

    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        image_filename = f"{account_code}_{filename}"
        file.save(os.path.join(app.config['UPLOAD_FOLDER'], image_filename))

    conn = sqlite3.connect('finance.db')
    cursor = conn.cursor()
    cursor.execute('''
        INSERT INTO transactions (code, date, username, income, expense, net, notes, image_path)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    ''', (account_code, date, username, income, expense, net, notes, image_filename))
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
    income = float(request.form.get('income', 0))
    expense = float(request.form.get('expense', 0))
    notes = request.form.get('notes', '')
    net = income - expense

    file = request.files.get('image')
    image_filename = None

    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        image_filename = f"{account_code}_{filename}"
        file.save(os.path.join(app.config['UPLOAD_FOLDER'], image_filename))

    conn = sqlite3.connect('finance.db')
    cursor = conn.cursor()

    if image_filename:
        cursor.execute('''
            UPDATE transactions 
            SET date=?, income=?, expense=?, net=?, notes=?, image_path=?
            WHERE id=? AND code=?
        ''', (date, income, expense, net, notes, image_filename, trans_id, account_code))
    else:
        cursor.execute('''
            UPDATE transactions 
            SET date=?, income=?, expense=?, net=?, notes=?
            WHERE id=? AND code=?
        ''', (date, income, expense, net, notes, trans_id, account_code))

    conn.commit()
    conn.close()

    return redirect(url_for('index'))

@app.route('/delete-transaction/<int:trans_id>')
def delete_transaction(trans_id):
    account_code = session.get('account_code')
    if account_code:
        conn = sqlite3.connect('finance.db')
        cursor = conn.cursor()
        cursor.execute('DELETE FROM transactions WHERE id=? AND code=?', (trans_id, account_code))
        conn.commit()
        conn.close()
    return redirect(url_for('index'))

@app.route('/uploads/<filename>')
def uploaded_file(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

# صفحة مخصصة لطباعة الصورة بمفردها تلقائياً
@app.route('/print-image/<filename>')
def print_image(filename):
    html = f'''
    <!DOCTYPE html>
    <html lang="ar" dir="rtl">
    <head>
        <title>طباعة المرفق</title>
        <style>
            body {{ text-align: center; margin: 20px; font-family: sans-serif; }}
            img {{ max-width: 90%; height: auto; border: 1px solid #000; margin-top: 15px; }}
        </style>
    </head>
    <body onload="window.print()">
        <h2>مرفق المعاملة المالية</h2>
        <img src="/uploads/{filename}" alt="صورة المرفق">
    </body>
    </html>
    '''
    return render_template_string(html)

@app.route('/export-excel')
def export_excel():
    account_code = session.get('account_code')
    if not account_code:
        return redirect(url_for('index'))

    search_date = request.args.get('search_date', '').strip()
    search_month = request.args.get('search_month', '').strip()

    conn = sqlite3.connect('finance.db')
    cursor = conn.cursor()

    query = 'SELECT date, username, income, expense, net, notes FROM transactions WHERE code = ?'
    params = [account_code]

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
    ws.title = "تقرير الحسابات"

    ws.append(["التاريخ", "المستخدم", "كم دخل اليوم", "كم سحب", "الصافي", "ملاحظات"])

    for row in rows:
        ws.append(list(row))

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"Finance_Report_{account_code}.xlsx"
    )

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('index'))

if __name__ == '__main__':
    app.run(debug=True)