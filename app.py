from flask import Flask, render_template, request, redirect, session, send_file
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import pandas as pd
from datetime import date
from datetime import datetime
app = Flask(__name__)
app.secret_key = "secret123"

# ======================
# Google Sheets
# ======================
scope = [
    "https://spreadsheets.google.com/feeds",
    "https://www.googleapis.com/auth/drive"
]

creds = ServiceAccountCredentials.from_json_keyfile_name("credentials.json", scope)
client = gspread.authorize(creds)

url = "https://docs.google.com/spreadsheets/d/1vClyD6Pn5OaciAtC74pNvmxuDrr4Qn2p8BDOyqlik2Y/edit"

users_sheet = client.open_by_url(url).worksheet("users")
customers_sheet = client.open_by_url(url).worksheet("customers")
suppliers_sheet = client.open_by_url(url).worksheet("suppliers")
transactions_sheet = client.open_by_url(url).worksheet("transactions")
payments_sheet = client.open_by_url(url).worksheet("payments")

# ======================
# Login (🔥 تم إضافة role)
# ======================
@app.route('/', methods=['GET','POST'])
def login():
    if request.method == 'POST':
        u = request.form.get('username','').strip()
        p = request.form.get('password','').strip()

        for row in users_sheet.get_all_records():
            if str(row['username']).strip() == u and str(row['password']).strip() == p:
                session['user'] = u
                session['role'] = row.get('role','user')  # 🔥 مهم
                return redirect('/dashboard')

        return render_template('login.html', error="❌ بيانات غلط")

    return render_template('login.html')

# ======================
# Dashboard
# ======================
@app.route('/dashboard')
def dashboard():
    if 'user' not in session:
        return redirect('/')

    customers = customers_sheet.get_all_records()
    suppliers = suppliers_sheet.get_all_records()
    transactions = transactions_sheet.get_all_records()
    payments = payments_sheet.get_all_records()

    # 🔥 القديم
    customer_total = 0
    supplier_total = 0

    for t in transactions:
        try:
            total = float(t.get('total', 0))
        except:
            total = 0

        t_type = str(t.get('type','')).strip().lower()

        if 'customer' in t_type or 'عميل' in t_type:
            customer_total += total
        elif 'supplier' in t_type or 'مورد' in t_type:
            supplier_total += total

    # 🔥 الجديد (الكاش)
    total_in = 0
    total_out = 0
    methods = {}

    for p in payments:
        amount = float(p.get('amount', 0))
        method = p.get('method', 'غير محدد')

        if p.get('type') == 'customer':
            total_in += amount
        else:
            total_out += amount

        methods[method] = methods.get(method, 0) + amount

    net = total_in - total_out

    return render_template(
        'dashboard.html',
        user=session['user'],

        # القديم
        total_customers=len(customers),
        total_suppliers=len(suppliers),
        customer_total=customer_total,
        supplier_total=supplier_total,

        # الجديد
        total_in=total_in,
        total_out=total_out,
        net=net,
        methods=methods
    )
# ======================
# Transactions
# ======================
import pandas as pd
from io import BytesIO
from flask import send_file, redirect, request, render_template, session

# ... (بقية التعريفات الخاصة بـ Flask و Google Sheets) ...

@app.route('/transactions', methods=['GET','POST'])
def transactions():
    customers = customers_sheet.get_all_records()
    suppliers = suppliers_sheet.get_all_records()

    if request.method == 'POST':
        acc_type = request.form.get('type')
        selected_name = request.form.get('name')
        product = request.form.get('product')
        quantity_raw = request.form.get('quantity', 0)
        price_raw = request.form.get('price', 0)
        op_date = request.form.get('date')

        q = float(quantity_raw or 0)
        p = float(price_raw or 0)
        total = q * p

        # 1- تعديل المقاسات ليتم الفصل بينها بـ /
        sizes = request.form.getlist('size')
        sizes_str = " / ".join(sizes) if sizes else "-"

        if selected_name:
            transactions_sheet.append_row([
                acc_type, selected_name, product, sizes_str, q, p, total, op_date
            ])

        return redirect('/transactions')

    data = transactions_sheet.get_all_records()
    # إضافة index يبدأ من 2 (لأن الصف الأول عناوين)
    for i, row in enumerate(data):
        row['index'] = i + 2 

    return render_template(
        'transactions.html',
        customers=customers,
        suppliers=suppliers,
        data=data,
        current_date=date.today().strftime('%Y-%m-%d')
    )

# 2- كود الحذف (تأكد من وجوده)
@app.route('/delete_transaction/<int:index>')
def delete_transaction(index):
    if session.get('role') == 'admin':
        transactions_sheet.delete_rows(index)
    return redirect('/transactions')

# 3- كود تنزيل الإكسل
@app.route('/export_transactions')
def export_transactions():
    data = transactions_sheet.get_all_records()
    df = pd.DataFrame(data)
    
    output = BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Transactions')
    
    output.seek(0)
    return send_file(output, 
                     download_name="transactions.xlsx", 
                     as_attachment=True)##===========
# ======================
# Customers
# ======================
@app.route('/customers', methods=['GET','POST'])
def customers():
    if 'user' not in session:
        return redirect('/')

    # ➕ إضافة عميل
    if request.method == 'POST':
        customers_sheet.append_row([
            request.form.get('name'),
            request.form.get('phone'),
            request.form.get('total')
        ])
        return redirect('/customers')

    data = customers_sheet.get_all_records()

    # 🔥 إضافة index لكل صف
    for i, row in enumerate(data):
        row['index'] = i

    return render_template(
        'customers.html',
        data=data,
        role=session.get('role')
    )


# ======================
# 🗑️ حذف عميل
# ======================
@app.route('/delete_customer/<int:row_index>')
def delete_customer(row_index):
    if session.get('role') != 'admin':
        return "❌ غير مسموح"

    customers_sheet.delete_rows(row_index + 2)
    return redirect('/customers')


# ======================
# ✏️ تعديل عميل
# ======================
@app.route('/edit_customer/<int:row_index>', methods=['GET','POST'])
def edit_customer(row_index):
    if session.get('role') != 'admin':
        return "❌ غير مسموح"

    data = customers_sheet.get_all_records()
    customer = data[row_index]

    if request.method == 'POST':
        customers_sheet.update(f"A{row_index+2}:C{row_index+2}", [[
            request.form.get('name'),
            request.form.get('phone'),
            request.form.get('total')
        ]])
        return redirect('/customers')

    return render_template('edit_customer.html', c=customer)

# ======================
# Suppliers
# ======================
# ======================
# الموردين
# ======================
@app.route('/suppliers', methods=['GET','POST'])
def suppliers():
    if 'user' not in session:
        return redirect('/')

    # ➕ إضافة مورد
    if request.method == 'POST':
        suppliers_sheet.append_row([
            request.form.get('name'),
            request.form.get('phone'),
            request.form.get('total')
        ])
        return redirect('/suppliers')

    data = suppliers_sheet.get_all_records()

    # 🔥 إضافة index لكل صف
    for i, row in enumerate(data):
        row['index'] = i

    return render_template(
        'suppliers.html',
        data=data,
        role=session.get('role')
    )


# ======================
# 🗑️ حذف مورد
# ======================
@app.route('/delete_supplier/<int:row_index>')
def delete_supplier(row_index):
    if session.get('role') != 'admin':
        return "❌ غير مسموح"

    suppliers_sheet.delete_rows(row_index + 2)
    return redirect('/suppliers')


# ======================
# ✏️ تعديل مورد
# ======================
@app.route('/edit_supplier/<int:row_index>', methods=['GET','POST'])
def edit_supplier(row_index):
    if session.get('role') != 'admin':
        return "❌ غير مسموح"

    data = suppliers_sheet.get_all_records()
    supplier = data[row_index]

    if request.method == 'POST':
        suppliers_sheet.update(f"A{row_index+2}:C{row_index+2}", [[
            request.form.get('name'),
            request.form.get('phone'),
            request.form.get('total')
        ]])
        return redirect('/suppliers')

    return render_template('edit_supplier.html', s=supplier)
# Payments
# ======================
from datetime import datetime # تأكد أن السطر ده موجود فوق خالص

@app.route('/payments', methods=['GET','POST'])
def payments():
    # 1. سحب البيانات من الشيتات
    customers = customers_sheet.get_all_records()
    suppliers = suppliers_sheet.get_all_records()
    all_data = payments_sheet.get_all_records()
    
    # 2. إضافة الـ index لكل صف (للحذف)
    for i, row in enumerate(all_data):
        row['index'] = i + 2 

    # 3. التعامل مع إضافة سداد جديد
    if request.method == 'POST':
        payments_sheet.append_row([
            request.form.get('type'),
            request.form.get('name'),
            request.form.get('method'),
            request.form.get('amount'),
            request.form.get('date')
        ])
        return redirect('/payments')

    # 4. عرض الصفحة
    return render_template(
        'payments.html',
        customers=customers,
        suppliers=suppliers,
        payments=all_data,
        current_date=datetime.now().strftime('%Y-%m-%d')
    )

# 🔥 التعديل هنا: الدالة دي لازم تبدأ من أول السطر (تكون مستقلة)
@app.route('/delete_payment/<int:index>')
def delete_payment(index):
    # التأكد أن الأدمن فقط هو من يستطيع الحذف
    if session.get('role') == 'admin':
        try:
            payments_sheet.delete_rows(index)
            return redirect('/payments')
        except Exception as e:
            return f"حدث خطأ أثناء الحذف: {e}"
    else:
        return "غير مسموح لك بالقيام بهذا الإجراء", 403
# ======================
# Reports
# ======================
@app.route('/reports', methods=['GET','POST'])
def reports():
    customers = customers_sheet.get_all_records()
    suppliers = suppliers_sheet.get_all_records()

    data = []
    summary = {}
    current_date = datetime.now().strftime("%Y-%m-%d")

    if request.method == 'POST':
        acc_type = request.form.get('type')
        name = request.form.get('name')

        t_data = transactions_sheet.get_all_records()
        p_data = payments_sheet.get_all_records()

        opening = 0

        # جلب الرصيد الافتتاحي
        if acc_type == 'customer':
            for c in customers:
                if c['name'] == name:
                    opening = float(c.get('total', 0))
        else:
            for s in suppliers:
                if s['name'] == name:
                    opening = float(s.get('total', 0))

        balance = opening

        # معالجة العمليات والمدفوعات
        # ملاحظة: دمجناهم لضمان حساب الرصيد المتراكم بشكل صحيح بعد الترتيب الزمني
        temp_list = []
        for t in t_data:
            if t['name'] == name:
                total = float(t.get('total', 0))
                temp_list.append({
                    "date": t['date'],
                    "type": "عملية",
                    "desc": f"{t['product']} - {t.get('size','')}",
                    "debit": total,
                    "credit": 0
                })

        for p in p_data:
            if p['name'] == name:
                amount = float(p.get('amount', 0))
                temp_list.append({
                    "date": p['date'],
                    "type": "سداد",
                    "desc": p['method'],
                    "debit": 0,
                    "credit": amount
                })

        # ترتيب الحركات زمنياً قبل حساب الرصيد المتراكم
        temp_list = sorted(temp_list, key=lambda x: x['date'])

        # إعادة حساب الرصيد المتراكم بناءً على الترتيب الزمني
        for item in temp_list:
            if acc_type == 'customer':
                balance = balance + item['debit'] - item['credit']
            else:
                balance = balance - item['debit'] + item['credit']
            
            item['balance'] = balance
            data.append(item)

        summary = {
            "name": name,
            "opening": opening,
            "balance": balance,
            "type": acc_type
        }

        # تخزين البيانات في الجلسة (ضروري جداً لعمل الإكسل)
        session['report_data'] = data
        session['report_summary'] = summary

    return render_template(
        'reports.html',
        customers=customers,
        suppliers=suppliers,
        data=data,
        summary=summary,
        current_date=current_date
    )

# 2. دالة التصدير (هذه هي الحتة التي كانت تسبب Not Found لأنها مفقودة)
@app.route('/export_excel', methods=['POST'])
def export_excel():
    report_data = session.get('report_data', [])
    summary = session.get('report_summary', {})

    if not report_data:
        return "لا توجد بيانات لتصديرها", 400

    # تحويل البيانات لملف إكسل
    df = pd.DataFrame(report_data)
    
    # تحسين أسماء الأعمدة للعربية
    df.columns = ['التاريخ', 'النوع', 'الوصف', 'مدين (+)', 'دائن (-)', 'الرصيد المتراكم']

    output = BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Sheet1')
    output.seek(0)

    filename = f"كشف_حساب_{summary.get('name', 'تقرير')}_{datetime.now().strftime('%Y%m%d')}.xlsx"

    return send_file(output, 
                     download_name=filename, 
                     as_attachment=True, 
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
# ======================
@app.route('/daily_closing', methods=['GET', 'POST'])
def daily_closing():
    # 1. جلب البيانات من جوجل شيت
    payments = payments_sheet.get_all_records()

    # 2. جلب وسائل الدفع تلقائياً من البيانات (بدون تكرار ومرتبة)
    # هذا السطر يقرأ عمود 'method' ويستخرج منه القيم الفريدة
    methods = sorted(list(set(p.get('method') for p in payments if p.get('method'))))

    report = []
    details = []

    # 3. استلام الفلاتر من الفورم
    from_date = request.form.get('from_date') if request.method == 'POST' else None
    to_date = request.form.get('to_date') if request.method == 'POST' else None
    selected_method = request.form.get('method') if request.method == 'POST' else None

    # 4. معالجة البيانات وبناء التقرير
    for m in methods:
        # إذا اختار المستخدم وسيلة معينة، نتخطى الوسائل الأخرى
        if selected_method and m != selected_method:
            continue

        incoming = 0
        outgoing = 0

        for p in payments:
            date_val = p.get('date')
            
            # فلاتر التاريخ
            if from_date and date_val < from_date: continue
            if to_date and date_val > to_date: continue

            # التحقق من وسيلة الدفع داخل الحلقة
            if p.get('method') == m:
                amount = float(p.get('amount', 0))
                
                # تصنيف الحركة (تحصيل/سداد)
                entry_type = "تحصيل" if p.get('type') == 'customer' else "سداد"
                
                # إضافة السجل للتفاصيل
                details.append({
                    "date": date_val,
                    "method": m,
                    "type": entry_type,
                    "name": p.get('name', 'N/A'),
                    "amount": amount
                })

                if p.get('type') == 'customer':
                    incoming += amount
                else:
                    outgoing += amount

        report.append({
            "method": m,
            "in": incoming,
            "out": outgoing,
            "balance": incoming - outgoing
        })

    return render_template(
        'daily_closing.html',
        report=report,
        details=details,
        methods=methods,
        from_date=from_date,
        to_date=to_date,
        selected_method=selected_method
    )

@app.route('/export_closing_excel')
def export_closing_excel():
    # استلام الفلاتر من الرابط لضمان دقة الملف المستخرج
    from_date = request.args.get('from_date', '')
    to_date = request.args.get('to_date', '')
    selected_method = request.args.get('method', '')

    payments = payments_sheet.get_all_records()
    export_data = []

    for p in payments:
        date_val = p.get('date')
        if from_date and date_val < from_date: continue
        if to_date and date_val > to_date: continue
        if selected_method and p.get('method') != selected_method: continue

        export_data.append({
            "التاريخ": p.get('date'),
            "الوسيلة": p.get('method'),
            "النوع": "تحصيل" if p.get('type') == 'customer' else "سداد",
            "الاسم": p.get('name', ''),
            "المبلغ": p.get('amount', 0)
        })

    if not export_data:
        return "لا توجد بيانات للتحميل", 400

    # إنشاء ملف الإكسل وإرساله
    df = pd.DataFrame(export_data)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Daily Closing')
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"Report_{from_date}_to_{to_date}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
# ======================
@app.route('/logout')
def logout():
    session.clear()
    return redirect('/')

# ======================
if __name__ == '__main__':
    app.run(debug=True)
#######Late customers/suppliers report
from datetime import datetime

@app.route('/late_customers')
def late_customers():

    customers = customers_sheet.get_all_records()
    transactions = transactions_sheet.get_all_records()
    payments = payments_sheet.get_all_records()

    result = []

    today = datetime.today()

    for c in customers:
        name = c['name']

        last_payment = None
        last_transaction = None

        # آخر سداد
        for p in payments:
            if p['name'] == name and p['type'] == 'customer':
                d = datetime.strptime(p['date'], "%Y-%m-%d")

                if not last_payment or d > last_payment:
                    last_payment = d

        # آخر سحب
        for t in transactions:
            if t['name'] == name and t['type'] == 'customer':
                d = datetime.strptime(t['date'], "%Y-%m-%d")

                if not last_transaction or d > last_transaction:
                    last_transaction = d

        # فرق الأيام
        days = None
        if last_payment:
            days = (today - last_payment).days

        result.append({
            "name": name,
            "last_payment": last_payment,
            "last_transaction": last_transaction,
            "days": days
        })
