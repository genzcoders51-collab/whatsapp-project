from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for
from datetime import datetime
import pandas as pd
import sqlite3
import os
import re
import io
import requests
from werkzeug.utils import secure_filename
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
DB_PATH = 'database/students.db'

# ── DB HELPERS ────────────────────────────────────────────────────────────────

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    os.makedirs('database', exist_ok=True)
    os.makedirs('uploads', exist_ok=True)
    os.makedirs('reports', exist_ok=True)
    os.makedirs('logs', exist_ok=True)
    conn = get_db()
    conn.executescript('''
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT UNIQUE NOT NULL,
            student_name TEXT NOT NULL,
            mobile TEXT NOT NULL,
            class_name TEXT,
            course TEXT,
            batch TEXT,
            fee_status TEXT DEFAULT 'Pending',
            due_amount REAL DEFAULT 0,
            created_at TEXT DEFAULT (datetime('now')),
            updated_at TEXT DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS messages (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            student_name TEXT,
            message_body TEXT NOT NULL,
            mobile TEXT,
            status TEXT DEFAULT 'Sent',
            sent_at TEXT DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS templates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            template_name TEXT NOT NULL,
            message_body TEXT NOT NULL,
            created_at TEXT DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS settings (
            id INTEGER PRIMARY KEY,
            whatsapp_token TEXT,
            phone_number_id TEXT
        );
    ''')
    # seed default templates
    cur = conn.execute('SELECT COUNT(*) FROM templates')
    if cur.fetchone()[0] == 0:
        conn.executemany('INSERT INTO templates (template_name,message_body) VALUES (?,?)', [
            ('Fee Reminder', 'Dear {Student_Name},\nYour fee due amount is Rs {Due_Amount}.\nPlease pay as soon as possible.\nThank you.'),
            ('Fee Paid Thanks', 'Dear {Student_Name},\nYour fee payment has been received. Thank you!\nCourse: {Course} | Batch: {Batch}'),
            ('General Notice', 'Dear {Student_Name},\nThis is an important announcement for {Class} students.\nPlease contact administration for details.'),
        ])
    conn.commit(); conn.close()

# ── HELPERS ───────────────────────────────────────────────────────────────────

def validate_mobile(m):
    m = str(m).strip().replace(' ','').replace('-','')
    return bool(re.match(r'^92[0-9]{10}$', m))

def fmt_msg(body, row):
    return (body
        .replace('{Student_Name}', row['student_name'])
        .replace('{Due_Amount}',   str(int(row['due_amount'] or 0)))
        .replace('{Class}',        row['class_name'] or '')
        .replace('{Course}',       row['course'] or '')
        .replace('{Batch}',        row['batch'] or '')
        .replace('{Student_ID}',   row['student_id']))

def get_filtered(conn, filter_type, filter_value, custom_ids):
    if filter_type == 'all':
        return conn.execute('SELECT * FROM students').fetchall()
    if filter_type == 'class':
        return conn.execute('SELECT * FROM students WHERE class_name=?', (filter_value,)).fetchall()
    if filter_type == 'course':
        return conn.execute('SELECT * FROM students WHERE course=?', (filter_value,)).fetchall()
    if filter_type == 'defaulters':
        return conn.execute("SELECT * FROM students WHERE fee_status='Pending'").fetchall()
    if filter_type == 'custom' and custom_ids:
        placeholders = ','.join('?' * len(custom_ids))
        return conn.execute(f'SELECT * FROM students WHERE id IN ({placeholders})', custom_ids).fetchall()
    return []

def send_wa(mobile, message, cfg):
    if not cfg or not cfg['whatsapp_token'] or not cfg['phone_number_id']:
        return False, 'API not configured'
    url = f"https://graph.facebook.com/v18.0/{cfg['phone_number_id']}/messages"
    headers = {'Authorization': f"Bearer {cfg['whatsapp_token']}", 'Content-Type': 'application/json'}
    payload = {'messaging_product':'whatsapp','to':mobile,'type':'text','text':{'body':message}}
    try:
        r = requests.post(url, headers=headers, json=payload, timeout=10)
        return (True,'Sent') if r.status_code==200 else (False,f'API {r.status_code}')
    except Exception as e:
        return False, str(e)

# ── DASHBOARD ─────────────────────────────────────────────────────────────────

@app.route('/')
@app.route('/dashboard')
def dashboard():
    conn = get_db()
    total    = conn.execute('SELECT COUNT(*) FROM students').fetchone()[0]
    pending  = conn.execute("SELECT COUNT(*) FROM students WHERE fee_status='Pending'").fetchone()[0]
    amt      = conn.execute("SELECT SUM(due_amount) FROM students WHERE fee_status='Pending'").fetchone()[0] or 0
    today    = datetime.utcnow().strftime('%Y-%m-%d')
    msgs     = conn.execute("SELECT COUNT(*) FROM messages WHERE sent_at LIKE ?", (today+'%',)).fetchone()[0]
    failed   = conn.execute("SELECT COUNT(*) FROM messages WHERE status='Failed' AND sent_at LIKE ?", (today+'%',)).fetchone()[0]
    recent   = conn.execute('SELECT * FROM messages ORDER BY sent_at DESC LIMIT 10').fetchall()
    conn.close()
    stats = dict(total_students=total, pending_students=pending,
                 total_pending_amount=f'{amt:,.0f}', messages_today=msgs,
                 failed_today=failed, paid_students=total-pending)
    return render_template('dashboard.html', stats=stats, recent_messages=recent)

# ── UPLOAD ────────────────────────────────────────────────────────────────────

@app.route('/upload', methods=['GET','POST'])
def upload():
    if request.method == 'POST':
        f = request.files.get('file')
        if not f or not f.filename:
            return jsonify({'success':False,'message':'No file selected'})
        if not f.filename.endswith(('.xlsx','.xls')):
            return jsonify({'success':False,'message':'Excel files only (.xlsx/.xls)'})
        path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(f.filename))
        f.save(path)
        try:
            df   = pd.read_excel(path)
            cols = ['Student ID','Student Name','Mobile','Class','Course','Batch','Fee Status','Due Amount']
            miss = [c for c in cols if c not in df.columns]
            if miss: return jsonify({'success':False,'message':f'Missing columns: {", ".join(miss)}'})
            conn = get_db(); ok=0; err=0; errs=[]
            for i, row in df.iterrows():
                try:
                    mob = str(row['Mobile']).strip().replace('.0','')
                    if not validate_mobile(mob): errs.append(f'Row {i+2}: invalid mobile {mob}'); err+=1; continue
                    status = str(row['Fee Status']).strip()
                    if status not in ('Paid','Pending'): status='Pending'
                    sid  = str(row['Student ID']).strip().replace('.0','')
                    amt  = float(row['Due Amount']) if pd.notna(row['Due Amount']) else 0
                    exist = conn.execute('SELECT id FROM students WHERE student_id=?',(sid,)).fetchone()
                    if exist:
                        conn.execute('''UPDATE students SET student_name=?,mobile=?,class_name=?,course=?,
                            batch=?,fee_status=?,due_amount=?,updated_at=? WHERE student_id=?''',
                            (str(row['Student Name']).strip(),mob,str(row['Class']).strip(),
                             str(row['Course']).strip(),str(row['Batch']).strip(),status,amt,
                             datetime.utcnow().isoformat(),sid))
                    else:
                        conn.execute('''INSERT INTO students (student_id,student_name,mobile,class_name,
                            course,batch,fee_status,due_amount) VALUES (?,?,?,?,?,?,?,?)''',
                            (sid,str(row['Student Name']).strip(),mob,str(row['Class']).strip(),
                             str(row['Course']).strip(),str(row['Batch']).strip(),status,amt))
                    ok+=1
                except Exception as e: errs.append(f'Row {i+2}: {e}'); err+=1
            conn.commit(); conn.close()
            return jsonify({'success':True,'message':f'{ok} saved, {err} errors','errors':errs[:10]})
        except Exception as e:
            return jsonify({'success':False,'message':str(e)})
    return render_template('upload.html')

# ── STUDENTS ──────────────────────────────────────────────────────────────────

@app.route('/students')
def students():
    conn   = get_db()
    page   = request.args.get('page',1,type=int); per=20
    search = request.args.get('search','')
    fcls   = request.args.get('class','')
    fcrs   = request.args.get('course','')
    fst    = request.args.get('status','')
    where  = []; params = []
    if search: where.append("(student_name LIKE ? OR student_id LIKE ? OR mobile LIKE ?)"); params+=[f'%{search}%']*3
    if fcls:   where.append("class_name=?");  params.append(fcls)
    if fcrs:   where.append("course=?");       params.append(fcrs)
    if fst:    where.append("fee_status=?");   params.append(fst)
    w = ('WHERE '+' AND '.join(where)) if where else ''
    total_count = conn.execute(f'SELECT COUNT(*) FROM students {w}', params).fetchone()[0]
    items = conn.execute(f'SELECT * FROM students {w} ORDER BY created_at DESC LIMIT ? OFFSET ?',
                          params+[per,(page-1)*per]).fetchall()
    classes = conn.execute('SELECT DISTINCT class_name FROM students WHERE class_name IS NOT NULL').fetchall()
    courses = conn.execute('SELECT DISTINCT course FROM students WHERE course IS NOT NULL').fetchall()
    conn.close()
    # simple pagination object
    class Pager:
        def __init__(self,items,total,page,per):
            self.items=items; self.total=total; self.page=page; self.per=per
            self.pages=(total+per-1)//per
            self.has_prev=page>1; self.has_next=page<self.pages
            self.prev_num=page-1; self.next_num=page+1
        def iter_pages(self,left_edge=1,right_edge=1,left_current=2,right_current=2):
            last=0
            for num in range(1,self.pages+1):
                if num<=left_edge or (self.page-left_current<=num<=self.page+right_current) or num>self.pages-right_edge:
                    if last+1!=num: yield None
                    yield num; last=num
    pager = Pager(items, total_count, page, per)
    return render_template('students.html', students=pager, classes=classes, courses=courses,
                           search=search, filter_class=fcls, filter_course=fcrs, filter_status=fst)

@app.route('/students/edit/<int:id>', methods=['GET','POST'])
def edit_student(id):
    conn = get_db()
    if request.method=='POST':
        d = request.get_json()
        conn.execute('''UPDATE students SET student_name=?,mobile=?,class_name=?,course=?,
            batch=?,fee_status=?,due_amount=?,updated_at=? WHERE id=?''',
            (d.get('student_name'),d.get('mobile'),d.get('class_name'),d.get('course'),
             d.get('batch'),d.get('fee_status'),float(d.get('due_amount',0)),
             datetime.utcnow().isoformat(),id))
        conn.commit(); conn.close()
        return jsonify({'success':True})
    s = conn.execute('SELECT * FROM students WHERE id=?',(id,)).fetchone(); conn.close()
    if not s: return jsonify({'error':'Not found'}),404
    return jsonify(dict(s))

@app.route('/students/delete/<int:id>', methods=['DELETE'])
def delete_student(id):
    conn = get_db()
    conn.execute('DELETE FROM students WHERE id=?',(id,))
    conn.commit(); conn.close()
    return jsonify({'success':True})

# ── MESSAGING ─────────────────────────────────────────────────────────────────

@app.route('/messaging')
def messaging():
    conn    = get_db()
    tmpl    = conn.execute('SELECT * FROM templates').fetchall()
    classes = conn.execute('SELECT DISTINCT class_name FROM students WHERE class_name IS NOT NULL').fetchall()
    courses = conn.execute('SELECT DISTINCT course FROM students WHERE course IS NOT NULL').fetchall()
    conn.close()
    return render_template('messaging.html', templates=tmpl, classes=classes, courses=courses)

@app.route('/messaging/students-list')
def students_list():
    conn = get_db()
    rows = conn.execute('SELECT id,student_name,class_name,fee_status FROM students ORDER BY student_name').fetchall()
    conn.close()
    return jsonify([{'id':r['id'],'name':r['student_name'],'class':r['class_name'],'fee_status':r['fee_status']} for r in rows])

@app.route('/messaging/preview', methods=['POST'])
def preview_message():
    d    = request.get_json()
    conn = get_db()
    t    = conn.execute('SELECT * FROM templates WHERE id=?',(d.get('template_id'),)).fetchone()
    if not t: conn.close(); return jsonify({'success':False,'message':'Template not found'})
    sl = get_filtered(conn, d.get('filter_type'), d.get('filter_value',''), d.get('custom_ids',[]))
    conn.close()
    return jsonify({'success':True,'count':len(sl),
                    'previews':[{'name':s['student_name'],'mobile':s['mobile'],'message':fmt_msg(t['message_body'],s)} for s in sl[:5]]})

@app.route('/messaging/send', methods=['POST'])
def send_messages():
    d    = request.get_json()
    conn = get_db()
    t    = conn.execute('SELECT * FROM templates WHERE id=?',(d.get('template_id'),)).fetchone()
    if not t: conn.close(); return jsonify({'success':False,'message':'Template not found'})
    cfg  = conn.execute('SELECT * FROM settings WHERE id=1').fetchone()
    sl   = get_filtered(conn, d.get('filter_type'), d.get('filter_value',''), d.get('custom_ids',[]))
    ok=0; fail=0
    for s in sl:
        body = fmt_msg(t['message_body'], s)
        success, status = send_wa(s['mobile'], body, cfg)
        conn.execute('INSERT INTO messages (student_id,student_name,message_body,mobile,status) VALUES (?,?,?,?,?)',
                     (s['id'],s['student_name'],body,s['mobile'],'Sent' if success else 'Failed'))
        if success: ok+=1
        else: fail+=1
    conn.commit(); conn.close()
    return jsonify({'success':True,'sent':ok,'failed':fail,'total':len(sl)})

# ── TEMPLATES ─────────────────────────────────────────────────────────────────

@app.route('/templates')
def templates():
    conn = get_db()
    tmpl = conn.execute('SELECT * FROM templates ORDER BY created_at DESC').fetchall()
    conn.close()
    return render_template('templates.html', templates=tmpl)

@app.route('/templates/add', methods=['POST'])
def add_template():
    d = request.get_json(); conn = get_db()
    cur = conn.execute('INSERT INTO templates (template_name,message_body) VALUES (?,?)',(d['name'],d['body']))
    conn.commit(); tid = cur.lastrowid; conn.close()
    return jsonify({'success':True,'id':tid})

@app.route('/templates/edit/<int:id>', methods=['POST'])
def edit_template(id):
    d = request.get_json(); conn = get_db()
    conn.execute('UPDATE templates SET template_name=?,message_body=? WHERE id=?',(d['name'],d['body'],id))
    conn.commit(); conn.close()
    return jsonify({'success':True})

@app.route('/templates/delete/<int:id>', methods=['DELETE'])
def delete_template(id):
    conn = get_db()
    conn.execute('DELETE FROM templates WHERE id=?',(id,))
    conn.commit(); conn.close()
    return jsonify({'success':True})

# ── REPORTS ───────────────────────────────────────────────────────────────────

@app.route('/reports')
def reports():
    conn   = get_db()
    msgs   = conn.execute('SELECT * FROM messages ORDER BY sent_at DESC LIMIT 200').fetchall()
    t_sent = conn.execute("SELECT COUNT(*) FROM messages WHERE status='Sent'").fetchone()[0]
    t_fail = conn.execute("SELECT COUNT(*) FROM messages WHERE status='Failed'").fetchone()[0]
    conn.close()
    return render_template('reports.html', messages=msgs, total_sent=t_sent, total_failed=t_fail)

@app.route('/reports/export/excel')
def export_excel():
    conn = get_db()
    msgs = conn.execute('SELECT * FROM messages ORDER BY sent_at DESC').fetchall(); conn.close()
    data = [{'Student Name':m['student_name'],'Mobile':m['mobile'],'Message':m['message_body'],
             'Status':m['status'],'Date':m['sent_at']} for m in msgs]
    df  = pd.DataFrame(data)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as w: df.to_excel(w,index=False,sheet_name='Report')
    buf.seek(0)
    return send_file(buf,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,download_name='message_report.xlsx')

@app.route('/reports/export/pdf')
def export_pdf():
    conn = get_db()
    msgs = conn.execute('SELECT * FROM messages ORDER BY sent_at DESC').fetchall(); conn.close()
    buf  = io.BytesIO(); doc = SimpleDocTemplate(buf,pagesize=A4)
    st   = getSampleStyleSheet()
    els  = [Paragraph('Message Report',st['Title']),Spacer(1,12)]
    rows = [['Student Name','Mobile','Status','Date']] + \
           [[m['student_name'],m['mobile'],m['status'],m['sent_at'][:16]] for m in msgs]
    tbl  = Table(rows,colWidths=[150,120,80,120])
    tbl.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1a56db')),
        ('TEXTCOLOR',(0,0),(-1,0),colors.white),
        ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),
        ('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#f8fafc')]),
        ('GRID',(0,0),(-1,-1),.5,colors.HexColor('#e2e8f0')),
        ('FONTSIZE',(0,1),(-1,-1),8),('PADDING',(0,0),(-1,-1),6),
    ]))
    els.append(tbl); doc.build(els); buf.seek(0)
    return send_file(buf,mimetype='application/pdf',as_attachment=True,download_name='report.pdf')

# ── SETTINGS ──────────────────────────────────────────────────────────────────

@app.route('/settings', methods=['GET','POST'])
def settings():
    conn = get_db()
    if request.method=='POST':
        d = request.get_json()
        exist = conn.execute('SELECT id FROM settings WHERE id=1').fetchone()
        if exist: conn.execute('UPDATE settings SET whatsapp_token=?,phone_number_id=? WHERE id=1',(d.get('token',''),d.get('phone_id','')))
        else:     conn.execute('INSERT INTO settings (id,whatsapp_token,phone_number_id) VALUES (1,?,?)',(d.get('token',''),d.get('phone_id','')))
        conn.commit(); conn.close()
        return jsonify({'success':True})
    s = conn.execute('SELECT * FROM settings WHERE id=1').fetchone(); conn.close()
    return render_template('settings.html', settings=s)

# ── RUN ───────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    init_db()
    app.run(debug=True, port=5000)
