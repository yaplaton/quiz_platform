from flask import Flask, render_template, request, redirect, session, url_for, send_file
import sqlite3
import os
from datetime import datetime
import io
from openpyxl import Workbook

app = Flask(__name__)
app.secret_key = 'secret123'
DB = 'quiz.db'

def get_db():
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    if os.path.exists(DB):
        return
    conn = get_db()
    c = conn.cursor()
    c.execute('''CREATE TABLE users (
        id INTEGER PRIMARY KEY,
        name TEXT,
        login TEXT UNIQUE,
        password TEXT,
        role TEXT
    )''')
    c.execute('''CREATE TABLE tests (
        id INTEGER PRIMARY KEY,
        title TEXT,
        description TEXT,
        time_limit INTEGER,
        teacher_id INTEGER
    )''')
    c.execute('''CREATE TABLE questions (
        id INTEGER PRIMARY KEY,
        test_id INTEGER,
        text TEXT,
        type TEXT,
        points INTEGER,
        time_limit INTEGER DEFAULT 60,
        max_attempts INTEGER DEFAULT 1
    )''')
    c.execute('''CREATE TABLE options (
        id INTEGER PRIMARY KEY,
        question_id INTEGER,
        text TEXT,
        is_correct INTEGER
    )''')
    c.execute('''CREATE TABLE attempts (
        id INTEGER PRIMARY KEY,
        user_id INTEGER,
        test_id INTEGER,
        start_time TEXT,
        end_time TEXT,
        score INTEGER
    )''')
    c.execute('''CREATE TABLE answers (
        id INTEGER PRIMARY KEY,
        attempt_id INTEGER,
        question_id INTEGER,
        answer TEXT,
        is_correct INTEGER
    )''')
    c.execute("INSERT INTO users (name, login, password, role) VALUES ('Преподаватель', 'teacher', '123', 'teacher')")
    c.execute("INSERT INTO users (name, login, password, role) VALUES ('Студент', 'stud', '123', 'student')")
    conn.commit()
    conn.close()

@app.route('/')
def index():
    if 'user_id' not in session:
        return redirect('/login')
    return redirect('/tests')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        login = request.form['login']
        password = request.form['password']
        conn = get_db()
        user = conn.execute('SELECT * FROM users WHERE login=? AND password=?', (login, password)).fetchone()
        conn.close()
        if user:
            session['user_id'] = user['id']
            session['role'] = user['role']
            session['name'] = user['name']
            return redirect('/tests')
        return render_template('login.html', error=True)
    return render_template('login.html')

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        login = request.form['login'].strip()
        password = request.form['password']
        role = request.form.get('role')
        if not login or not password or role not in ('teacher', 'student'):
            return render_template('register.html', error='Заполните все поля')
        conn = get_db()
        try:
            cur = conn.execute('INSERT INTO users (name, login, password, role) VALUES (?,?,?,?)',
                               (login, login, password, role))
            conn.commit()
        except sqlite3.IntegrityError:
            return render_template('register.html', error='Такой логин уже занят')
        finally:
            conn.close()
        session['user_id'] = cur.lastrowid
        session['role'] = role
        session['name'] = login
        return redirect('/tests')
    return render_template('register.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect('/login')

@app.route('/tests')
def tests():
    if 'user_id' not in session:
        return redirect('/login')
    conn = get_db()
    if session['role'] == 'teacher':
        tests = conn.execute('SELECT * FROM tests WHERE teacher_id=?', (session['user_id'],)).fetchall()
    else:
        tests = conn.execute('SELECT * FROM tests').fetchall()
    conn.close()
    return render_template('tests.html', tests=tests, role=session['role'])

@app.route('/my_attempts')
def my_attempts():
    if 'user_id' not in session:
        return redirect('/login')
    conn = get_db()
    atts = conn.execute('''SELECT a.*, t.title FROM attempts a 
                           JOIN tests t ON a.test_id=t.id 
                           WHERE a.user_id=? ORDER BY a.id DESC''', (session['user_id'],)).fetchall()
    conn.close()
    return render_template('my_attempts.html', attempts=atts)

@app.route('/create_test', methods=['GET', 'POST'])
def create_test():
    if session.get('role') != 'teacher':
        return redirect('/tests')
    if request.method == 'POST':
        title = request.form['title']
        desc = request.form['description']
        time_limit = int(request.form['time_limit'])
        conn = get_db()
        conn.execute('INSERT INTO tests (title, description, time_limit, teacher_id) VALUES (?,?,?,?)',
                     (title, desc, time_limit, session['user_id']))
        conn.commit()
        tid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
        conn.close()
        return redirect(f'/edit_test/{tid}')
    return render_template('create_test.html')

@app.route('/edit_test/<int:tid>', methods=['GET', 'POST'])
def edit_test(tid):
    if session.get('role') != 'teacher':
        return redirect('/tests')
    conn = get_db()
    if request.method == 'POST':
        qtext = request.form['qtext']
        qtype = request.form['qtype']
        points = int(request.form['points'])
        qtime = 60
        max_att = 1
        conn.execute('INSERT INTO questions (test_id, text, type, points, time_limit, max_attempts) VALUES (?,?,?,?,?,?)',
                     (tid, qtext, qtype, points, qtime, max_att))
        qid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
        opts = request.form.getlist('option')
        corrects = request.form.getlist('correct')
        for i, opt in enumerate(opts):
            if opt.strip():
                is_c = 1 if str(i) in corrects else 0
                conn.execute('INSERT INTO options (question_id, text, is_correct) VALUES (?,?,?)',
                             (qid, opt, is_c))
        conn.commit()
    test = conn.execute('SELECT * FROM tests WHERE id=?', (tid,)).fetchone()
    questions = conn.execute('SELECT * FROM questions WHERE test_id=?', (tid,)).fetchall()
    qlist = []
    for q in questions:
        opts = conn.execute('SELECT * FROM options WHERE question_id=?', (q['id'],)).fetchall()
        qlist.append({'q': q, 'opts': opts})
    conn.close()
    return render_template('edit_test.html', test=test, questions=qlist)

@app.route('/take/<int:tid>', methods=['GET', 'POST'])
def take(tid):
    if 'user_id' not in session:
        return redirect('/login')
    conn = get_db()
    test = conn.execute('SELECT * FROM tests WHERE id=?', (tid,)).fetchone()
    if request.method == 'POST':
        start = request.form['start_time']
        end = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        score = 0
        conn.execute('INSERT INTO attempts (user_id, test_id, start_time, end_time, score) VALUES (?,?,?,?,?)',
                     (session['user_id'], tid, start, end, 0))
        aid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
        questions = conn.execute('SELECT * FROM questions WHERE test_id=?', (tid,)).fetchall()
        for q in questions:
            if q['type'] == 'open':
                ans = request.form.get(f'q{q["id"]}', '').strip()
                opts = conn.execute('SELECT * FROM options WHERE question_id=?', (q['id'],)).fetchall()
                correct_texts = [o['text'].strip().lower() for o in opts if o['is_correct']]
                if not correct_texts:
                    correct_texts = [o['text'].strip().lower() for o in opts if o['text'].strip()]
                correct = ans.lower() in correct_texts
                pts = q['points'] if correct else 0
                score += pts
                conn.execute('INSERT INTO answers (attempt_id, question_id, answer, is_correct) VALUES (?,?,?,?)',
                             (aid, q['id'], ans, 1 if correct else 0))
            else:
                selected = request.form.getlist(f'q{q["id"]}')
                opts = conn.execute('SELECT * FROM options WHERE question_id=?', (q['id'],)).fetchall()
                correct_ids = [str(o['id']) for o in opts if o['is_correct']]
                is_ok = set(selected) == set(correct_ids)
                pts = q['points'] if is_ok else 0
                score += pts
                conn.execute('INSERT INTO answers (attempt_id, question_id, answer, is_correct) VALUES (?,?,?,?)',
                             (aid, q['id'], ','.join(selected), 1 if is_ok else 0))
        conn.execute('UPDATE attempts SET score=? WHERE id=?', (score, aid))
        conn.commit()
        conn.close()
        return redirect(f'/result/{aid}')
    questions = conn.execute('SELECT * FROM questions WHERE test_id=?', (tid,)).fetchall()
    qlist = []
    for q in questions:
        opts = conn.execute('SELECT * FROM options WHERE question_id=?', (q['id'],)).fetchall()
        qlist.append({'q': q, 'opts': opts})
    conn.close()
    start_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    return render_template('take.html', test=test, questions=qlist, start_time=start_time)

@app.route('/result/<int:aid>')
def result(aid):
    if 'user_id' not in session:
        return redirect('/login')
    conn = get_db()
    att = conn.execute('SELECT * FROM attempts WHERE id=?', (aid,)).fetchone()
    if not att or (session['role'] == 'student' and att['user_id'] != session['user_id']):
        conn.close()
        return 'Нет доступа'
    test = conn.execute('SELECT * FROM tests WHERE id=?', (att['test_id'],)).fetchone()
    conn.close()
    return render_template('result.html', att=att, test=test)

@app.route('/stats')
def stats():
    if session.get('role') != 'teacher':
        return redirect('/tests')
    conn = get_db()
    tests = conn.execute('SELECT * FROM tests WHERE teacher_id=?', (session['user_id'],)).fetchall()
    data = []
    for t in tests:
        atts = conn.execute('SELECT a.*, u.name FROM attempts a JOIN users u ON a.user_id=u.id WHERE a.test_id=?', (t['id'],)).fetchall()
        avg = sum(a['score'] or 0 for a in atts) / len(atts) if atts else 0
        data.append({'test': t, 'attempts': atts, 'avg': round(avg, 1)})
    conn.close()
    return render_template('stats.html', data=data)

@app.route('/export/<int:tid>')
def export(tid):
    if session.get('role') != 'teacher':
        return redirect('/tests')
    conn = get_db()
    atts = conn.execute('SELECT a.*, u.name FROM attempts a JOIN users u ON a.user_id=u.id WHERE a.test_id=?', (tid,)).fetchall()
    conn.close()
    wb = Workbook()
    ws = wb.active
    ws.append(['студент', 'баллы', 'начало', 'конец'])
    for a in atts:
        ws.append([a['name'], a['score'], a['start_time'], a['end_time']])
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return send_file(bio, as_attachment=True, download_name='otchet.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    init_db()
    app.run(debug=True)
