import os, re, io, secrets, json
from datetime import datetime
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file, jsonify
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
from reconciliation import reconcile_files, make_report

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'change-this-secret-key-before-deployment')
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['MAX_CONTENT_LENGTH'] = 25 * 1024 * 1024
ADMIN_USER = os.environ.get('APP_USERNAME', 'admin')
ADMIN_PASSWORD = os.environ.get('APP_PASSWORD', 'admin123')
REPORTS = {}
DATA_DIR = os.path.join(os.path.dirname(__file__), 'data')
REPORT_DIR = os.path.join(DATA_DIR, 'reports')
os.makedirs(REPORT_DIR, exist_ok=True)
HISTORY_FILE = os.path.join(DATA_DIR, 'history.json')
USERS_FILE = os.path.join(DATA_DIR, 'users.json')
try:
    with open(USERS_FILE, 'r', encoding='utf-8') as _f: USERS = json.load(_f)
except (OSError, json.JSONDecodeError): USERS = {}
try:
    with open(HISTORY_FILE, 'r', encoding='utf-8') as _f:
        HISTORY = json.load(_f)
except (OSError, json.JSONDecodeError):
    HISTORY = []
ALLOWED = {'.xlsx', '.xlsm', '.csv', '.txt', '.pdf'}

@app.after_request
def add_cors_headers(response):
    origin = request.headers.get('Origin')
    if origin in ('http://localhost:5173', 'http://127.0.0.1:5173', 'http://localhost:5174', 'http://127.0.0.1:5174'):
        response.headers['Access-Control-Allow-Origin'] = origin
        response.headers['Access-Control-Allow-Credentials'] = 'true'
        response.headers['Access-Control-Allow-Headers'] = 'Content-Type'
        response.headers['Access-Control-Allow-Methods'] = 'GET, POST, DELETE, OPTIONS'
        response.headers['Vary'] = 'Origin'
    return response

@app.before_request
def handle_preflight():
    if request.method == 'OPTIONS':
        return ('', 204)

def api_login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get('logged_in'):
            return jsonify({'error': 'Please log in again.'}), 401
        return fn(*args, **kwargs)
    return wrapper

@app.post('/api/login')
def api_login():
    body = request.get_json(silent=True) or {}
    username = str(body.get('username', '')).strip()
    password = str(body.get('password', ''))
    if (secrets.compare_digest(username, ADMIN_USER) and secrets.compare_digest(password, ADMIN_PASSWORD)) or (username in USERS and check_password_hash(USERS[username], password)):
        session.clear(); session['logged_in'] = True; session['username'] = username
        return jsonify({'ok': True, 'username': username})
    return jsonify({'error': 'Invalid username or password.'}), 401

@app.post('/api/register')
def api_register():
    body = request.get_json(silent=True) or {}
    username = str(body.get('username', '')).strip()
    password = str(body.get('password', ''))
    if len(username) < 3 or len(password) < 6:
        return jsonify({'error': 'Username kam se kam 3 aur password 6 characters ka hona chahiye.'}), 400
    if username.lower() == ADMIN_USER.lower() or username in USERS:
        return jsonify({'error': 'Ye username already registered hai. Dusra username choose karo.'}), 409
    USERS[username] = generate_password_hash(password)
    with open(USERS_FILE, 'w', encoding='utf-8') as _f:
        json.dump(USERS, _f, ensure_ascii=False, indent=2)
    session.clear(); session['logged_in'] = True; session['username'] = username
    return jsonify({'ok': True, 'username': username})

@app.post('/api/logout')
def api_logout():
    session.clear()
    return jsonify({'ok': True})

@app.get('/api/me')
def api_me():
    return jsonify({'logged_in': bool(session.get('logged_in')), 'username': session.get('username')})

@app.post('/api/reconcile')
@api_login_required
def api_reconcile():
    account = request.files.get('account_file')
    vendor = request.files.get('vendor_file')
    vendor_text = request.form.get('vendor_text', '').strip()
    cutoff = request.form.get('cutoff_date', '').strip()
    if not account or not account.filename:
        return jsonify({'error': 'Please upload the Company / Account Ledger.'}), 400
    if (not vendor or not vendor.filename) and not vendor_text:
        return jsonify({'error': 'Please upload the Vendor Statement or paste its text.'}), 400
    try:
        for f in [account, vendor] if vendor and vendor.filename else [account]:
            ext = os.path.splitext(secure_filename(f.filename))[1].lower()
            if ext not in ALLOWED:
                raise ValueError(f'Unsupported file type: {ext}')
        account_name = secure_filename(account.filename)
        vendor_name = secure_filename(vendor.filename) if vendor and vendor.filename else 'Pasted vendor statement.txt'
        data = reconcile_files(account.read(), account_name, vendor.read() if vendor and vendor.filename else None, vendor_name, vendor_text, cutoff)
        output = make_report(data)
        token = secrets.token_urlsafe(18)
        REPORTS[token] = output.getvalue()
        with open(os.path.join(REPORT_DIR, token + '.xlsx'), 'wb') as _f:
            _f.write(output.getvalue())
        record = {
            'id': token, 'date': datetime.now().strftime('%d %b %Y, %I:%M %p'),
            'account_name': account_name, 'vendor_name': vendor_name,
            'account_count': len(data['account']), 'vendor_count': len(data['vendor']),
            'matched_count': len(data['matched']), 'unmatched_account': len(data['unmatched_account']),
            'unmatched_vendor': len(data['unmatched_vendor']), 'differences': len(data['differences']),
            'categories': {k: len(v) for k, v in data['categories'].items()},
            'download_url': f'/api/download/{token}'
        }
        def display_date(value):
            return value.isoformat() if hasattr(value, 'isoformat') else (str(value) if value else '')
        display_rows = []
        for item in data['matched']:
            diff = float(item.get('difference') or 0)
            display_rows.append({
                'date': display_date(item.get('date')), 'reference': item.get('reference', ''),
                'particulars': item.get('particulars', ''), 'account_amount': item.get('account_amount', 0),
                'vendor_amount': item.get('vendor_amount', 0), 'difference': diff,
                'status': 'Amount Difference' if abs(diff) > 0.009 else 'Matched', 'category': 'D' if abs(diff) > 0.009 else '-'
            })
        for item in data['unmatched_account']:
            display_rows.append({'date': display_date(item.get('date')), 'reference': item.get('reference', ''),
                'particulars': item.get('particulars', ''), 'account_amount': item.get('amount', 0),
                'vendor_amount': None, 'difference': None, 'status': 'Company Ledger Only', 'category': 'A/B/E'})
        for item in data['unmatched_vendor']:
            display_rows.append({'date': display_date(item.get('date')), 'reference': item.get('reference', ''),
                'particulars': item.get('particulars', ''), 'account_amount': None,
                'vendor_amount': item.get('amount', 0), 'difference': None, 'status': 'Vendor Statement Only', 'category': 'B/C'})
        display_rows.sort(key=lambda row: row.get('date') or '', reverse=True)
        HISTORY.insert(0, record)
        with open(HISTORY_FILE, 'w', encoding='utf-8') as _f:
            json.dump(HISTORY[:200], _f, ensure_ascii=False, indent=2)
        return jsonify({'ok': True, 'result': record, 'rows': display_rows, 'history': HISTORY[:50]})
    except Exception as e:
        return jsonify({'error': f'Could not process statements: {e}'}), 400

@app.get('/api/history')
@api_login_required
def api_history():
    return jsonify({'history': HISTORY[:50]})

@app.delete('/api/history/<token>')
@api_login_required
def api_delete_history_item(token):
    global HISTORY
    record = next((item for item in HISTORY if item.get('id') == token), None)
    if record is None:
        return jsonify({'error': 'History record not found.'}), 404
    HISTORY = [item for item in HISTORY if item.get('id') != token]
    with open(HISTORY_FILE, 'w', encoding='utf-8') as _f:
        json.dump(HISTORY, _f, ensure_ascii=False, indent=2)
    REPORTS.pop(token, None)
    report_path = os.path.join(REPORT_DIR, token + '.xlsx')
    if os.path.isfile(report_path):
        os.remove(report_path)
    return jsonify({'ok': True, 'history': HISTORY[:200]})

@app.delete('/api/history')
@api_login_required
def api_clear_history():
    global HISTORY, REPORTS
    HISTORY = []
    REPORTS = {}
    with open(HISTORY_FILE, 'w', encoding='utf-8') as _f:
        json.dump(HISTORY, _f, ensure_ascii=False, indent=2)
    for filename in os.listdir(REPORT_DIR):
        if filename.lower().endswith('.xlsx'):
            try:
                os.remove(os.path.join(REPORT_DIR, filename))
            except OSError:
                pass
    return jsonify({'ok': True, 'history': []})

@app.get('/api/download/<token>')
@api_login_required
def api_download(token):
    content = REPORTS.get(token)
    if content is None:
        report_path = os.path.join(REPORT_DIR, token + '.xlsx')
        if os.path.isfile(report_path):
            with open(report_path, 'rb') as _f: content = _f.read()
    if not content:
        return jsonify({'error': 'Report not found. Run reconciliation again.'}), 404
    return send_file(io.BytesIO(content), as_attachment=True, download_name='Account_Reconciliation_Report.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# Retain the original Flask-rendered interface as a fallback.
@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username', '').strip(); password = request.form.get('password', '')
        if (secrets.compare_digest(username, ADMIN_USER) and secrets.compare_digest(password, ADMIN_PASSWORD)) or (username in USERS and check_password_hash(USERS[username], password)):
            session.clear(); session['logged_in'] = True; session['username'] = username
            return redirect(url_for('home'))
        flash('Invalid username or password.', 'error')
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear(); return redirect(url_for('login'))

@app.route('/', methods=['GET', 'POST'])
def home():
    if not session.get('logged_in'): return redirect(url_for('login'))
    return render_template('index.html', result=None, username=session.get('username'))

if __name__ == '__main__':
    app.run(host='127.0.0.1', port=5000, debug=True)
