#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from flask import Flask, render_template, request, redirect, url_for, session, send_file, Response, jsonify
import sqlite3, json, os, io, requests, time
from datetime import datetime
import xlsxwriter
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Image as RLImage
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from PIL import Image
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
import re,  hashlib
from werkzeug.security import generate_password_hash, check_password_hash

FEVER_THRESHOLD = 41.0  # ใช้เกณฑ์เดียวกับ get_report_data()
# ✅ ฟอนต์ภาษาไทย
pdfmetrics.registerFont(TTFont('Sarabun', 'fonts/Sarabun-Regular.ttf'))
pdfmetrics.registerFont(TTFont('Sarabun-Bold', 'fonts/Sarabun-Bold.ttf'))

# ---------------------------------------
# Flask & Database Config
# ---------------------------------------
app = Flask(__name__)
app.secret_key = 'secret_key'

# ===== Database Files =====
ANIMALS_DB = "animals.db"   # เก็บข้อมูลวัว
COW_DB = "cow_data.db"      # เก็บข้อมูลอุณหภูมิ + รูป

USERS_FILE = "users.json"
PI_STREAM_BASE = os.getenv("PI_STREAM_BASE", "http://172.20.10.2:5001")

# ---------------- Telegram Config ----------------
TELEGRAM_TOKEN = "8319289537:AAHFg85Qv1dtVNh9M1F8d6uaoqwS_sF2yIg"
TELEGRAM_CHAT_ID = "6316752016"
TEMP_THRESHOLD = 41.0  # เกณฑ์อุณหภูมิ (°C)

def send_telegram_alert(temp, image_path=None):
    """ส่งข้อความแจ้งเตือน + แนบรูปไป Telegram"""
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    msg = f"แจ้งเตือน! พบอุณหภูมิสูงเกินเกณฑ์\n{temp:.2f} °C"
    try:
        r1 = requests.post(url, data={"chat_id": TELEGRAM_CHAT_ID, "text": msg})
        print(" sendMessage:", r1.status_code, r1.text)

        if image_path and os.path.exists(image_path):
            url_photo = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendPhoto"
            with open(image_path, "rb") as f:
                r2 = requests.post(url_photo, data={"chat_id": TELEGRAM_CHAT_ID}, files={"photo": f})
                print("sendPhoto:", r2.status_code, r2.text)
        print("ส่งแจ้งเตือน Telegram แล้ว")
    except Exception as e:
        print("ส่งแจ้งเตือนไม่สำเร็จ:", e)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "cow_data.db")

# ------------ Login throttle ------------
FAILED_LOGINS = {}  # key -> {"count":int, "first":ts, "until":ts}
THRESHOLD = 5        # พลาดเกิน 5 ครั้ง
WINDOW_SEC = 600     # ภายใน 10 นาที
LOCK_SEC = 300       # ล็อก 5 นาที

def _throttle_key(username):
    return f"{request.remote_addr}:{username}"

def check_locked(username):
    key = _throttle_key(username)
    info = FAILED_LOGINS.get(key)
    now = time.time()
    if info and info.get("until", 0) > now:
        return True, int(info["until"] - now)
    return False, 0

def add_fail(username):
    key = _throttle_key(username)
    now = time.time()
    info = FAILED_LOGINS.get(key)
    if not info or now - info["first"] > WINDOW_SEC:
        FAILED_LOGINS[key] = {"count": 1, "first": now, "until": 0}
    else:
        info["count"] += 1
        if info["count"] >= THRESHOLD:
            info["until"] = now + LOCK_SEC

def reset_fail(username):
    FAILED_LOGINS.pop(_throttle_key(username), None)

# ------------ Password policy ------------
COMMON_BAD = {
    "password","123456","123456789","qwerty","letmein","welcome","admin",
    "iloveyou","monkey","abc123","111111","123123","qwertyuiop","000000"
}
KEY_ROWS = ["0123456789","abcdefghijklmnopqrstuvwxyz","qwertyuiop","asdfghjkl","zxcvbnm"]

def looks_sequential(s: str) -> bool:
    s2 = re.sub(r"[^a-z0-9๐-๙]", "", s.lower())
    for row in KEY_ROWS:
        for i in range(len(row)-3):
            f = row[i:i+4]
            r = f[::-1]
            if f in s2 or r in s2:
                return True
    return False

def validate_password(pw: str, username="", fullname="", phone="", birthdate=""):
    MIN_LEN = 8
    errors = []

    # 1) ความยาว
    if len(pw) < MIN_LEN:
        errors.append(f"รหัสผ่านต้องยาวอย่างน้อย {MIN_LEN} ตัวอักษร")

    # 2) ตรวจหมวดยูนิโค้ด
    has_letter = any(ch.isalpha() for ch in pw)
    has_lower  = any(ch.islower() for ch in pw)
    has_upper  = any(ch.isupper() for ch in pw)
    has_digit  = any(ch.isdigit() for ch in pw)
    has_symbol = any(not ch.isalnum() and not ch.isspace() for ch in pw)

    cats = set()
    if has_letter: cats.add("letter")
    if has_digit:  cats.add("digit")
    if has_symbol: cats.add("symbol")
    if has_lower and has_upper: cats.add("case_mix")

    if len(cats) < 3:
        errors.append("ต้องมีอย่างน้อย 3 หมวด: ตัวอักษร / ตัวเลข / อักขระพิเศษ / (ถ้าใช้อังกฤษให้มีพิมพ์เล็ก+พิมพ์ใหญ่)")

    # ชดเชยกรณีรหัสสั้น (<12) ให้มีอักขระพิเศษอย่างน้อย 1
    if len(pw) < 12 and not has_symbol:
        errors.append("กรณียาวน้อยกว่า 12 ตัว ต้องมีอักขระพิเศษอย่างน้อย 1 ตัว")

    # 3) หลีกเลี่ยงคำ/ลำดับยอดฮิต
    if pw.lower() in COMMON_BAD or looks_sequential(pw):
        errors.append("หลีกเลี่ยงรหัสผ่านยอดฮิต/ลำดับตัวอักษรหรือตัวเลข")

    # 4) ไม่ควรซ้ำอักขระยาว ๆ
    if re.search(r"(.)\1\1\1", pw):
        errors.append("ไม่ควรมีอักขระซ้ำกัน 4 ตัวติดกัน")

    # 5) หลีกเลี่ยงข้อมูลส่วนตัว
    def _in(p):
        return p and p.strip() and str(p).lower() in pw.lower()
    if _in(username) or any(_in(x) for x in fullname.split()):
        errors.append("ห้ามมีชื่อผู้ใช้หรือชื่อจริงผสมในรหัสผ่าน")
    if phone:
        digits_phone = re.sub(r"\D", "", phone)
        if digits_phone and digits_phone in re.sub(r"\D","", pw):
            errors.append("ห้ามมีเบอร์โทรศัพท์ในรหัสผ่าน")
    if birthdate:
        b = re.sub(r"\D", "", birthdate)
        if b and b in re.sub(r"\D","", pw):
            errors.append("ห้ามมีวันเดือนปีเกิดในรหัสผ่าน")

    return errors

# (ตัวเลือก) เปิดเช็ครหัสผ่านรั่ว HIBP เมื่อใช้ขั้นต่ำ 8 ตัว แนะนำเปิด
ENABLE_PWNED_CHECK = True
def pwned_count(pw: str) -> int:
    sha1 = hashlib.sha1(pw.encode("utf-8")).hexdigest().upper()
    prefix, suffix = sha1[:5], sha1[5:]
    url = f"https://api.pwnedpasswords.com/range/{prefix}"
    try:
        r = requests.get(url, timeout=5)
        if r.status_code != 200: 
            return 0
        for line in r.text.splitlines():
            h, cnt = line.split(":")
            if h == suffix:
                return int(cnt)
    except Exception:
        return 0
    return 0

@app.route('/register', methods=['POST'])
def register():
    username  = request.form.get('new_username', '').strip()
    password  = request.form.get('new_password', '').strip()
    fullname  = request.form.get('fullname', '').strip()
    phone     = request.form.get('phone', '').strip()
    birthdate = request.form.get('birthdate', '').strip()
    address   = request.form.get('address', '').strip()

    if not username or not password:
        return "กรุณากรอกชื่อผู้ใช้และรหัสผ่านให้ครบถ้วน", 400

    users = load_users()
    if username in users:
        return "ชื่อผู้ใช้นี้ถูกใช้งานแล้ว", 400

    # ✅ ตรวจรหัสผ่านตามนโยบาย
    errors = validate_password(password, username, fullname, phone, birthdate)
    if ENABLE_PWNED_CHECK and pwned_count(password) > 0:
        errors.append("รหัสผ่านนี้เคยปรากฏในฐานข้อมูลรั่วไหล ควรเปลี่ยนรหัสผ่านใหม่")

    if errors:
        return "ไม่ผ่านเงื่อนไขรหัสผ่าน: " + " | ".join(errors), 400

    # ✅ เก็บเป็นแฮช ไม่เก็บ plain-text
    pwd_hash = generate_password_hash(password)

    users[username] = {
        "password_hash": pwd_hash,
        "role": "user",
        "fullname": fullname,
        "phone": phone,
        "birthdate": birthdate,
        "address": address
    }
    save_users(users)
    return redirect(url_for('login', success=1))

@app.route('/login', methods=['GET','POST'])
def login():
    if request.method == 'POST':
        u = request.form['username'].strip()
        p = request.form['password']

        locked, sec_left = check_locked(u)
        if locked:
            return f"พยายามล็อกอินผิดหลายครั้ง กรุณารอ {sec_left} วินาที", 429

        users = load_users()
        user = users.get(u)
        if not user:
            add_fail(u)
            return "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง", 401

        ok = False
        if 'password_hash' in user:
            ok = check_password_hash(user['password_hash'], p)
        elif 'password' in user:
            # ผู้ใช้เก่าที่เคยเก็บ plain-text → ย้ายเป็น hash ทันทีหลังล็อกอินสำเร็จ
            if p == user['password']:
                ok = True
                user['password_hash'] = generate_password_hash(p)
                user.pop('password', None)
                save_users(users)

        if not ok:
            add_fail(u)
            return "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง", 401

        reset_fail(u)
        session['user'] = u
        session['role'] = user.get('role', 'user')
        return redirect(url_for('dashboard'))

    return render_template('login.html')

# -------------------- Auth ------------------------

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

# ---------------------------------------
# Helper Functions
# ---------------------------------------

def calc_age(birthdate_str):
    try:
        birthdate = datetime.strptime(birthdate_str, "%Y-%m-%d")
        today = datetime.today()
        years = today.year - birthdate.year - ((today.month, today.day) < (birthdate.month, birthdate.day))
        return years
    except:
        return "ไม่ทราบ"

# ตัวอย่าง /rfid_status: ส่งเรคคอร์ด cow_data ล่าสุด + โปรไฟล์วัว
@app.route('/rfid_status')
def rfid_status():
    """คืนค่าข้อมูล cow_data ล่าสุดที่มี RFID → ใช้โชว์ในหน้า /realtime"""
    try:
        conn = sqlite3.connect(COW_DB)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("""
            SELECT cd.id, cd.rfid_tag, cd.temperature, cd.status, cd.timestamp,
                   a.cow_name, a.gender, a.breed, a.birthdate, a.weight
            FROM cow_data cd
            LEFT JOIN animals a ON cd.rfid_tag = a.rfid_tag
            WHERE cd.rfid_tag IS NOT NULL AND cd.rfid_tag != ''
            ORDER BY cd.id DESC
            LIMIT 1
        """)
        row = cur.fetchone()
        conn.close()

        if not row:
            return jsonify(ok=True, has_data=False)

        # ✅ คำนวณอายุ (ปี)
        age_years = None
        if row["birthdate"]:
            try:
                bd = datetime.strptime(row["birthdate"], "%Y-%m-%d")
                age_years = int((datetime.now() - bd).days / 365.25)
            except:
                age_years = None

        # ✅ คืนค่าทั้งหมด รวม status ที่มีจริงใน DB
        return jsonify(
            ok=True, has_data=True,
            id=row["id"],
            rfid_tag=row["rfid_tag"],
            cow_name=row["cow_name"],
            gender=row["gender"],
            breed=row["breed"],
            age_years=age_years,
            weight=row["weight"],
            temperature=row["temperature"],
            status=row["status"],
            timestamp=row["timestamp"]
        )
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 500


def get_latest_temp(rfid_tag):
    """ดึงอุณหภูมิล่าสุดจาก cow_data ของ RFID นั้น ๆ"""
    conn = sqlite3.connect(COW_DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("""
        SELECT temperature, timestamp
        FROM cow_data
        WHERE rfid_tag = ?
        ORDER BY timestamp DESC
        LIMIT 1
    """, (rfid_tag,))
    record = cur.fetchone()
    conn.close()
    return record


def get_db():
    """คืน connection cow_data.db"""
    conn = sqlite3.connect(COW_DB)
    conn.row_factory = sqlite3.Row
    return conn


def get_cow_data(start_date=None, end_date=None):
    """ดึงข้อมูล cow_data ตามช่วงวันที่"""
    conn = get_db()
    query = "SELECT id, temperature, timestamp, image_path FROM cow_data WHERE 1=1"
    params = []
    if start_date:
        query += " AND date(timestamp) >= date(?)"
        params.append(start_date)
    if end_date:
        query += " AND date(timestamp) <= date(?)"
        params.append(end_date)
    query += " ORDER BY timestamp DESC"
    rows = conn.execute(query, params).fetchall()
    conn.close()
    return rows


def get_report_data(start_date=None, end_date=None):
    """ดึงข้อมูลสำหรับ report + นับจำนวนปกติ/สูง"""
    conn = sqlite3.connect(COW_DB)
    conn.row_factory = sqlite3.Row
    query = """
        SELECT c.id, c.rfid_tag, c.temperature, c.timestamp, c.image_path,
               a.cow_name, a.gender, a.breed
        FROM cow_data c
        LEFT JOIN animals a ON c.rfid_tag = a.rfid_tag
        WHERE 1=1
    """
    params = []
    if start_date:
        query += " AND date(c.timestamp) >= date(?)"
        params.append(start_date)
    if end_date:
        query += " AND date(c.timestamp) <= date(?)"
        params.append(end_date)
    query += " ORDER BY c.timestamp DESC"
    rows = conn.execute(query, params).fetchall()
    conn.close()

    data = []
    count_normal, count_high = 0, 0
    for r in rows:
        temp = r["temperature"]
        if temp is None:
            status = "ปกติ"
        else:
            status = "สูง" if float(temp) >= 41 else "ปกติ"
        if status == "สูง":
            count_high += 1
        elif status == "ปกติ":
            count_normal += 1
        data.append({
            "rfid_tag": r["rfid_tag"],
            "cow_name": r["cow_name"],
            "gender": r["gender"],
            "breed": r["breed"],
            "temperature": temp,
            "status": status,
            "timestamp": r["timestamp"],
            "image_path": r["image_path"]
        })
    return data, count_normal, count_high


def _normalize_rel(path: str) -> str:
    if not path:
        return ''
    p = str(path).replace('\\', '/').lstrip('/')
    if p.startswith('static/'):
        p = p[len('static/'):]
    return p

def get_data(date=None, temp_min=None, start_time=None, end_time=None):
    conn = sqlite3.connect(COW_DB, timeout=10, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    q = """
        SELECT
            c.id, c.rfid_tag, c.temperature, c.timestamp,
            c.image_path, c.visible_image_path,
            COALESCE(c.cow_name, a.cow_name) AS cow_name,
            COALESCE(c.gender,   a.gender)   AS gender,
            COALESCE(c.breed,    a.breed)    AS breed,
            COALESCE(c.birthdate,a.birthdate)AS birthdate,
            COALESCE(c.weight,   a.weight)   AS weight
        FROM cow_data c
        LEFT JOIN animals a ON c.rfid_tag = a.rfid_tag
        WHERE c.temperature >= ?
    """
    params = [TEMP_THRESHOLD]
    if date:
        q += " AND DATE(c.timestamp)=?"
        params.append(date)
    if temp_min:
        q += " AND c.temperature>=?"
        params.append(temp_min)
    if start_time:
        q += " AND time(c.timestamp)>=?"
        params.append(start_time)
    if end_time:
        q += " AND time(c.timestamp)<=?"
        params.append(end_time)
    q += " ORDER BY c.id DESC"

    rows = conn.execute(q, params).fetchall()
    conn.close()

    # เตรียมข้อมูลให้ template + แก้ path รูป
    data = []
    for r in rows:
        d = dict(r)
        raw = d.get('visible_image_path') or d.get('image_path') or ''
        d['img_rel'] = _normalize_rel(raw)
        # ถ้าย้ายจาก uploads/ ไป images/:
        # if d['img_rel'].startswith('uploads/'):
        #     d['img_rel'] = d['img_rel'].replace('uploads/', 'images/')
        data.append(d)
    return data

@app.route("/details/<int:id>")
def view_details(id):
    if 'user' not in session:
        return redirect(url_for('login'))

    conn = sqlite3.connect(COW_DB, timeout=10, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    row = conn.execute("""
        SELECT
            c.id, c.rfid_tag, c.temperature, c.timestamp,
            c.image_path, c.visible_image_path,
            COALESCE(c.cow_name, a.cow_name) AS cow_name,
            COALESCE(c.gender,   a.gender)   AS gender,
            COALESCE(c.breed,    a.breed)    AS breed,
            COALESCE(c.birthdate,a.birthdate)AS birthdate,
            COALESCE(c.weight,   a.weight)   AS weight
        FROM cow_data c
        LEFT JOIN animals a ON c.rfid_tag = a.rfid_tag
        WHERE c.id = ?
        LIMIT 1
    """, (id,)).fetchone()
    conn.close()

    if not row:
        return "ไม่พบข้อมูล", 404

    cow = dict(row)
    raw = cow.get('visible_image_path') or cow.get('image_path') or ''
    cow['img_rel'] = _normalize_rel(raw)
    return render_template("view.html", cow=cow, active_page="dashboard")

def load_users():
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_users(users):
    with open(USERS_FILE, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=4)

# -------------------- RFID ------------------------
@app.route("/rfid_result/<rfid_tag>", methods=["GET"])
def rfid_result(rfid_tag):
    """อัปเดต cow_data แถวล่าสุดที่ยังไม่มี RFID 
       ถ้าไม่มีให้ insert ใหม่เป็น 'ปกติ'"""
    conn = sqlite3.connect("cow_data.db")
    cur = conn.cursor()

    # หา id ล่าสุดที่ยังไม่มี rfid
    cur.execute("""
        SELECT id FROM cow_data 
        WHERE rfid_tag IS NULL OR rfid_tag='' 
        ORDER BY id DESC 
        LIMIT 1
    """)
    row = cur.fetchone()

    if row:
        last_id = row[0]
        cur.execute("""
            UPDATE cow_data
            SET rfid_tag = ?
            WHERE id = ?
        """, (rfid_tag, last_id))
        print(f"✅ Updated RFID {rfid_tag} on last record (id={last_id})")
    else:
        # ถ้าไม่มีให้ insert record ใหม่
        cur.execute("""
            INSERT INTO cow_data (rfid_tag, temperature, status, timestamp)
            VALUES (?, NULL, 'ปกติ', datetime('now','localtime'))
        """, (rfid_tag,))
        print(f"➕ Inserted RFID {rfid_tag} (ปกติ)")

    conn.commit()
    conn.close()
    return f"RFID {rfid_tag} saved/updated", 200


# ✅ Template filters
@app.template_filter('file_exists')
def file_exists_filter(filename):
    return os.path.exists(filename)

@app.template_filter('filesize')
def filesize_filter(filename):
    if os.path.exists(filename):
        return os.path.getsize(filename)
    return 0

# -------------------- Add Cow ------------------------
@app.route("/add_cow", methods=["GET", "POST"])
def add_cow():
    if request.method == "POST":
        rfid_tag = request.form["rfid_tag"]
        cow_name = request.form["cow_name"]
        gender = request.form.get("gender")
        breed = request.form.get("breed")
        birthdate = request.form.get("birthdate")
        weight = request.form.get("weight")

        conn = sqlite3.connect("cow_data.db")
        c = conn.cursor()
        c.execute("SELECT id FROM animals WHERE rfid_tag=?", (rfid_tag,))
        existing = c.fetchone()
        if existing:
            conn.close()
            return "❌ RFID นี้ถูกลงทะเบียนแล้ว", 400

        c.execute("""
            INSERT INTO animals (rfid_tag, cow_name, gender, breed, birthdate, weight)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (rfid_tag, cow_name, gender, breed, birthdate, weight))

        conn.commit()
        conn.close()
        return redirect(url_for("dashboard"))
    return render_template("add_cow.html")

# -------------------- Dashboard ------------------------
@app.route('/dashboard')
def dashboard():
    if 'user' not in session:
        return redirect(url_for('login'))

    date = request.args.get('date')
    start_hour = request.args.get('start_hour')
    start_min = request.args.get('start_min')
    end_hour = request.args.get('end_hour')
    end_min = request.args.get('end_min')

    start_time = f"{start_hour}:{start_min}" if start_hour and start_min else None
    end_time   = f"{end_hour}:{end_min}" if end_hour and end_min else None

    rows = get_data(date=date, start_time=start_time, end_time=end_time)

    data = []
    for r in rows:
        d = dict(r)
        raw = (d.get('visible_image_path') or d.get('image_path') or '')
        p = str(raw).replace('\\', '/')
        if p.startswith('static/'):
            p = p[len('static/'):]
        d['img_rel'] = p
        data.append(d)

    # ✅ นับจำนวนจาก temperature จริง
    normal_count = 0
    high_count = 0
    for d in data:
        temp = d.get('temperature')
        if temp is not None:
            try:
                if float(temp) >= 41:
                    high_count += 1
                else:
                    normal_count += 1
            except ValueError:
                normal_count += 1
        else:
            normal_count += 1

    return render_template(
        'dashboard.html',
        data=data,
        active_page='dashboard',
        role=session.get('role'),
        username=session.get('user'),
        date_val=date,
        start_hour_val=start_hour,
        start_min_val=start_min,
        end_hour_val=end_hour,
        end_min_val=end_min,
        normal_count=normal_count,
        high_count=high_count
    )

# -------------------- Export Excel ------------------------
@app.route('/export')
def export_excel():
    # ---- รับพารามิเตอร์กรอง ----
    cow_name  = request.args.get('cow_name',  '')
    gender    = request.args.get('gender',    '')
    rfid_tag  = request.args.get('rfid_tag',  '')
    start_date = request.args.get('start_date', '')
    end_date   = request.args.get('end_date',   '')

    # ---- SQL ใช้โครงเดียวกับ get_report_data() ----
    sql = """
        SELECT
            c.rfid_tag, c.temperature, c.timestamp,
            a.cow_name, a.gender, a.breed
        FROM cow_data c
        LEFT JOIN animals a ON c.rfid_tag = a.rfid_tag
        WHERE 1=1
    """
    params = []

    if cow_name:
        sql += " AND a.cow_name = ?"
        params.append(cow_name)
    if gender:
        sql += " AND a.gender = ?"
        params.append(gender)
    if rfid_tag:
        sql += " AND c.rfid_tag = ?"
        params.append(rfid_tag)
    if start_date:
        # ให้เหมือน get_report_data(): ใช้ date() ครอบ
        sql += " AND date(c.timestamp) >= date(?)"
        params.append(start_date)
    if end_date:
        sql += " AND date(c.timestamp) <= date(?)"
        params.append(end_date)

    sql += " ORDER BY c.timestamp DESC"

    # ---- ดึงข้อมูล ----
    conn = sqlite3.connect(COW_DB)
    conn.row_factory = sqlite3.Row
    rows = conn.execute(sql, params).fetchall()
    conn.close()

    # ---- ทำไฟล์ Excel ----
    output = io.BytesIO()
    wb = xlsxwriter.Workbook(output, {'in_memory': True})
    ws = wb.add_worksheet("Report")

    # ---- ฟอร์แมตหัวตารางและวันที่ (จัดกลางทั้งหมด) ----
    center_fmt = wb.add_format({'align': 'center', 'valign': 'vcenter'})
    header_fmt = wb.add_format({'bold': True, 'bg_color': '#DDEBF7',
                            'align': 'center', 'valign': 'vcenter'})
    date_fmt   = wb.add_format({'num_format': 'yyyy-mm-dd hh:mm:ss',
                            'align': 'center', 'valign': 'vcenter'})
    hi_fmt     = wb.add_format({'font_color': 'red', 'bold': True,
                            'align': 'center', 'valign': 'vcenter'})
    normal_fmt = wb.add_format({'font_color': 'green',
                            'align': 'center', 'valign': 'vcenter'})

    headers = ['ชื่อวัว', 'RFID', 'อุณหภูมิ (°C)', 'สถานะ', 'วันเวลา', 'เพศ', 'พันธุ์']
    for col, h in enumerate(headers):
        ws.write(0, col, h, header_fmt)

    # ---- ตั้งคอลัมน์ให้อ่านง่าย + จัดกลางเป็นค่าเริ่มต้นของคอลัมน์ ----
    ws.set_column(0, 0, 18, center_fmt)  # ชื่อวัว
    ws.set_column(1, 1, 18, center_fmt)  # RFID
    ws.set_column(2, 2, 14, center_fmt)  # อุณหภูมิ
    ws.set_column(3, 3, 10, center_fmt)  # สถานะ
    ws.set_column(4, 4, 20, center_fmt)  # วันเวลา
    ws.set_column(5, 6, 14, center_fmt)  # เพศ/พันธุ์
   

    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, max(1, len(rows)), len(headers) - 1)

    # เขียนข้อมูลแถวต่อแถว
    for r_idx, r in enumerate(rows, start=1):
        temp_raw = r['temperature']
        # แปลงอุณหภูมิเป็นตัวเลข (ถ้าเป็นข้อความ)
        t_val = None
        if temp_raw is not None:
            try:
                t_val = float(temp_raw)
            except (TypeError, ValueError):
                t_val = None

        # จัดสถานะแบบเดียวกับ get_report_data()
        if t_val is None:
            status = 'ปกติ'
            status_fmt = None
        else:
            status = 'สูง' if t_val >= FEVER_THRESHOLD else 'ปกติ'
            status_fmt = hi_fmt if status == 'สูง' else normal_fmt

        # เขียนคอลัมน์
        ws.write(r_idx, 0, r['cow_name'] or '')
        ws.write(r_idx, 1, r['rfid_tag'] or '')
        # อุณหภูมิ: ถ้าเป็นตัวเลข ใช้ write_number มิฉะนั้นเขียนเป็นข้อความว่าง
        if t_val is not None:
            ws.write_number(r_idx, 2, t_val)
        else:
            ws.write(r_idx, 2, '')

        ws.write(r_idx, 3, status, status_fmt)

        # วันเวลา: ถ้ารูปแบบ ISO ลองแปลงให้เป็น datetime ของ Excel, ไม่งั้นเขียนเป็นข้อความ
        ts = r['timestamp']
        wrote_datetime = False
        if isinstance(ts, str):
            try:
                # รองรับ 'YYYY-mm-dd HH:MM:SS' หรือ ISO อื่นๆ ของ sqlite
                dt = datetime.fromisoformat(ts.replace('Z', '+00:00')).replace(tzinfo=None)
                ws.write_datetime(r_idx, 4, dt, date_fmt)
                wrote_datetime = True
            except Exception:
                pass
        if not wrote_datetime:
            ws.write(r_idx, 4, ts or '')

        ws.write(r_idx, 5, r['gender'] or '')
        ws.write(r_idx, 6, r['breed'] or '')

        # รูปภาพ: ใส่เป็นลิงก์ (ถ้ามีพาธ/URL), ถ้าไม่มีปล่อยว่าง
      
    wb.close()
    output.seek(0)

    # ตั้งชื่อไฟล์ให้อ่านง่าย
    s = start_date if start_date else 'all'
    e = end_date if end_date else 'all'
    filename = f"cow_report_{s}_{e}.xlsx"

    return send_file(output, download_name=filename, as_attachment=True)

# -------------------- Users ------------------------
@app.route('/users')
def users_page():
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    return render_template('users.html', users=load_users(), active_page='users')

@app.route('/users/add', methods=['GET','POST'])
def add_user():
    # ให้เฉพาะ admin เพิ่มผู้ใช้
    if 'user' not in session or session.get('role') != 'admin':
        return "Forbidden", 403

    if request.method == 'POST':
        username  = (request.form.get('new_username') or "").strip()
        password  = request.form.get('new_password') or ""
        fullname  = (request.form.get('fullname') or "").strip()
        phone     = (request.form.get('phone') or "").strip()
        birthdate = (request.form.get('birthdate') or "").strip()
        address   = (request.form.get('address') or "").strip()
        role      = (request.form.get('role') or "user").strip()  # <-- เพิ่ม role

        if not username or not password:
            return "กรุณากรอกชื่อผู้ใช้และรหัสผ่าน", 400

        users = load_users()
        if username in users:
            return "ชื่อผู้ใช้นี้ถูกใช้งานแล้ว", 400

        # ตรวจ policy เหมือนสมัครสมาชิก
        errors = validate_password(password, username=username, fullname=fullname,
                                   phone=phone, birthdate=birthdate)
        if ENABLE_PWNED_CHECK and pwned_count(password) > 0:
            errors.append("รหัสผ่านนี้เคยปรากฏในฐานข้อมูลรั่วไหล ควรเปลี่ยนรหัสผ่านใหม่")

        if errors:
            return "ไม่ผ่านเงื่อนไขรหัสผ่าน: " + " | ".join(errors), 400

        users[username] = {
            "password_hash": generate_password_hash(password),
            "role": role,
            "fullname": fullname,
            "phone": phone,
            "birthdate": birthdate,
            "address": address
        }
        save_users(users)
        return redirect(url_for('add_user', success=1))

    return render_template('add_user.html')

@app.route('/edit_user/<username>', methods=['GET','POST'])
def edit_user(username):
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))

    users = load_users()
    user = users.get(username)
    if not user:
        return "ไม่พบผู้ใช้", 404

    if request.method == 'POST':
        # -------- 1) อัปเดต Role (ถ้ามีส่งมา) --------
        role = request.form.get('role')
        if role in ('user', 'admin'):
            users[username]['role'] = role

        # -------- 2) อัปเดตรหัสผ่าน (เฉพาะเมื่อกรอก) --------
        new_p  = (request.form.get('new_password')  or '').strip()
        new_p2 = (request.form.get('new_password2') or '').strip()

        if new_p or new_p2:  # กรณีอยากเปลี่ยนรหัส
            if new_p != new_p2:
                return "ยืนยันรหัสผ่านไม่ตรงกัน", 400

            errors = validate_password(
                new_p,
                username=username,
                fullname=user.get('fullname',''),
                phone=user.get('phone',''),
                birthdate=user.get('birthdate','')
            )
            if ENABLE_PWNED_CHECK and pwned_count(new_p) > 0:
                errors.append("รหัสผ่านนี้เคยปรากฏในฐานข้อมูลรั่วไหล ควรเปลี่ยนรหัสผ่านใหม่")
            if errors:
                return "ไม่ผ่านเงื่อนไขรหัสผ่าน: " + " | ".join(errors), 400

            # ✅ เก็บเป็นแฮช และลบฟิลด์เดิม (ถ้ายังมี)
            users[username]['password_hash'] = generate_password_hash(new_p)
            users[username].pop('password', None)

        # -------- 3) บันทึกแล้วกลับหน้ารายการ --------
        save_users(users)
        return redirect(url_for('users_page'))

    return render_template('edit_user.html',
                           username=username,
                           user=user,
                           active_page='users')

@app.route('/delete_user/<username>')
def delete_user(username):
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    if username == session.get('user'):
        return "ลบตัวเองไม่ได้"
    users = load_users()
    if username in users:
        del users[username]
        save_users(users)
    return redirect(url_for('users_page'))

# -------------------- Upload (Pi → Flask) ------------------------
@app.route('/upload', methods=['POST'])
def upload():
    image = request.files.get('image')            # thermal image
    visible_image = request.files.get('visible_image')  # กล้องปกติ
    temperature = request.form.get('temperature')
    rfid_tag = request.form.get('rfid_tag')

    if not temperature:
        return "Missing temperature", 400

    try:
        temp_val = float(temperature.strip())
    except ValueError:
        return "Invalid temperature", 400

    ts = datetime.now().strftime('%Y%m%d_%H%M%S')

    # ดึงข้อมูลวัวจาก animals
    cow_name = gender = breed = birthdate = None
    weight = None
    try:
        conn = sqlite3.connect(ANIMALS_DB)   # ✅ ใช้ animals.db
        cur = conn.cursor()
        cur.execute("""
            SELECT cow_name, gender, breed, birthdate, weight
            FROM animals WHERE rfid_tag = ?
        """, (rfid_tag,))
        cow_info = cur.fetchone()
        conn.close()
        if cow_info:
            cow_name, gender, breed, birthdate, weight = cow_info
    except Exception as e:
        print("⚠️ animals.db query error:", e)

    # -------------------------------
    # กรณีอุณหภูมิสูง (>= 41°C)
    # -------------------------------
    if temp_val >= TEMP_THRESHOLD:
        thermal_fname = f"thermal_{ts}.jpg"
        visible_fname = f"visible_{ts}.jpg"

        rel_thermal = f"static/uploads/{thermal_fname}"
        rel_visible = f"static/uploads/{visible_fname}"

        abs_thermal = os.path.join(os.getcwd(), rel_thermal).replace("\\", "/")
        abs_visible = os.path.join(os.getcwd(), rel_visible).replace("\\", "/")

        os.makedirs(os.path.dirname(abs_thermal), exist_ok=True)
        image.save(abs_thermal)
        visible_image.save(abs_visible)

        conn = sqlite3.connect(COW_DB)
        cur = conn.cursor()
        cur.execute("""
    UPDATE cow_data
    SET temperature=?, status=?, timestamp=datetime('now','localtime'),
        image_path=?, visible_image_path=?,
        cow_name=?, gender=?, breed=?, birthdate=?, weight=?
    WHERE rfid_tag=? 
    ORDER BY id DESC
    LIMIT 1
    """, (
    temp_val, "สูง",
    rel_thermal, rel_visible,
    cow_name, gender, breed, birthdate, weight,
    rfid_tag
    ))
        conn.commit()
        conn.close()

        send_telegram_alert(temp_val, abs_thermal)
        print(f"✅ Saved + Alert: {temp_val} °C (RFID: {rfid_tag})")
        return "บันทึกสำเร็จ", 200

    # -------------------------------
    # กรณีอุณหภูมิปกติ (< 41°C)
    # -------------------------------
    else:
        conn = sqlite3.connect(COW_DB)
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO cow_data (
                temperature, status, timestamp,
                rfid_tag, cow_name, gender, breed, birthdate, weight
            ) VALUES (?, ?, datetime('now','localtime'), ?, ?, ?, ?, ?, ?)
        """, (
            None, "ปกติ",
            rfid_tag, cow_name, gender, breed, birthdate, weight
        ))
        conn.commit()
        conn.close()

        print(f"✅ Saved: ปกติ (RFID: {rfid_tag})")
        return "บันทึกสำเร็จ (ปกติ)", 200


    return "บันทึกสำเร็จ", 200
# -------------------- Delete Image ------------------------
from flask import redirect, url_for

@app.route('/delete_image/<int:image_id>', methods=['POST'])
def delete_image(image_id):
    try:
        conn = sqlite3.connect(COW_DB)
        cur = conn.cursor()
        cur.execute("DELETE FROM cow_data WHERE id=?", (image_id,))
        conn.commit()
        conn.close()
        return redirect(url_for('dashboard'))
    except Exception as e:
        return f"Error: {e}", 500

# -------------------- Realtime ------------------------
@app.route('/realtime')
def realtime_camera():
    if 'user' not in session:
        return redirect(url_for('login'))
    return render_template('realtime.html',
                           active_page='realtime',
                           pi_stream_base=PI_STREAM_BASE)

# -------------------- Report ------------------------
# ---------------------------------------
# Helper Functions
# ---------------------------------------
def calc_age(birthdate_str):
    try:
        birthdate = datetime.strptime(birthdate_str, "%Y-%m-%d")
        today = datetime.today()
        years = today.year - birthdate.year - ((today.month, today.day) < (birthdate.month, birthdate.day))
        return f"{years} ปี"
    except:
        return "-"

# -------------------- Report ------------------------
@app.route("/report", methods=["GET"])
def report_page():
    cow_name   = request.args.get('cow_name', '').strip()
    gender     = request.args.get('gender', '').strip()
    rfid_tag   = request.args.get('rfid_tag', '').strip()
    start_date = request.args.get("start_date", '').strip()
    end_date   = request.args.get("end_date", '').strip()
    breed      = request.args.get('breed', '').strip()
    age_filter = request.args.get('age', '').strip()

    query = """
        SELECT cd.id, cd.rfid_tag, cd.temperature, cd.status, cd.timestamp,
               a.cow_name, a.gender, a.breed, a.birthdate, a.weight
        FROM cow_data cd
        LEFT JOIN animals a ON cd.rfid_tag = a.rfid_tag
        WHERE 1=1
    """
    params = []
    if cow_name:
        query += " AND a.cow_name LIKE ?"
        params.append(f"%{cow_name}%")
    if gender:
        query += " AND a.gender = ?"
        params.append(gender)
    if rfid_tag:
        query += " AND cd.rfid_tag = ?"
        params.append(rfid_tag)
    if start_date:
        query += " AND date(cd.timestamp) >= date(?)"
        params.append(start_date)
    if end_date:
        query += " AND date(cd.timestamp) <= date(?)"
        params.append(end_date)
    if breed:
        query += " AND a.breed = ?"
        params.append(breed)

    query += " ORDER BY cd.timestamp DESC"

    conn = sqlite3.connect(COW_DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute(query, params)
    results = cur.fetchall()

    # ดึงรายชื่อ distinct cow_name & breed สำหรับ filter dropdown
    cow_names = [row["cow_name"] for row in cur.execute("SELECT DISTINCT cow_name FROM animals WHERE cow_name IS NOT NULL")]
    breeds    = [row["breed"]    for row in cur.execute("SELECT DISTINCT breed FROM animals WHERE breed IS NOT NULL")]
    conn.close()

    # ✅ คำนวณอายุ
    processed_results = []
    for r in results:
        d = dict(r)
        d["age"] = calc_age(d.get("birthdate"))
        processed_results.append(d)

    # ✅ นับจำนวนปกติ/สูง
    high_temp_count = sum(1 for r in processed_results if r.get("status") == "สูง")
    normal_temp_count = sum(1 for r in processed_results if r.get("status") != "สูง")

    return render_template("report.html",
                           results=processed_results,
                           cow_names=cow_names,
                           breeds=breeds,
                           cow_name=cow_name,
                           gender=gender,
                           rfid_tag=rfid_tag,
                           start_date=start_date,
                           end_date=end_date,
                           age=age_filter,
                           breed=breed,
                           high_temp_count=high_temp_count,
                           normal_temp_count=normal_temp_count,
                           active_page="report")


@app.route("/api/report_data")
def api_report_data():
    conn = sqlite3.connect(COW_DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("""
        SELECT cd.id, cd.rfid_tag, cd.temperature, cd.status, cd.timestamp,
               a.cow_name, a.gender, a.breed, a.birthdate, a.weight
        FROM cow_data cd
        LEFT JOIN animals a ON cd.rfid_tag = a.rfid_tag
        ORDER BY cd.timestamp DESC
        LIMIT 100
    """)
    
    rows = []
    for r in cur.fetchall():
        d = dict(r)
        d["age"] = calc_age(d.get("birthdate"))  # ✅ คำนวณอายุ
        rows.append(d)

    conn.close()
    return jsonify(rows)


# -------------------- Download PDF ------------------------
@app.route("/download_pdf")
def download_pdf():
    start_date = request.args.get("start_date")
    end_date = request.args.get("end_date")

    cows, count_normal, count_high = get_report_data(start_date, end_date)

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4)
    styles = getSampleStyleSheet()
    th_style = styles["Normal"]
    th_style.fontName = "Sarabun"
    th_style.fontSize = 11

    story = []
    story.append(Paragraph("📑 รายงานข้อมูลวัว", th_style))
    story.append(Spacer(1, 12))

    data = [["แท็ก", "ชื่อ", "เพศ", "พันธุ์", "อุณหภูมิ (°C)", "สถานะ", "เวลา"]]
    for cow in cows:
        data.append([
            cow["rfid_tag"] or "-",
            cow["cow_name"] or "-",
            cow["gender"] or "-",
            cow["breed"] or "-",
            f"{cow['temperature']:.2f}" if cow["temperature"] else "-",
            cow["status"],
            cow["timestamp"]
        ])

    table = Table(data, colWidths=[60, 70, 40, 70, 80, 50, 120])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgreen),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 0), (-1, -1), "Sarabun"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
    ]))

    story.append(table)
    story.append(Spacer(1, 12))
    story.append(Paragraph(f"🐮 จำนวนวัวอุณหภูมิปกติ: {count_normal}", th_style))
    story.append(Paragraph(f"🔥 จำนวนวัวอุณหภูมิสูง: {count_high}", th_style))

    doc.build(story)
    buffer.seek(0)

    return send_file(buffer,
                     as_attachment=True,
                     download_name="cow_report.pdf",
                     mimetype="application/pdf")

# -------------------- Home ------------------------
@app.route('/')
def home():
    if 'user' in session:
        return redirect(url_for('dashboard'))
    return redirect(url_for('login'))

# -------------------- Run App ------------------------
if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)