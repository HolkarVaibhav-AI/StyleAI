# app.py — ShopIQ Flask Application
# Run: python app.py
# Install: pip install flask openpyxl bcrypt

import os, re, sqlite3, secrets
from pathlib import Path
from datetime import datetime
from functools import wraps

import bcrypt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from flask import (Flask, render_template, request, redirect,
                   url_for, session, flash, g)

from predictor import predict

# ── CONFIG ─────────────────────────────────────────────────
app = Flask(__name__, template_folder=".")
app.secret_key = os.environ.get("SECRET_KEY", secrets.token_hex(32))

DB_PATH    = Path("shopiq.db")
EXCEL_PATH = Path("data/submissions.xlsx")
EXCEL_PATH.parent.mkdir(parents=True, exist_ok=True)

CATEGORIES = ["cloth", "footwear", "cosmetics"]
PLATFORMS  = {
    "cloth":     ["amazon", "flipkart"],
    "footwear":  ["amazon", "flipkart"],
    "cosmetics": ["amazon", "flipkart", "nykaa"],
}

# ── FORM FIELDS per category+platform ──────────────────────
FORM_FIELDS = {
    "cloth": {
        "amazon":   [
            {"name":"price_range","label":"Price Range (₹)","type":"select",
             "options":["Under 500","500-1000","1000-2000","2000-5000","5000+"]},
            {"name":"gender","label":"Gender","type":"select","options":["Female","Male","Unisex"]},
            {"name":"size","label":"Size","type":"select","options":["XS","S","M","L","XL","XXL","3XL"]},
            {"name":"occasion","label":"Occasion","type":"select",
             "options":["Casual","Formal","Wedding","Festival","Sports","Party"]},
            {"name":"color_pref","label":"Colour Preference","type":"select",
             "options":["Neutral","Bright","Dark","Pastel","Printed"]},
            {"name":"brand_pref","label":"Brand (optional)","type":"text","placeholder":"e.g. Myntra, H&M, any"},
        ],
        "flipkart": [
            {"name":"price_range","label":"Price Range (₹)","type":"select",
             "options":["Under 500","500-1000","1000-2000","2000-5000","5000+"]},
            {"name":"gender","label":"Gender","type":"select","options":["Female","Male","Unisex"]},
            {"name":"size","label":"Size","type":"select","options":["XS","S","M","L","XL","XXL","3XL"]},
            {"name":"occasion","label":"Occasion","type":"select",
             "options":["Casual","Formal","Wedding","Festival","Sports","Party"]},
            {"name":"color_pref","label":"Colour Preference","type":"select",
             "options":["Neutral","Bright","Dark","Pastel","Printed"]},
            {"name":"brand_pref","label":"Brand (optional)","type":"text","placeholder":"e.g. Roadster, any"},
        ],
    },
    "footwear": {
        "amazon":   [
            {"name":"price_range","label":"Price Range (₹)","type":"select",
             "options":["Under 500","500-1500","1500-3000","3000-6000","6000+"]},
            {"name":"gender","label":"Gender","type":"select","options":["Female","Male","Unisex"]},
            {"name":"shoe_size","label":"Shoe Size (UK)","type":"select",
             "options":["3","4","5","6","7","8","9","10","11","12"]},
            {"name":"foot_type","label":"Foot Type","type":"select",
             "options":["Normal","Flat","Wide","Narrow","High Arch"]},
            {"name":"use_case","label":"Use Case","type":"select",
             "options":["Daily","Formal","Sports","Trekking","Party"]},
            {"name":"brand_pref","label":"Brand (optional)","type":"text","placeholder":"e.g. Nike, any"},
        ],
        "flipkart": [
            {"name":"price_range","label":"Price Range (₹)","type":"select",
             "options":["Under 500","500-1500","1500-3000","3000-6000","6000+"]},
            {"name":"gender","label":"Gender","type":"select","options":["Female","Male","Unisex"]},
            {"name":"shoe_size","label":"Shoe Size (UK)","type":"select",
             "options":["3","4","5","6","7","8","9","10","11","12"]},
            {"name":"foot_type","label":"Foot Type","type":"select",
             "options":["Normal","Flat","Wide","Narrow","High Arch"]},
            {"name":"use_case","label":"Use Case","type":"select",
             "options":["Daily","Formal","Sports","Trekking","Party"]},
            {"name":"brand_pref","label":"Brand (optional)","type":"text","placeholder":"e.g. Puma, any"},
        ],
    },
    "cosmetics": {
        "amazon":   [
            {"name":"price_range","label":"Price Range (₹)","type":"select",
             "options":["Under 300","300-800","800-1500","1500-3000","3000+"]},
            {"name":"skin_type","label":"Skin Type","type":"select",
             "options":["Normal","Oily","Dry","Combination","Sensitive"]},
            {"name":"skin_tone","label":"Skin Tone","type":"select",
             "options":["Fair","Wheatish","Medium","Dusky","Dark"]},
            {"name":"concern","label":"Main Skin Concern","type":"select",
             "options":["Hydration","Acne","Anti-aging","Brightening","Pores","Redness","Sun Protection"]},
            {"name":"product_type","label":"Product Type","type":"select",
             "options":["Moisturiser","Serum","Face Wash","Sunscreen","Toner","Mask","Foundation","Lipstick"]},
            {"name":"brand_pref","label":"Brand (optional)","type":"text","placeholder":"e.g. Lakme, any"},
        ],
        "flipkart": [
            {"name":"price_range","label":"Price Range (₹)","type":"select",
             "options":["Under 300","300-800","800-1500","1500-3000","3000+"]},
            {"name":"skin_type","label":"Skin Type","type":"select",
             "options":["Normal","Oily","Dry","Combination","Sensitive"]},
            {"name":"skin_tone","label":"Skin Tone","type":"select",
             "options":["Fair","Wheatish","Medium","Dusky","Dark"]},
            {"name":"concern","label":"Main Skin Concern","type":"select",
             "options":["Hydration","Acne","Anti-aging","Brightening","Pores","Redness","Sun Protection"]},
            {"name":"product_type","label":"Product Type","type":"select",
             "options":["Moisturiser","Serum","Face Wash","Sunscreen","Toner","Mask","Foundation","Lipstick"]},
            {"name":"brand_pref","label":"Brand (optional)","type":"text","placeholder":"e.g. Maybelline, any"},
        ],
        "nykaa": [
            {"name":"price_range","label":"Price Range (₹)","type":"select",
             "options":["Under 300","300-800","800-1500","1500-3000","3000+"]},
            {"name":"skin_type","label":"Skin Type","type":"select",
             "options":["Normal","Oily","Dry","Combination","Sensitive"]},
            {"name":"skin_tone","label":"Skin Tone","type":"select",
             "options":["Fair","Wheatish","Medium","Dusky","Dark"]},
            {"name":"concern","label":"Main Skin Concern","type":"select",
             "options":["Hydration","Acne","Anti-aging","Brightening","Pores","Redness","Sun Protection"]},
            {"name":"product_type","label":"Product Type","type":"select",
             "options":["Moisturiser","Serum","Face Wash","Sunscreen","Toner","Mask","Foundation","Lipstick","Kajal","Blush"]},
            {"name":"brand_pref","label":"Brand (optional)","type":"text","placeholder":"e.g. Nykaa Naturals, any"},
        ],
    },
}

# Platform search URL builders
SEARCH_URLS = {
    "amazon":   lambda q: f"https://www.amazon.in/s?k={q.replace(' ','+')}",
    "flipkart": lambda q: f"https://www.flipkart.com/search?q={q.replace(' ','+')}",
    "nykaa":    lambda q: f"https://www.nykaa.com/search/result/?q={q.replace(' ','+')}",
}

# ── DATABASE ────────────────────────────────────────────────
def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
    return g.db

@app.teardown_appcontext
def close_db(e=None):
    db = g.pop("db", None)
    if db: db.close()

def init_db():
    db = sqlite3.connect(DB_PATH)
    db.executescript("""
        CREATE TABLE IF NOT EXISTS users (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            name       TEXT    NOT NULL,
            email      TEXT    NOT NULL UNIQUE,
            phone      TEXT,
            password   TEXT    NOT NULL,
            created_at TEXT    DEFAULT (datetime('now','localtime'))
        );
        CREATE TABLE IF NOT EXISTS submissions (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id     INTEGER REFERENCES users(id),
            category    TEXT,
            platform    TEXT,
            params      TEXT,
            prediction  TEXT,
            score       INTEGER,
            submitted_at TEXT  DEFAULT (datetime('now','localtime'))
        );
    """)
    db.commit()
    db.close()

init_db()

# ── EXCEL ───────────────────────────────────────────────────
EXCEL_HEADERS = [
    "ID","User Name","Email","Category","Platform",
    "Price Range","Brand","Size/Skin Type","Occasion/Concern",
    "Predicted Product","Match Score","Submitted At"
]

def init_excel():
    if EXCEL_PATH.exists(): return
    wb = openpyxl.Workbook(); ws = wb.active
    ws.title = "ShopIQ Submissions"
    hfill = PatternFill("solid", fgColor="1E3A5F")
    for i, h in enumerate(EXCEL_HEADERS, 1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = Font(bold=True, color="FFFFFF", size=11)
        c.fill = hfill
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = max(18, len(h)+4)
    ws.row_dimensions[1].height = 22
    wb.save(EXCEL_PATH)

init_excel()

def save_to_excel(user_name, email, category, platform, params, result):
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb.active
    nrow = ws.max_row + 1
    fill = PatternFill("solid", fgColor="EEF4FB" if nrow%2==0 else "FFFFFF")
    vals = [
        ws.max_row,        # ID (row number)
        user_name, email,
        category.title(), platform.title(),
        params.get("price_range",""),
        params.get("brand_pref",""),
        params.get("size") or params.get("shoe_size") or params.get("skin_type",""),
        params.get("occasion") or params.get("use_case") or params.get("concern",""),
        result.get("product",""),
        result.get("score",""),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    ]
    for col, val in enumerate(vals, 1):
        c = ws.cell(row=nrow, column=col, value=val)
        c.fill = fill
        c.alignment = Alignment(vertical="center")
    wb.save(EXCEL_PATH)
    print(f"✓ Excel updated → row {nrow} for {email} [{category}/{platform}]")

# ── AUTH HELPERS ────────────────────────────────────────────
def hash_pw(pw): return bcrypt.hashpw(pw.encode(), bcrypt.gensalt(12)).decode()
def check_pw(pw, h): return bcrypt.checkpw(pw.encode(), h.encode())
def san(s, n=200): return re.sub(r"[<>\"';]","", str(s)).strip()[:n]
def valid_email(e): return bool(re.match(r"^[^\s@]+@[^\s@]+\.[^\s@]+$", e))

def login_required(f):
    @wraps(f)
    def wrapped(*a, **kw):
        if "user_id" not in session:
            flash("Please log in to continue.", "warn")
            return redirect(url_for("auth"))
        return f(*a, **kw)
    return wrapped

# ══════════════════════════════════════════════════════════════
# ROUTES
# ══════════════════════════════════════════════════════════════

@app.route("/")
def index():
    if "user_id" in session:
        return redirect(url_for("category"))
    return redirect(url_for("auth"))

# ── AUTH (combined login + register) ───────────────────────
@app.route("/auth", methods=["GET","POST"])
def auth():
    if "user_id" in session:
        return redirect(url_for("category"))

    if request.method == "POST":
        mode = request.form.get("mode")  # "login" or "register"
        db   = get_db()

        if mode == "register":
            name  = san(request.form.get("name",""))
            email = san(request.form.get("email","")).lower()
            phone = san(request.form.get("phone",""))
            pw    = request.form.get("password","")
            pw2   = request.form.get("password2","")

            if not name or len(name)<2:
                flash("Please enter your full name.", "error"); return render_template("auth.html")
            if not valid_email(email):
                flash("Please enter a valid email address.", "error"); return render_template("auth.html")
            if len(pw)<8 or not re.search(r"[A-Z]",pw) or not re.search(r"\d",pw):
                flash("Password must be 8+ chars with at least one uppercase letter and number.", "error")
                return render_template("auth.html")
            if pw != pw2:
                flash("Passwords do not match.", "error"); return render_template("auth.html")
            if db.execute("SELECT id FROM users WHERE email=?", (email,)).fetchone():
                flash("An account with this email already exists.", "error"); return render_template("auth.html")

            db.execute("INSERT INTO users (name,email,phone,password) VALUES (?,?,?,?)",
                       (name, email, phone, hash_pw(pw)))
            db.commit()
            flash("Account created! Please log in.", "success")
            return redirect(url_for("auth"))

        elif mode == "login":
            email = san(request.form.get("email","")).lower()
            pw    = request.form.get("password","")
            user  = db.execute("SELECT * FROM users WHERE email=?", (email,)).fetchone()

            if not user or not check_pw(pw, user["password"]):
                flash("Invalid email or password.", "error")
                return render_template("auth.html")

            session.permanent = True
            session["user_id"]   = user["id"]
            session["user_name"] = user["name"]
            session["user_email"]= user["email"]
            return redirect(url_for("category"))

    return render_template("auth.html")

@app.route("/logout")
def logout():
    session.clear()
    flash("You have been signed out.", "info")
    return redirect(url_for("auth"))

# ── CATEGORY SELECTION ──────────────────────────────────────
@app.route("/category")
@login_required
def category():
    return render_template("category.html", name=session["user_name"])

# ── PLATFORM SELECTION ──────────────────────────────────────
@app.route("/platform/<category>")
@login_required
def platform(category):
    if category not in CATEGORIES:
        flash("Invalid category.", "error")
        return redirect(url_for("category"))
    platforms = PLATFORMS.get(category, [])
    return render_template("platform.html",
                           category=category,
                           platforms=platforms,
                           name=session["user_name"])

# ── INPUT FORM ──────────────────────────────────────────────
@app.route("/form/<category>/<platform_name>", methods=["GET","POST"])
@login_required
def form(category, platform_name):
    if category not in CATEGORIES:
        flash("Invalid category.", "error"); return redirect(url_for("category"))

    valid_plats = PLATFORMS.get(category, [])
    if platform_name not in valid_plats:
        flash("Invalid platform for this category.", "error")
        return redirect(url_for("platform", category=category))

    fields = FORM_FIELDS.get(category, {}).get(platform_name, [])

    if request.method == "POST":
        # Collect & sanitise form params
        params = {}
        for field in fields:
            val = san(request.form.get(field["name"], ""))
            params[field["name"]] = val

        # Run prediction
        result = predict(category, platform_name, params)

        # Save to SQLite
        db = get_db()
        import json
        db.execute(
            "INSERT INTO submissions (user_id,category,platform,params,prediction,score) VALUES (?,?,?,?,?,?)",
            (session["user_id"], category, platform_name,
             json.dumps(params), result["product"], result.get("score",0))
        )
        db.commit()

        # Save to Excel
        save_to_excel(
            session["user_name"], session["user_email"],
            category, platform_name, params, result
        )

        # Build platform search URL
        search_url = SEARCH_URLS.get(platform_name, lambda q: "#")(result["product"])

        return render_template("result.html",
                               result=result,
                               category=category,
                               platform=platform_name,
                               params=params,
                               search_url=search_url,
                               name=session["user_name"])

    return render_template("form.html",
                           category=category,
                           platform=platform_name,
                           fields=fields,
                           name=session["user_name"])

# ── HISTORY (bonus) ─────────────────────────────────────────
@app.route("/history")
@login_required
def history():
    import json
    db   = get_db()
    rows = db.execute(
        "SELECT * FROM submissions WHERE user_id=? ORDER BY submitted_at DESC LIMIT 20",
        (session["user_id"],)
    ).fetchall()
    parsed = []
    for r in rows:
        d = dict(r)
        try: d["params"] = json.loads(d["params"])
        except: d["params"] = {}
        parsed.append(d)
    return render_template("history.html", rows=parsed, name=session["user_name"])

if __name__ == "__main__":
    print("""
┌─────────────────────────────────────────┐
│  ShopIQ — AI Product Recommender        │
│  http://localhost:5000                  │
│  Excel → data/submissions.xlsx          │
│  DB    → shopiq.db                      │
└─────────────────────────────────────────┘
""")
    app.run(debug=True, port=5000)
