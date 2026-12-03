import os, secrets, hmac, time
from functools import wraps

from flask import (Flask, render_template, request, redirect, url_for,
                   session, flash, abort)
from werkzeug.exceptions import HTTPException

import sheets

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(16)
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=bool(os.environ.get("RENDER")),
    PERMANENT_SESSION_LIFETIME=12 * 3600,
)

PER_PAGE = 50


def load_users():
    users = {}
    for part in os.environ.get("APP_USERS", "").split(","):
        if ":" in part:
            u, p = part.split(":", 1)
            if u.strip() and p:
                users[u.strip()] = p
    return users


USERS = load_users()


def csrf_token():
    if "csrf" not in session:
        session["csrf"] = secrets.token_hex(16)
    return session["csrf"]


app.jinja_env.globals["csrf_token"] = csrf_token


@app.before_request
def check_csrf():
    if request.method == "POST":
        if not hmac.compare_digest(request.form.get("csrf", ""), session.get("csrf", "x")):
            abort(400)


def login_required(f):
    @wraps(f)
    def w(*a, **k):
        if not session.get("user"):
            return redirect(url_for("login"))
        return f(*a, **k)
    return w


@app.errorhandler(Exception)
def on_error(e):
    if isinstance(e, HTTPException):
        return e
    app.logger.exception(e)
    msg = f"{type(e).__name__}: {str(e)[:300]}" if session.get("user") else "Bir hata oluştu."
    return render_template("error.html", msg=msg), 500


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        if not USERS:
            flash("Sunucuda APP_USERS tanımlı değil.", "err")
        else:
            u = request.form.get("username", "").strip()
            p = request.form.get("password", "")
            pw = USERS.get(u)
            if pw is not None and hmac.compare_digest(pw.encode(), p.encode()):
                session.clear()
                session["user"] = u
                session.permanent = True
                return redirect(url_for("index"))
            time.sleep(1)
            flash("Kullanıcı adı veya şifre hatalı.", "err")
    return render_template("login.html")


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
@login_required
def index():
    cards = []
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        cards.append({"i": i, "title": tb["title"], "count": len(tb["rows"])})
    return render_template("index.html", cards=cards)


@app.route("/yenile", methods=["POST"])
@login_required
def refresh():
    sheets.invalidate()
    flash("Veriler Google E-Tablo'dan yeniden okunacak.", "ok")
    return redirect(request.referrer or url_for("index"))


@app.route("/sheet/<int:i>")
@login_required
def sheet_view(i):
    tb = sheets.get_table(i)
    if not tb:
        abort(404)
    q = request.args.get("q", "").strip()
    rows = [r for r in tb["rows"] if sheets.match(q, r[2])] if q else tb["rows"]
    total = len(rows)
    pages = max(1, (total + PER_PAGE - 1) // PER_PAGE)
    try:
        page = int(request.args.get("page", 1))
    except ValueError:
        page = 1
    page = min(max(1, page), pages)
    rows = rows[(page - 1) * PER_PAGE: page * PER_PAGE]
    return render_template("sheet.html", tb=tb, rows=rows, q=q, page=page,
                           pages=pages, total=total)


@app.route("/search")
@login_required
def search():
    q = request.args.get("q", "").strip()
    results = []
    if q:
        for i, _t in enumerate(sheets.titles()):
            tb = sheets.get_table(i)
            hits = [r for r in tb["rows"] if sheets.match(q, r[2])]
            if hits:
                results.append({"tb": tb, "rows": hits[:50], "total": len(hits)})
    return render_template("search.html", q=q, results=results)


def read_form(n):
    return [request.form.get(f"c{j}", "").strip() for j in range(n)]


@app.route("/sheet/<int:i>/add", methods=["GET", "POST"])
@login_required
def add(i):
    tb = sheets.get_table(i)
    if not tb:
        abort(404)
    n = len(tb["header"])
    if request.method == "POST":
        values = read_form(n)
        if not any(values):
            flash("Boş kayıt eklenemez.", "err")
        else:
            row = sheets.append_row(i, values)
            sheets.log(session["user"], "EKLE", tb["title"], row, " | ".join(v for v in values if v))
            flash(f"Kayıt eklendi (satır {row}).", "ok")
            return redirect(url_for("sheet_view", i=i, page=999999))
    else:
        values = [""] * n
        values[0] = sheets.next_number(tb)
    return render_template("form.html", tb=tb, values=values, mode="add", row=None, orig="")


@app.route("/sheet/<int:i>/edit/<int:row>", methods=["GET", "POST"])
@login_required
def edit(i, row):
    tb = sheets.get_table(i)
    if not tb:
        abort(404)
    cur = next((r for r in tb["rows"] if r[0] == row), None)
    if not cur:
        abort(404)
    n = len(tb["header"])
    if request.method == "POST":
        values = read_form(n)
        try:
            changes = sheets.update_row(i, row, values, request.form.get("orig", ""))
        except sheets.Conflict:
            flash("Bu kayıt siz düzeltirken başka biri tarafından değiştirilmiş. "
                  "Güncel hali yüklendi, değişikliği tekrar yapın.", "err")
            return redirect(url_for("edit", i=i, row=row))
        if changes:
            sheets.log(session["user"], "DÜZELT", tb["title"], row, " ; ".join(changes))
            flash("Kayıt güncellendi.", "ok")
        else:
            flash("Değişiklik yapılmadı.", "ok")
        return redirect(url_for("sheet_view", i=i, q=request.form.get("back_q", "")))
    return render_template("form.html", tb=tb, values=cur[1], mode="edit", row=row,
                           orig=sheets.row_hash(cur[1]))
@app.context_processor
def nav():
    if session.get("user"):
        try:
            return {"nav_sheets": list(enumerate(sheets.titles()))}
        except Exception:
            pass
    return {"nav_sheets": []}
