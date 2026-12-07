import os, io, re, secrets, hmac, time
from datetime import datetime
from functools import wraps

from flask import (Flask, render_template, request, redirect, url_for,
                   session, flash, abort, send_file)
from werkzeug.exceptions import HTTPException
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import sheets
import finance

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(16)
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=bool(os.environ.get("RENDER")),
    PERMANENT_SESSION_LIFETIME=12 * 3600,
)
app.jinja_env.filters["fold"] = sheets.fold
app.jinja_env.filters["tl"] = finance.tl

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


@app.context_processor
def nav():
    if session.get("user"):
        try:
            return {"nav_sheets": list(enumerate(sheets.titles()))}
        except Exception:
            pass
    return {"nav_sheets": []}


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


# ---------- Ek kişiler yardımcıları ----------
def _pline(p):
    a, sc, tc, vg = p
    t = a or ""
    if sc:
        t += f" ({sc})"
    if tc:
        t += f" TC:{tc}"
    if vg:
        t += f" VN:{vg}"
    return t.strip()


def _ptext(ps):
    return "\n".join(_pline((a, s, tc, v)) for _r, a, s, tc, v in ps)


def extra_txt(tb):
    """Ek kişi destekleyen sayfa için {satır no: metin}; diğer sayfalarda None."""
    if not sheets.is_linked(tb["title"]):
        return None
    g = sheets.people_groups()
    k0 = sheets.fold(tb["title"].strip())
    out = {}
    for rn, vals, _f in tb["rows"]:
        sn = vals[0].strip()
        if sn and (k0, sn) in g:
            out[rn] = _ptext(g[(k0, sn)])
    return out


def people_of(tb, sn):
    if not sn:
        return []
    g = sheets.people_groups()
    return [(a, s, tc, v) for _r, a, s, tc, v in g.get((sheets.fold(tb["title"].strip()), sn), [])]


def read_people():
    cols = [request.form.getlist(k) for k in ("pk_ad", "pk_sicil", "pk_tc", "pk_vergi")]
    out = []
    for row in zip(*cols):
        row = tuple(x.strip() for x in row)
        if any(row):
            out.append(row)
    return out


def safe_back(v):
    """Geri dönüş adresi yalnızca sitenin kendi içinden (/...) olabilir."""
    v = (v or "").strip()
    return v if v.startswith("/") and not v.startswith("//") and "\\" not in v else ""


@app.context_processor
def ctx_here():
    return {"here": request.full_path.rstrip("?")}


def _ad_ok(tb, values):
    c = finance._cols(tb["header"])
    return ("ad" not in c) or bool(values[c["ad"]].strip())


def _ad_col(tb, linked):
    return finance._cols(tb["header"]).get("ad") if linked else None


def apply_names(tb, values, people):
    """Kişiler bölümü ana satırdaki ADI SOYARI hücresini belirler (alt alta)."""
    c = finance._cols(tb["header"])
    names = [p[0] for p in people if p[0]]
    if "ad" in c and names:
        values[c["ad"]] = "\n".join(names)
    return values


def seed_people(tb, vals):
    """Eski kayıtlarda KİŞİLER satırı yoksa formu mevcut ad(lar)dan hazırla."""
    c = finance._cols(tb["header"])
    names = [x.strip() for x in (vals[c["ad"]] if "ad" in c else "").split("\n") if x.strip()]

    def one(k):
        return vals[c[k]].strip() if k in c else ""
    if len(names) <= 1:
        return [(names[0] if names else "", one("sicil"), one("tc"), one("vergi"))]
    return [(n, "", "", "") for n in names]


def sync_siciller(tb, values, people):
    """Kaçak inşaat kaydı kaydedilince kişiyi SİCİLLER sayfasına ekle / boş alanlarını doldur."""
    if not sheets.is_linked(tb["title"]):
        return
    try:
        c = finance._cols(tb["header"])
        items = []
        if "sicil" in c:
            sl = finance.split_sicil(values[c["sicil"]])

            def one(k):
                return values[c[k]].strip().replace("\n", " / ") if k in c and len(sl) == 1 else ""
            for sc in sl:
                items.append((sc, one("ad"), one("tc"), one("vergi")))
        for a, sc, tc, vg in people:
            if sc:
                items.append((sc, a, tc, vg))
        if items:
            sheets.upsert_people(items)
    except Exception as e:
        app.logger.exception(e)


def _hit(q, r, ex):
    extra = sheets.fold(ex.get(r[0], "")) if ex else ""
    return sheets.match(q, r[2] + " " + extra)


# ---------- Sayfalar ----------
@app.route("/")
@login_required
def index():
    cards = []
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        cards.append({"i": i, "title": tb["title"], "count": len(tb["rows"])})
    fin, top = None, []
    try:
        fin = finance.summary()
        top = sorted([e for e in fin["by"].values() if e["kalan"] > 0],
                     key=lambda e: -e["kalan"])[:10]
    except Exception as e:
        app.logger.exception(e)
    return render_template("index.html", cards=cards, fin=fin, top=top,
                           sic_i=sheets.find_sheet("siciller"))


@app.route("/sicil")
@login_required
def sicil():
    q = request.args.get("s", "").strip()
    fin = finance.summary()
    if not q:
        return render_template("sicil.html", mode="list", q=q, cands=[], fin=fin)
    key = finance.skey(q)
    by, pidx = fin["by"], fin["pidx"]
    if key in by or key in pidx:
        e = dict(by.get(key) or {"key": key, "sicil": pidx[key]["sicil"], "ad": " / ".join(pidx[key]["names"][:3]),
                                 "borc": finance.D0, "odeme": finance.D0, "kalan": finance.D0,
                                 "borclar": [], "odemeler": []})
        e["tc"] = ", ".join(pidx.get(key, {}).get("tc", []))
        e["vergi"] = ", ".join(pidx.get(key, {}).get("vergi", []))
        return render_template("sicil.html", mode="card", e=e, fin=fin, q=q,
                               recs=finance.linked_records(key), sic_i=sheets.find_sheet("siciller"))
    cands = finance.find_candidates(q, fin)
    if len(cands) == 1:
        return redirect(url_for("sicil", s=cands[0]["sicil"]))
    return render_template("sicil.html", mode="list", q=q, cands=cands[:50], fin=fin)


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
    ex = extra_txt(tb)
    rows = [r for r in tb["rows"] if _hit(q, r, ex)] if q else tb["rows"]
    total = len(rows)
    pages = max(1, (total + PER_PAGE - 1) // PER_PAGE)
    try:
        page = int(request.args.get("page", 1))
    except ValueError:
        page = 1
    page = min(max(1, page), pages)
    rows = rows[(page - 1) * PER_PAGE: page * PER_PAGE]
    return render_template("sheet.html", tb=tb, rows=rows, q=q, page=page,
                           pages=pages, total=total, extra=ex)


@app.route("/search")
@login_required
def search():
    q = request.args.get("q", "").strip()
    results = []
    if q:
        for i, _t in enumerate(sheets.titles()):
            tb = sheets.get_table(i)
            ex = extra_txt(tb)
            hits = [r for r in tb["rows"] if _hit(q, r, ex)]
            if hits:
                results.append({"tb": tb, "rows": hits[:50], "total": len(hits), "extra": ex})
    cands = []
    if q:
        try:
            cands = finance.find_candidates(q, finance.summary())[:10]
        except Exception as e:
            app.logger.exception(e)
    return render_template("search.html", q=q, results=results, cands=cands)


def read_form(n):
    return [request.form.get(f"c{j}", "").strip() for j in range(n)]


@app.route("/sheet/<int:i>/add", methods=["GET", "POST"])
@login_required
def add(i):
    tb = sheets.get_table(i)
    if not tb:
        abort(404)
    n = len(tb["header"])
    linked = sheets.is_linked(tb["title"])
    fin = finance.is_finance(tb["title"])
    people = []
    if request.method == "POST":
        values = read_form(n)
        people = read_people() if linked else []
        if linked:
            values = apply_names(tb, values, people)
        sn = values[0].strip()
        err = None
        if not any(values):
            err = "Boş kayıt eklenemez."
        elif linked and not _ad_ok(tb, values):
            err = "En az bir kişi (ad soyad) girmelisin."
        elif fin:
            values, err = finance.prepare(tb, values)
        elif linked and sn and sn in {r[1][0].strip() for r in tb["rows"]}:
            err = f"S.N. {sn} bu sayfada zaten var. Ek kişilerin karışmaması için her kayıtta farklı olmalı."
        elif linked and people and not sn:
            err = "Kişileri dosyayla eşleştirmek için S.N. (dosya no) dolu olmalı."
        if not err:
            err = (finance.check_ids(tb, values) or finance.check_people(people)
                   or finance.check_siciller(tb, values))
        if err:
            flash(err, "err")
        else:
            row = sheets.append_row(i, values)
            detail = " | ".join(v for v in values if v)
            if linked and people:
                sheets.save_people(tb["title"], sn, sn, people)
                detail += " | KİŞİLER: " + "; ".join(_pline(p) for p in people)
            sync_siciller(tb, values, people)
            sheets.log(session["user"], "EKLE", tb["title"], row, detail)
            flash(f"Kayıt eklendi (satır {row}).", "ok")
            if fin:
                return redirect(url_for("sicil", s=finance.sicil_of(tb, values)))
            return redirect(url_for("sheet_view", i=i, page=999999))
    else:
        values = [""] * n
        values[0] = sheets.next_number(tb)
        if linked:
            people = [("", "", "", "")]
        if fin:
            values = finance.prefill(tb, values, request.args, _today())
    return render_template("form.html", tb=tb, values=values, mode="add", row=None,
                           orig="", linked=linked, people=people, ad_col=_ad_col(tb, linked))


@app.route("/sheet/<int:i>/view/<int:row>")
@login_required
def view(i, row):
    tb = sheets.get_table(i)
    if not tb:
        abort(404)
    cur = next((r for r in tb["rows"] if r[0] == row), None)
    if not cur:
        abort(404)
    back = safe_back(request.args.get("back"))
    c = finance._cols(tb["header"])
    fields = [(h, v) for h, v in zip(tb["header"], cur[1]) if v.strip()]
    linked = sheets.is_linked(tb["title"])
    persons, sicils = [], []
    by = {}
    try:
        by = finance.summary()["by"]
    except Exception as e:
        app.logger.exception(e)
    if linked:
        for a, sc, tc, vg in people_of(tb, cur[1][0].strip()):
            e = by.get(finance.skey(sc)) if sc else None
            persons.append({"ad": a, "sicil": sc, "tc": tc, "vergi": vg,
                            "kalan": e["kalan"] if e else None})
    elif "sicil" in c:
        for sc in finance.split_sicil(cur[1][c["sicil"]]):
            e = by.get(finance.skey(sc))
            sicils.append({"sicil": sc, "kalan": e["kalan"] if e else None})
    return render_template("view.html", tb=tb, row=row, fields=fields, linked=linked,
                           persons=persons, sicils=sicils, back=back)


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
    linked = sheets.is_linked(tb["title"])
    fin = finance.is_finance(tb["title"])
    old_sn = cur[1][0].strip()
    old_people = people_of(tb, old_sn) if linked else []
    back = safe_back(request.values.get("back"))
    if request.method == "POST":
        values = read_form(n)
        people = read_people() if linked else []
        if linked:
            values = apply_names(tb, values, people)
        new_sn = values[0].strip()
        err = None
        if fin:
            values, err = finance.prepare(tb, values)
        elif linked:
            others = {r[1][0].strip() for r in tb["rows"] if r[0] != row}
            if not _ad_ok(tb, values):
                err = "En az bir kişi (ad soyad) girmelisin."
            elif new_sn and new_sn in others:
                err = f"S.N. {new_sn} başka bir kayıtta var. Farklı bir numara yaz."
            elif people and not new_sn:
                err = "Kişileri dosyayla eşleştirmek için S.N. (dosya no) dolu olmalı."
        if not err:
            err = (finance.check_ids(tb, values) or finance.check_people(people)
                   or finance.check_siciller(tb, values, row))
        if err:
            flash(err, "err")
            return render_template("form.html", tb=tb, values=values, mode="edit", row=row,
                                   orig=request.form.get("orig", ""), linked=linked, people=people,
                                   ad_col=_ad_col(tb, linked), back=back)
        try:
            changes = sheets.update_row(i, row, values, request.form.get("orig", ""))
        except sheets.Conflict:
            flash("Bu kayıt siz düzeltirken başka biri tarafından değiştirilmiş. "
                  "Güncel hali yüklendi, değişikliği tekrar yapın.", "err")
            return redirect(url_for("edit", i=i, row=row, back=back or None))
        if linked:
            sheets.save_people(tb["title"], old_sn, new_sn, people)
            sync_siciller(tb, values, people)
            if people != old_people:
                changes.append("Kişiler: " + ("; ".join(_pline(p) for p in people) or "(yok)"))
        if changes:
            sheets.log(session["user"], "DÜZELT", tb["title"], row, " ; ".join(changes))
            flash("Kayıt güncellendi.", "ok")
        else:
            flash("Değişiklik yapılmadı.", "ok")
        if back:
            return redirect(back)
        if fin:
            return redirect(url_for("sicil", s=finance.sicil_of(tb, values)))
        return redirect(url_for("sheet_view", i=i, q=request.form.get("back_q", "")))
    return render_template("form.html", tb=tb, values=cur[1], mode="edit", row=row,
                           orig=sheets.row_hash(cur[1]), linked=linked,
                           people=(old_people or seed_people(tb, cur[1])) if linked else [],
                           ad_col=_ad_col(tb, linked), back=back)


# ===================== RAPOR (Excel indirme) =====================
_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_NUM = re.compile(r"-?\d{1,3}(\.\d{3})+(,\d+)?|-?\d+(,\d+)?")


def _safe_title(t, used):
    t = re.sub(r"[\\/*?:\[\]]", "-", t).strip()[:31] or "Sayfa"
    base, k = t, 2
    while t.lower() in used:
        t = f"{base[:28]}_{k}"
        k += 1
    used.add(t.lower())
    return t


def _cell(v, header):
    s = str(v).strip()
    if sheets._ID_COL.search(sheets.fold(header)):
        return s
    if _NUM.fullmatch(s) and not (len(s) > 1 and s.startswith("0") and not s.startswith("0,")):
        return float(s.replace(".", "").replace(",", ".")) if ("," in s or "." in s) else int(s)
    return s


def _fill_sheet(ws, tb, rows, ex=None):
    headers = list(tb["header"]) + (["KİŞİLER (SİCİL / TC)"] if ex is not None else [])
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1B5FA8")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for rn, vals, _f in rows:
        line = [_cell(v, h) for v, h in zip(vals, tb["header"])]
        if ex is not None:
            line.append(ex.get(rn, ""))
        ws.append(line)
    ws.freeze_panes = "A2"
    for j, h in enumerate(headers, 1):
        if j <= len(tb["header"]):
            longest = max([len(str(h))] + [len(str(r[1][j - 1]).split("\n")[0]) for r in rows[:300]])
        else:
            longest = 32
        ws.column_dimensions[get_column_letter(j)].width = min(max(10, longest + 2), 45)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")


def _xlsx_response(wb, name):
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return send_file(bio, as_attachment=True, download_name=name, mimetype=_XLSX)


def _today():
    return datetime.now(sheets.TZ).strftime("%d.%m.%Y")


@app.route("/rapor")
@login_required
def rapor():
    cards = [{"i": i, "title": t} for i, t in enumerate(sheets.titles())]
    return render_template("rapor.html", cards=cards)


@app.route("/rapor/hepsi.xlsx")
@login_required
def rapor_hepsi():
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i, fresh=True)
        _fill_sheet(wb.create_sheet(_safe_title(tb["title"], used)), tb, tb["rows"], extra_txt(tb))
    sheets.log(session["user"], "RAPOR", "TÜMÜ", "", "Tüm sayfalar Excel indirildi")
    return _xlsx_response(wb, f"kacak-insaat-hepsi-{_today()}.xlsx")


@app.route("/rapor/<int:i>.xlsx")
@login_required
def rapor_tek(i):
    tb = sheets.get_table(i, fresh=True)
    if not tb:
        abort(404)
    q = request.args.get("q", "").strip()
    ex = extra_txt(tb)
    rows = [r for r in tb["rows"] if _hit(q, r, ex)] if q else tb["rows"]
    wb = Workbook()
    wb.remove(wb.active)
    _fill_sheet(wb.create_sheet(_safe_title(tb["title"], set())), tb, rows, ex)
    slug = re.sub(r"[^a-z0-9]+", "-", sheets.fold(tb["title"])).strip("-") or "sayfa"
    sheets.log(session["user"], "RAPOR", tb["title"], "",
               f"Excel indirildi ({len(rows)} satır" + (f", filtre: {q})" if q else ")"))
    return _xlsx_response(wb, f"{slug}-{_today()}.xlsx")


@app.route("/rapor/kalan.xlsx")
@login_required
def rapor_kalan():
    fin = finance.summary()
    wb = Workbook()
    ws = wb.active
    ws.title = "Kalan borç"
    ws.append(["SİCİL", "ADI SOYADI", "TOPLAM BORÇ", "TOPLAM ÖDEME", "KALAN"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1B5FA8")
    for e in sorted(fin["by"].values(), key=lambda e: -e["kalan"]):
        ws.append([e["sicil"] or "(sicilsiz)", e["ad"], float(e["borc"]), float(e["odeme"]), float(e["kalan"])])
    ws.append(["", "TOPLAM", float(fin["borc"]), float(fin["odeme"]), float(fin["kalan"])])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDE", (14, 36, 16, 16, 16)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=5):
        for c in row:
            c.number_format = "#,##0.00"
    ws.freeze_panes = "A2"
    sheets.log(session["user"], "RAPOR", "KALAN BORÇ", "", f"{len(fin['by'])} sicil")
    return _xlsx_response(wb, f"kalan-borc-{_today()}.xlsx")


@app.route("/siciller/olustur", methods=["POST"])
@login_required
def siciller_olustur():
    if sheets.find_sheet("siciller") is None:
        flash("SİCİLLER sayfası bulunamadı. Sayfayı yenileyip tekrar dene.", "err")
        return redirect(url_for("index"))
    items = finance.collect_for_siciller()
    added, updated = sheets.upsert_people(items)
    sheets.log(session["user"], "SİCİL LİSTESİ", "SİCİLLER", "", f"{added} eklendi, {updated} güncellendi")
    flash(f"SİCİLLER güncellendi: {added} yeni sicil eklendi, {updated} kayıt tamamlandı.", "ok")
    return redirect(url_for("index"))
