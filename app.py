import os, io, re, secrets, hmac, time, threading, calendar
from decimal import Decimal
from datetime import datetime, timedelta
from functools import wraps

from flask import (Flask, render_template, request, redirect, url_for,
                   session, flash, abort, send_file, g)
from werkzeug.exceptions import HTTPException
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import sheets
import finance
try:
    import mailer
except ImportError:  # mailer.py repoya yüklenmemişse site yine de açılır
    class mailer:  # noqa: N801
        @staticmethod
        def configured():
            return False

        @staticmethod
        def send(*a, **k):
            raise RuntimeError("mailer.py dosyası sunucuda yok; GitHub'a yüklenmeli.")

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
APP_VERSION = "v19.7"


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
def _start_timer():
    g.t0 = time.time()


@app.before_request
def check_csrf():
    if request.method == "POST":
        if not hmac.compare_digest(request.form.get("csrf", ""), session.get("csrf", "x")):
            if request.endpoint == "login":
                flash("Giriş sayfası eski kalmıştı, yenilendi. Lütfen tekrar giriş yap.", "err")
                return redirect(url_for("login"))
            abort(400)


_nonces = {}
_nlock = threading.Lock()


def new_nonce():
    return secrets.token_hex(12)


app.jinja_env.globals["nonce"] = new_nonce


def claim_nonce():
    """Aynı formdan ikinci gönderimi (çift tıklama) yakalar. İlk gönderimde True döner."""
    n = request.form.get("nonce", "")
    if not n:
        return True
    with _nlock:
        now = time.time()
        for k in [k for k, t in _nonces.items() if now - t > 3600]:
            _nonces.pop(k, None)
        if n in _nonces:
            return False
        _nonces[n] = now
        return True


def post_only(f):
    """Yalnızca POST ile çalışan uçlara GET gelirse (yenileme, geri/ileri) hata yerine güvenli yönlendirme."""
    @wraps(f)
    def w(*a, **k):
        if request.method == "GET":
            return redirect(url_for("rapor") if request.path.startswith("/rapor") else url_for("index"))
        return f(*a, **k)
    return w


def login_required(f):
    @wraps(f)
    def w(*a, **k):
        if not session.get("user"):
            return redirect(url_for("login"))
        return f(*a, **k)
    return w


@app.context_processor
def nav():
    if session.get("user") and request.endpoint not in ("login", "static"):
        try:
            titles = sheets.titles()
            by_key = {sheets.fold(t.strip()): (i, t) for i, t in enumerate(titles)}
            fin = [by_key[k] for k in ("kisiler", "borclar", "odemeler", "iptaller", "taksitler") if k in by_key]
            main = [(i, t) for i, t in enumerate(titles) if sheets.is_linked(t)]
            used = {i for i, _t in fin} | {i for i, _t in main}
            other = [(i, t) for i, t in enumerate(titles) if i not in used]
            return {"nav_fin": fin, "nav_main": main, "nav_other": other}
        except Exception:
            pass
    return {"nav_fin": [], "nav_main": [], "nav_other": []}


@app.errorhandler(Exception)
def on_error(e):
    if isinstance(e, HTTPException):
        return e
    app.logger.exception(e)
    if sheets.is_transient(e):
        return render_template(
            "error.html",
            retry=True,
            msg="Google E-Tablo'dan veri alınamadı (geçici bir gecikme). Birkaç saniye sonra tekrar dene; kayıt yaptıysan önce listeden kontrol et."
        ), 503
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


@app.route("/logout", methods=["GET", "POST"])
@post_only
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


_AMOUNT_H = re.compile(r"tutar|ceza tu|onceki odeme")
_AMOUNT_V = re.compile(r"-?[\d.,\s]+(tl|₺)?", re.I)


def money_fmt(d):
    q = Decimal(d).quantize(Decimal("0.01"))
    t = f"{q:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return t[:-3] if t.endswith(",00") else t


def cell_fmt(v, header=""):
    """Tutar sütunlarında 9000 -> 9.000, 1000000,5 -> 1.000.000,50; diğer hücrelere dokunmaz."""
    v = "" if v is None else str(v)
    s_ = v.strip()
    if s_ and _AMOUNT_H.search(sheets.fold(header)) and _AMOUNT_V.fullmatch(s_):
        d = sheets.to_dec(s_)
        if d is not None:
            return money_fmt(d) + (" TL" if re.search(r"tl|₺", s_, re.I) else "")
    return v


app.jinja_env.filters["cell"] = cell_fmt


def col_cls(header=""):
    """SİCİL, ADI SOYADI ve TUTAR sütunlarını tabloda koyu/belirgin yapmak için CSS sınıfı döner."""
    f = sheets.fold(header).strip()
    if _AMOUNT_H.search(f):
        return "col-amt"
    if "sicil" in f or "ada" in f or "parsel" in f or "taksit" in f or ("adi" in f and ("soyad" in f or "soyar" in f)):
        return "col-key"
    return ""


app.jinja_env.filters["col_cls"] = col_cls


def _ptext(ps):
    return "\n".join(_pline((a, s, tc, v)) for _r, a, s, tc, v in ps)


_memo = {"v": None, "d": {}}


def _memoize(key, fn):
    """Aynı veri sürümü için hesabı bir kez yap (sayfa listeleri/arama hızlansın)."""
    v = sheets.data_version()
    if _memo["v"] != v:
        _memo["v"], _memo["d"] = v, {}
    d = _memo["d"]
    if key not in d:
        d[key] = fn()
    return d[key]


def extra_txt(tb):
    return _memoize(("ex", tb["i"]), lambda: _extra_txt(tb))


def _extra_txt(tb):
    """Ek kişi destekleyen sayfa için {satır no: metin}; diğer sayfalarda None."""
    if not sheets.is_linked(tb["title"]):
        return None
    g = sheets.people_groups()
    k0 = sheets.src_key(tb["title"])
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
    return [(a, s, tc, v) for _r, a, s, tc, v in g.get((sheets.src_key(tb["title"]), sn), [])]


def _people_rows():
    """Formdaki kişi satırları: (ad, sicil, tc, vergi). Eksik alanlar boş sayılır."""
    cols = [request.form.getlist(k) for k in ("pk_ad", "pk_sicil", "pk_tc", "pk_vergi")]
    n = max(len(c) for c in cols)
    cols = [c + [""] * (n - len(c)) for c in cols]
    out = []
    for row in zip(*cols):
        row = tuple(x.strip() for x in row)
        if any(row):
            out.append(row)
    return out


def read_people():
    return _people_rows()


def safe_back(v):
    """Geri dönüş adresi yalnızca sitenin kendi içinden (/...) olabilir."""
    v = (v or "").strip()
    return v if v.startswith("/") and not v.startswith("//") and "\\" not in v else ""


@app.context_processor
def ctx_here():
    va = request.view_args or {}
    parent = url_for("index")
    if request.endpoint in ("add", "edit", "view") and "i" in va:
        parent = url_for("sheet_view", i=va["i"])
    return {"here": request.full_path.rstrip("?"), "back_parent": parent,
            "app_version": APP_VERSION,
            "elapsed": (time.time() - g.t0) if getattr(g, "t0", None) else None}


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


def _ceza_auto(tb, linked, sn):
    """Dosyanın borcu sistemde (BORÇLAR/İPTALLER) varsa CEZA TUTARI otomatik yazılır; form alanı kilitlenir."""
    if not linked or not str(sn).strip():
        return False
    try:
        return any(k["e"] and (k["e"]["borc"] > 0 or k["e"]["iptal"] > 0)
                   for k in finance.dosya_kisiler(tb, sn))
    except Exception:
        return False


def _durum_col(tb, linked):
    return finance._cols(tb["header"]).get("odeme_durum") if linked else None


def _fin_entries():
    """Formdaki yeni borç (bk_), ödeme (od_) ve iptal (ip_) satırları."""
    spec = {"bk": ["kisi", "tarih", "tur", "ack", "tutar"],
            "od": ["kisi", "tarih", "makbuz", "ack", "tutar"],
            "ip": ["kisi", "tarih", "tur", "ack", "tutar"]}
    out = {}
    for pre, fields in spec.items():
        cols = [request.form.getlist(f"{pre}_{f}") for f in fields]
        n = max((len(c) for c in cols), default=0)
        cols = [c + [""] * (n - len(c)) for c in cols]
        rows = []
        for r in zip(*cols):
            d = dict(zip(fields, (x.strip() for x in r)))
            tam = pre == "ip" and sheets.fold(d["tur"]).startswith("tam")
            if d["tutar"] or d["ack"] or d.get("makbuz") or tam:
                rows.append(d)
        out[pre] = rows
    return out


def check_fin_entries(people, sn, ent):
    """Yeni borç / ödeme / iptal satırlarını doğrular. (hata, satırlar) döner."""
    rows = {"bk": [], "od": [], "ip": []}
    if not any(ent.values()):
        return None, rows
    if not sn:
        return "Borç / ödeme / iptal için S.N. (dosya no) dolu olmalı.", rows
    kisi = {finance.skey(sc): (a, sc, tc, vg) for a, sc, tc, vg in people if sc}
    fin = finance.summary()
    for pre, idx, ad in (("bk", "ib", "BORÇLAR"), ("od", "io", "ÖDEMELER"), ("ip", "ii", "İPTALLER")):
        if ent[pre] and fin[idx] is None:
            return f"{ad} sayfası bulunamadı. Siteyi yenileyip (⟳) tekrar dene.", rows
    by = fin["by"]
    run = {}

    def net(k):
        e = by.get(k)
        return ((e["borc"] - e["iptal"]) if e else Decimal(0)) + run.get(k, Decimal(0))
    for pre, label in (("bk", "Borç"), ("od", "Ödeme"), ("ip", "İptal")):
        for d in ent[pre]:
            k = finance.skey(d["kisi"])
            if k not in kisi:
                return f"{label}: sicili olan bir kişi seçmelisin.", rows
            who = kisi[k][0] or kisi[k][1]
            if pre == "ip" and sheets.fold(d["tur"]).startswith("tam") and not d["tutar"]:
                amt = net(k)
                if amt <= 0:
                    return f"{who}: iptal edilecek borç yok.", rows
            else:
                amt = sheets.to_dec(d["tutar"])
                if amt is None or amt <= 0:
                    return f"{label} ({who}): tutar geçersiz (örn. 5000 veya 5.000,50).", rows
            if pre == "ip":
                avail = net(k)
                if amt > avail:
                    return f"İptal ({who}): tutar güncel borcu ({finance.tl(avail)} ₺) aşamaz.", rows
                if sheets.fold(d["tur"]).startswith("tam") and amt != avail:
                    return f"İptal ({who}): tam iptalde tutar güncel borca ({finance.tl(avail)} ₺) eşit olmalı.", rows
                run[k] = run.get(k, Decimal(0)) - amt
            elif pre == "bk":
                run[k] = run.get(k, Decimal(0)) + amt
            rows[pre].append(dict(d, p=kisi[k], tutar=amt))
    return None, rows


def _fin_row(header, pre, it, sn):
    c = finance._cols(header)
    r = [""] * len(header)
    a, sc, tc, vg = it["p"]
    r[c["sicil"]] = sc
    if "ad" in c:
        r[c["ad"]] = a
    if "tc" in c:
        r[c["tc"]] = tc
    if "vergi" in c:
        r[c["vergi"]] = vg
    if "tarih" in c:
        r[c["tarih"]] = it["tarih"] or _today()
    j = sheets.col_find(header, "aciklama")
    if j is not None:
        r[j] = f"Dosya {sn}" + (f" · {it['ack']}" if it["ack"] else "")
    if pre == "bk":
        j = sheets.col_find(header, "borc", "turu")
        if j is not None:
            r[j] = it["tur"] or "Kaçak inşaat cezası"
    elif pre == "ip":
        j = sheets.col_find(header, "iptal", "turu")
        if j is not None:
            r[j] = "TAM İPTAL" if sheets.fold(it["tur"]).startswith("tam") else "KISMİ İPTAL"
    else:
        j = sheets.col_find(header, "makbuz")
        if j is not None:
            r[j] = it["makbuz"]
    r[c["tutar"]] = f"{it['tutar']:.2f}".replace(".", ",")
    return r


def save_fin_entries(rows, sn):
    """Doğrulanmış satırları BORÇLAR / ÖDEMELER / İPTALLER sayfalarına yazar. Yazılan satır sayısı döner."""
    fin = finance.summary()
    n = 0
    for pre, idx, tbk in (("bk", "ib", "tb_borc"), ("od", "io", "tb_odeme"), ("ip", "ii", "tb_iptal")):
        items = rows[pre]
        if items:
            tbx = fin[tbk]
            sheets.append_rows(fin[idx], [_fin_row(tbx["header"], pre, it, sn) for it in items])
            n += len(items)
    return n


def _fin_context(tb, linked, sn):
    """Düzelt formunda gösterilecek mevcut borç / ödeme / iptal kayıtları ve dosya toplamı."""
    if not linked or not str(sn).strip():
        return {"kayit": None, "fsum": None, "tot": None}
    try:
        kayit, fsum = finance.dosya_kayitlari(tb, sn)
        kisiler = finance.dosya_kisiler(tb, sn)
        seen, sb, si, so, sk = set(), Decimal(0), Decimal(0), Decimal(0), Decimal(0)
        for k in kisiler:
            e = k["e"]
            if e and e["key"] not in seen:
                seen.add(e["key"])
                sb += e["borc"]
                si += e["iptal"]
                so += e["odeme"]
                sk += max(e["kalan"], Decimal(0))
        tot = {"borc": sb - si, "iptal": si, "odeme": so, "kalan": sk} if seen else None
        return {"kayit": kayit, "fsum": fsum, "tot": tot}
    except Exception as e:
        app.logger.exception(e)
        return {"kayit": None, "fsum": None, "tot": None}


_NO_FIN = {"bk": [], "od": [], "ip": []}


def sync_durum():
    """Kaçak inşaat dosyalarında CEZA TUTARI (= dosya toplamı) ve ÖDEME DURUMU (TAHSİL / İPTAL) hücrelerini eşitler."""
    try:
        changes = finance.compute_updates()
        per = {}
        for i, rn, j, val in changes:
            per.setdefault(i, []).append((rn, j, val))
        for i, cells in per.items():
            sheets.set_cells(i, cells)
        return len(changes)
    except Exception as e:
        app.logger.exception(e)
        return 0


def _ceza_col(tb, linked):
    return finance._cols(tb["header"]).get("ceza") if linked else None


def debt_txt(tb, by):
    if not by:
        return _debt_txt(tb, by)
    return _memoize(("debt", tb["i"]), lambda: _debt_txt(tb, by))


def _debt_txt(tb, by):
    """Kaçak inşaat satırı -> kişilerin borç / ödeme / kalan özeti (sicil üzerinden)."""
    g = sheets.people_groups()
    sf = sheets.src_key(tb["title"])
    out = {}
    for rn, vals, _f in tb["rows"]:
        sn = vals[0].strip()
        lines = []
        for _r, a, sc, _tc, _vg in g.get((sf, sn), []):
            e = by.get(finance.skey(sc)) if sc else None
            if e:
                ip = f" · iptal {finance.tl(e['iptal'])}" if e["iptal"] > 0 else ""
                lines.append(f"{a or sc}: borç {finance.tl(e['borc'])}{ip} · ödeme {finance.tl(e['odeme'])} · kalan {finance.tl(e['kalan'])}")
            elif sc:
                lines.append(f"{a or sc}: borç kaydı yok")
        if lines:
            out[rn] = "\n".join(lines)
    return out


def _fin_by():
    try:
        return finance.summary()["by"]
    except Exception as e:
        app.logger.exception(e)
        return {}


def _hit(q, r, ex):
    extra = sheets.fold(ex.get(r[0], "")) if ex else ""
    return sheets.match(q, r[2] + " " + extra)


# ---------- Sayfalar ----------
@app.route("/")
@login_required
def index():
    t0 = time.time()
    cards = []
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        cards.append({"i": i, "title": tb["title"], "count": len(tb["rows"])})
    t1 = time.time()
    fin = None
    try:
        fin = finance.summary()
    except Exception as e:
        app.logger.exception(e)
    t2 = time.time()
    print(f"[INDEX] tablolar={t1 - t0:.2f}sn ozet={t2 - t1:.2f}sn toplam={t2 - t0:.2f}sn", flush=True)
    return render_template("index.html", cards=cards, fin=fin)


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
                                 "borc": finance.D0, "odeme": finance.D0, "iptal": finance.D0,
                                 "kalan": finance.D0, "borclar": [], "odemeler": [], "iptaller": [],
                                 "taksitler": [], "taksit_plan": [], "taksit_ozet": None})
        e["tc"] = ", ".join(pidx.get(key, {}).get("tc", []))
        e["vergi"] = ", ".join(pidx.get(key, {}).get("vergi", []))
        return render_template("sicil.html", mode="card", e=e, fin=fin, q=q,
                               recs=finance.linked_records(key))
    cands = finance.find_candidates(q, fin)
    if len(cands) == 1:
        return redirect(url_for("sicil", s=cands[0]["sicil"]))
    return render_template("sicil.html", mode="list", q=q, cands=cands[:50], fin=fin)


@app.route("/yenile", methods=["GET", "POST"])
@login_required
@post_only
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
    is_taksit = sheets.fold(tb["title"].strip()) == finance.TAKSIT
    taksit_map, io_idx = None, None
    if is_taksit:
        try:
            fin = finance.summary()
            taksit_map = fin.get("taksit_by_row") or {}
            io_idx = fin.get("io")
        except Exception as e:
            app.logger.exception(e)
            taksit_map = {}
    debt = debt_txt(tb, _fin_by()) if ex is not None else None
    return render_template("sheet.html", tb=tb, rows=rows, q=q, page=page,
                           pages=pages, total=total, extra=ex, debt=debt,
                           is_taksit=is_taksit, taksit_map=taksit_map, io_idx=io_idx)


_BAGLI = ("kisiler", "borclar", "odemeler", "iptaller", "taksitler")


@app.route("/search")
@login_required
def search():
    q = request.args.get("q", "").strip()
    results = []
    if q:
        by = _fin_by()
        g = sheets.people_groups()
        sic2d = {}
        for (sf, sn), ps in g.items():
            for p in ps:
                for sc in finance.split_sicil(p[2]):
                    sic2d.setdefault(finance.skey(sc), set()).add((sf, sn))
        tbs = [sheets.get_table(i) for i, _t in enumerate(sheets.titles())]
        linked = [tb for tb in tbs if sheets.is_linked(tb["title"])]
        dosya_keys = {(sheets.src_key(tb["title"]), r[1][0].strip())
                      for tb in linked for r in tb["rows"] if r[1][0].strip()}
        direct = {tb["i"]: set() for tb in linked}
        exs = {tb["i"]: extra_txt(tb) for tb in tbs}
        want, other, orphan = set(), [], []
        for tb in tbs:
            sf = sheets.fold(tb["title"].strip())
            hits = [r for r in tb["rows"] if _hit(q, r, exs[tb["i"]])]
            if not hits:
                continue
            if sheets.is_linked(tb["title"]):
                direct[tb["i"]].update(r[0] for r in hits)
            elif sf in _BAGLI:
                c = finance._cols(tb["header"])
                lost = []
                for r in hits:
                    if sf == "kisiler":
                        keys = {(sheets.src_key(r[1][0]), r[1][1].strip())} & dosya_keys
                    else:
                        keys = set()
                        if "sicil" in c:
                            for sc in finance.split_sicil(r[1][c["sicil"]]):
                                keys |= sic2d.get(finance.skey(sc), set())
                        keys &= dosya_keys
                    if keys:
                        want |= keys
                    else:
                        lost.append(r)
                if lost:
                    orphan.append({"tb": tb, "rows": lost[:50], "total": len(lost),
                                   "extra": None, "debt": None, "kind": "orphan"})
            else:
                other.append({"tb": tb, "rows": hits[:50], "total": len(hits),
                              "extra": None, "debt": None, "kind": "other"})
        for tb in linked:
            sf = sheets.src_key(tb["title"])
            rows = [r for r in tb["rows"]
                    if r[0] in direct[tb["i"]] or (sf, r[1][0].strip()) in want]
            if rows:
                results.append({"tb": tb, "rows": rows[:50], "total": len(rows),
                                "extra": exs[tb["i"]], "debt": debt_txt(tb, by), "kind": "dosya"})
        results += other + orphan
    return render_template("search.html", q=q, results=results)


def read_form(n):
    return [request.form.get(f"c{j}", "").strip() for j in range(n)]


def _is_people_sheet(title):
    return sheets.fold(title.strip()) == sheets.fold(sheets.PEOPLE_TITLE)


def _kaynak_default():
    for t in sheets.titles():
        if sheets.is_linked(t):
            return t
    return "KAÇAK İNŞAAT"


@app.route("/sheet/<int:i>/add", methods=["GET", "POST"])
@login_required
def add(i):
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(url_for("sheet_view", i=i))
    tb = sheets.get_table(i)
    if not tb:
        abort(404)
    n = len(tb["header"])
    linked = sheets.is_linked(tb["title"])
    fin = finance.is_finance(tb["title"])
    is_people = _is_people_sheet(tb["title"])
    kaynak_j = sheets.col_find(tb["header"], "kaynak") if is_people else None
    people, people_ui = [], []
    fin_new = _NO_FIN
    back = safe_back(request.values.get("back"))
    if request.method == "POST":
        values = read_form(n)
        people = _people_rows() if linked else []
        people_ui = people
        fin_new = _fin_entries() if linked else _NO_FIN
        if linked:
            values = apply_names(tb, values, people)
        has_other = any(v for j, v in enumerate(values) if j != kaynak_j) if kaynak_j is not None else any(values)
        if kaynak_j is not None and has_other and not values[kaynak_j]:
            values[kaynak_j] = _kaynak_default()
        sn = values[0].strip()
        err = None
        if not has_other:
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
            err = finance.check_ids(tb, values) or finance.check_people(people)
        fin_rows = None
        if not err and linked:
            err, fin_rows = check_fin_entries(people, sn, fin_new)
        if err:
            flash(err, "err")
        else:
            row = sheets.append_row(i, values)
            detail = " | ".join(v for v in values if v)
            if linked and people:
                sheets.save_people(tb["title"], sn, sn, people)
                detail += " | KİŞİLER: " + "; ".join(_pline(p) for p in people)
            if linked and fin_rows and any(fin_rows.values()):
                nf = save_fin_entries(fin_rows, sn)
                detail += f" | BORÇ/ÖDEME/İPTAL: {nf} satır"
            if fin or linked or is_people:
                sync_durum()
            sheets.log(session["user"], "EKLE", tb["title"], row, detail)
            flash(f"✅ Kayıt yapılmıştır (satır {row}).", "ok")
            if linked:  # yeni dosyayı aç: borç / ödeme / iptal buradan girilir
                return redirect(url_for("view", i=i, row=row,
                                        back=back or url_for("sheet_view", i=i)))
            if back:
                return redirect(back)
            if fin:
                return redirect(url_for("sicil", s=finance.sicil_of(tb, values)))
            return redirect(url_for("sheet_view", i=i, page=999999))
    else:
        values = [""] * n
        values[0] = sheets.next_number(tb)
        if kaynak_j is not None and not values[kaynak_j]:
            values[kaynak_j] = _kaynak_default()
        if linked:
            people_ui = [("", "", "", "")]
        if fin:
            values = finance.prefill(tb, values, request.args, _today())
    return render_template("form.html", tb=tb, values=values, mode="add", row=None,
                           orig="", linked=linked, people=people_ui, ad_col=_ad_col(tb, linked), ceza_auto=False,
                           fin_new=fin_new, today=_today(), **_fin_context(tb, False, ""),
                           ceza_col=_ceza_col(tb, linked), durum_col=_durum_col(tb, linked), fin_sheet=fin, back=back)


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
    fin = None
    try:
        fin = finance.summary()
    except Exception as e:
        app.logger.exception(e)
    by = fin["by"] if fin else {}
    persons, sicils, dosyalar = [], [], []
    if linked:
        for a, sc, tc, vg in people_of(tb, cur[1][0].strip()):
            e = by.get(finance.skey(sc)) if sc else None
            persons.append({"ad": a, "sicil": sc, "tc": tc, "vergi": vg, "e": e})
    elif "sicil" in c:
        for sc in finance.split_sicil(cur[1][c["sicil"]]):
            e = by.get(finance.skey(sc))
            sicils.append({"sicil": sc, "kalan": e["kalan"] if e else None})
            for rec in finance.linked_records(finance.skey(sc)):
                for rn, vals in rec["rows"]:
                    dosyalar.append({"i": rec["tb"]["i"], "row": rn,
                                     "label": f"{rec['tb']['title']} {rec['tb']['header'][0]} {vals[0]}"})
    tot = None
    seen, sb, si, so, sk = set(), Decimal(0), Decimal(0), Decimal(0), Decimal(0)
    for p in persons:
        e = p["e"]
        if e and e["key"] not in seen:
            seen.add(e["key"])
            sb += e["borc"]
            si += e["iptal"]
            so += e["odeme"]
            sk += max(e["kalan"], Decimal(0))
    if seen:
        tot = {"brut": sb, "iptal": si, "borc": sb - si, "odeme": so, "kalan": sk}
    return render_template("view.html", tb=tb, row=row, fields=fields, linked=linked,
                           persons=persons, sicils=sicils, dosyalar=dosyalar, fin=fin, back=back, tot=tot)


@app.route("/sheet/<int:i>/iptal/<int:row>", methods=["GET", "POST"])
@login_required
def iptal(i, row):
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(url_for("view", i=i, row=row))
    """Kaçak inşaat dosyası için tam / kısmi iptal: İPTALLER sayfasına sicil bazında satır yazar."""
    tb = sheets.get_table(i)
    if not tb or not sheets.is_linked(tb["title"]):
        abort(404)
    cur = next((r for r in tb["rows"] if r[0] == row), None)
    if not cur:
        abort(404)
    back = safe_back(request.values.get("back"))
    fin = finance.summary()
    ii, tbi = fin["ii"], fin["tb_iptal"]
    view_url = url_for("view", i=i, row=row, back=back or None)
    if ii is None or tbi is None:
        flash("İPTALLER sayfası bulunamadı. Siteyi yenileyip (⟳) tekrar dene.", "err")
        return redirect(view_url)
    sn = cur[1][0].strip()
    sel_sicil = request.values.get("sicil", "").strip()
    kisiler = finance.dosya_kisiler(tb, sn)
    if sel_sicil:
        sk = finance.skey(sel_sicil)
        only = [k for k in kisiler if k["sicil"] and finance.skey(k["sicil"]) == sk]
        if only:
            kisiler = only
    fields = [(h, v) for h, v in zip(tb["header"], cur[1]) if v.strip()]
    if request.method == "POST":
        tur = "tam" if request.form.get("tur") == "tam" else "kismi"
        tarih = request.form.get("tarih", "").strip() or _today()
        not_ = request.form.get("aciklama", "").strip()
        items, err = [], None
        for idx, k in enumerate(kisiler):
            if not k["ok"]:
                continue
            if tur == "tam":
                amt = k["net"]
            else:
                raw = request.form.get(f"t{idx}", "").strip()
                if not raw:
                    continue
                amt = sheets.to_dec(raw)
                if amt is None or amt <= 0:
                    err = f"{k['ad'] or k['sicil']}: iptal tutarı geçersiz."
                    break
                if amt > k["net"]:
                    err = f"{k['ad'] or k['sicil']}: iptal tutarı güncel borcu ({finance.tl(k['net'])} ₺) aşamaz."
                    break
            items.append((k, amt))
        if not err and not items:
            err = ("Bu dosyada iptal edilecek borç kalmadı." if tur == "tam"
                   else "İptal tutarı yaz (en az bir kişi için).")
        if err:
            flash(err, "err")
        else:
            c = finance._cols(tbi["header"])
            tur_j = sheets.col_find(tbi["header"], "iptal", "turu")
            ack_j = sheets.col_find(tbi["header"], "aciklama")
            if "sicil" not in c or "tutar" not in c:
                flash("İPTALLER sayfasında SİCİL ve TUTAR sütunları bulunamadı.", "err")
                return redirect(view_url)
            rows = []
            for k, amt in items:
                r = [""] * len(tbi["header"])
                r[c["sicil"]] = k["sicil"]
                if "ad" in c:
                    r[c["ad"]] = k["ad"]
                if "tarih" in c:
                    r[c["tarih"]] = tarih
                if tur_j is not None:
                    r[tur_j] = "TAM İPTAL" if tur == "tam" else "KISMİ İPTAL"
                if ack_j is not None:
                    r[ack_j] = f"Dosya {sn}" + (f" · {not_}" if not_ else "")
                r[c["tutar"]] = f"{amt:.2f}".replace(".", ",")
                rows.append(r)
            sheets.append_rows(ii, rows)
            n = sync_durum()
            toplam = sum((a for _k, a in items), Decimal(0))
            sheets.log(session["user"], "İPTAL", tb["title"], row,
                       f"{'Tam' if tur == 'tam' else 'Kısmi'} iptal · Dosya {sn} · {finance.tl(toplam)} ₺ · "
                       + "; ".join(f"{k['sicil']} {finance.tl(a)}" for k, a in items))
            flash(f"✅ Kayıt yapılmıştır — {'tam' if tur == 'tam' else 'kısmi'} iptal: {finance.tl(toplam)} ₺ "
                  f"({len(items)} kişi). CEZA TUTARI ve ÖDEME DURUMU güncellendi.", "ok")
            return redirect(view_url)
    return render_template("iptal.html", tb=tb, row=row, fields=fields, sn=sn, kisiler=kisiler,
                           sel_sicil=sel_sicil, back=back, today=_today(), form=request.form)


@app.route("/sheet/<int:i>/iptal-sil/<int:row>", methods=["GET", "POST"])
@login_required
@post_only
def iptal_sil(i, row):
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(safe_back(request.form.get("back")) or url_for("sheet_view", i=i))
    """Hatalı iptal satırını geri al (yalnızca İPTALLER sayfasında)."""
    tb = sheets.get_table(i)
    if not tb or sheets.fold(tb["title"].strip()) != finance.IPTAL:
        abort(404)
    cur = next((r for r in tb["rows"] if r[0] == row), None)
    if not cur:
        abort(404)
    sheets.clear_row(i, row)
    sync_durum()
    sheets.log(session["user"], "İPTAL GERİ ALINDI", tb["title"], row, " | ".join(v for v in cur[1] if v))
    flash("✅ İptal geri alındı; CEZA TUTARI ve ÖDEME DURUMU yeniden hesaplandı.", "ok")
    return redirect(safe_back(request.form.get("back")) or url_for("sheet_view", i=i))

def _add_months(d, months):
    m = d.month - 1 + months
    y = d.year + m // 12
    m = m % 12 + 1
    day = min(d.day, calendar.monthrange(y, m)[1])
    return d.replace(year=y, month=m, day=day)


def _step_date(start_d, k, aralik):
    if k <= 0:
        return start_d
    if aralik == "haftalik":
        return start_d + timedelta(days=7 * k)
    if aralik == "15gun":
        return start_d + timedelta(days=15 * k)
    if aralik == "2ay":
        return _add_months(start_d, 2 * k)
    if aralik == "3ay":
        return _add_months(start_d, 3 * k)
    return _add_months(start_d, k)


def _split_installments(total, adet):
    """total tutarı adet taksite böler; kuruş farkı son taksite eklenir."""
    total = Decimal(total).quantize(Decimal("0.01"))
    base = (total / adet).quantize(Decimal("0.01"))
    out = [base] * adet
    diff = total - sum(out, Decimal(0))
    out[-1] = (out[-1] + diff).quantize(Decimal("0.01"))
    return out


@app.route("/taksit", methods=["GET", "POST"])
@login_required
def taksit():
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(safe_back(request.values.get("back")) or url_for("index"))
    fin = finance.summary()
    it, tbt = fin.get("it"), fin.get("tb_taksit")
    back = safe_back(request.values.get("back"))
    if it is None or tbt is None:
        flash("TAKSİTLER sayfası bulunamadı. Siteyi yenileyip (⟳) tekrar dene.", "err")
        return redirect(back or url_for("index"))

    sicil_raw = request.values.get("sicil", "").strip()
    dosya = request.values.get("dosya", "").strip()
    if not sicil_raw:
        cands = []
        for k, e in fin["by"].items():
            if not k:
                continue
            if e["kalan"] > 0 or e["taksit_plan"]:
                pi = fin["pidx"].get(k, {})
                cands.append({
                    "sicil": e["sicil"],
                    "ad": e["ad"],
                    "kalan": e["kalan"],
                    "taksit_ozet": e["taksit_ozet"],
                    "tc": ", ".join(pi.get("tc", [])),
                })
        cands.sort(key=lambda x: (-x["kalan"], x["sicil"]))
        return render_template("taksit.html", mode="pick", cands=cands, back=back, today=_today())

    key = finance.skey(sicil_raw)
    e = fin["by"].get(key)
    pi = fin["pidx"].get(key, {})
    ad = (e["ad"] if e and e["ad"] else " / ".join(pi.get("names", [])[:3])) or request.values.get("ad", "").strip()
    sicil_val = (e["sicil"] if e and e["sicil"] else pi.get("sicil", "")) or sicil_raw
    tc_val = ", ".join(pi.get("tc", []))
    vg_val = ", ".join(pi.get("vergi", []))
    if not dosya:
        for rec in finance.linked_records(key):
            if rec["rows"]:
                dosya = rec["rows"][0][1][0].strip()
                break
    kalan = e["kalan"] if e else Decimal(0)
    mevcut_ozet = e["taksit_ozet"] if e else None
    mevcut_rows = [r[0] for r in e["taksitler"]] if e else []

    if request.method == "POST":
        c = finance._cols(tbt["header"])
        if "sicil" not in c or "tutar" not in c:
            flash("TAKSİTLER sayfasında SİCİL ve TUTAR sütunları bulunamadı.", "err")
            return redirect(back or url_for("sicil", s=sicil_val))

        nos = request.form.getlist("tk_no")
        vades = request.form.getlist("tk_vade")
        tutars = request.form.getlist("tk_tutar")
        acks = request.form.getlist("tk_ack")
        replace_old = request.form.get("replace") == "1"
        items, err = [], None

        if tutars:
            m = max(len(nos), len(vades), len(tutars), len(acks))
            nos += [""] * (m - len(nos))
            vades += [""] * (m - len(vades))
            tutars += [""] * (m - len(tutars))
            acks += [""] * (m - len(acks))
            for idx, (no, vd, tut, ack) in enumerate(zip(nos, vades, tutars, acks), 1):
                tut_s = tut.strip()
                if not tut_s and not vd.strip() and not ack.strip():
                    continue
                d = sheets.to_dec(tut_s)
                if d is None or d <= 0:
                    err = f"{idx}. taksit tutarı geçersiz."
                    break
                items.append((no.strip() or f"{idx}/{m}", vd.strip() or _today(), d, ack.strip()))
        else:
            tot_d = sheets.to_dec(request.form.get("toplam", ""))
            try:
                adet = int(request.form.get("adet", "0"))
            except ValueError:
                adet = 0
            if tot_d is None or tot_d <= 0:
                err = "Taksitlendirilecek tutar geçersiz."
            elif adet < 1 or adet > 60:
                err = "Taksit sayısı 1 ile 60 arasında olmalı."
            else:
                start_d = finance._parse_date(request.form.get("ilk_tarih", "")) or datetime.now(sheets.TZ).date()
                aralik = request.form.get("aralik", "aylik")
                base_ack = request.form.get("aciklama", "").strip()
                for idx, amt in enumerate(_split_installments(tot_d, adet), 1):
                    vd = _step_date(start_d, idx - 1, aralik).strftime("%d.%m.%Y")
                    items.append((f"{idx}/{adet}", vd, amt, base_ack))

        if not err and not items:
            err = "En az bir taksit satırı olmalı."
        if err:
            flash(err, "err")
        else:
            j_dosya = sheets.col_find(tbt["header"], "dosya")
            j_tno = sheets.col_find(tbt["header"], "taksit")
            j_vade = sheets.col_find(tbt["header"], "vade")
            if j_vade is None:
                j_vade = c.get("tarih")
            j_onc = sheets.col_find(tbt["header"], "onceki")
            j_ack = sheets.col_find(tbt["header"], "aciklama")

            if replace_old and mevcut_rows:
                sheets.clear_rows(it, mevcut_rows)
                onceki_odeme = e["odeme"] if e else Decimal(0)
            elif not mevcut_rows:
                onceki_odeme = e["odeme"] if e else Decimal(0)
            else:
                onceki_odeme = Decimal(0)

            rows = []
            for no, vd, amt, ack in items:
                r = [""] * len(tbt["header"])
                r[c["sicil"]] = sicil_val
                if "ad" in c:
                    r[c["ad"]] = ad
                if j_dosya is not None:
                    r[j_dosya] = dosya
                if j_tno is not None:
                    r[j_tno] = no
                if j_vade is not None:
                    r[j_vade] = vd
                r[c["tutar"]] = f"{amt:.2f}".replace(".", ",")
                if j_onc is not None:
                    r[j_onc] = f"{onceki_odeme:.2f}".replace(".", ",")
                if j_ack is not None:
                    r[j_ack] = ack or (f"Dosya {dosya}" if dosya else "")
                if "tc" in c:
                    r[c["tc"]] = tc_val
                if "vergi" in c:
                    r[c["vergi"]] = vg_val
                rows.append(r)

            sheets.append_rows(it, rows)
            toplam = sum((x[2] for x in items), Decimal(0))
            sheets.log(session["user"], "TAKSİT PLANI", tbt["title"], "",
                       f"Sicil {sicil_val} ({ad}) · {len(items)} taksit · toplam {finance.tl(toplam)} ₺")
            flash(f"✅ Kayıt yapılmıştır — {len(items)} taksit oluşturuldu (toplam {finance.tl(toplam)} ₺).", "ok")
            return redirect(back or url_for("sicil", s=sicil_val))

    default_amt = f"{max(kalan, Decimal(0)):.2f}".replace(".", ",") if kalan > 0 else ""
    return render_template("taksit.html", mode="plan", sicil=sicil_val, ad=ad, dosya=dosya,
                           e=e, kalan=kalan, default_amt=default_amt, mevcut_ozet=mevcut_ozet,
                           back=back, today=_today(), form=request.form)


@app.route("/taksit/sil", methods=["GET", "POST"])
@login_required
@post_only
def taksit_sil():
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(safe_back(request.form.get("back")) or url_for("index"))
    fin = finance.summary()
    it = fin.get("it")
    sicil_raw = request.form.get("sicil", "").strip()
    back = safe_back(request.form.get("back"))
    if it is None or not sicil_raw:
        abort(404)
    e = fin["by"].get(finance.skey(sicil_raw))
    rows = [r[0] for r in e["taksitler"]] if e else []
    if rows:
        sheets.clear_rows(it, rows)
        sheets.log(session["user"], "TAKSİT SİL", "TAKSİTLER", "", f"Sicil {sicil_raw} · {len(rows)} taksit silindi")
        flash(f"✅ Taksit planı silindi ({len(rows)} taksit).", "ok")
    else:
        flash("Silinecek taksit kaydı bulunamadı.", "ok")
    return redirect(back or url_for("sicil", s=sicil_raw))



@app.route("/sheet/<int:i>/edit/<int:row>", methods=["GET", "POST"])
@login_required
def edit(i, row):
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(safe_back(request.values.get("back")) or url_for("sheet_view", i=i))
    tb = sheets.get_table(i)
    if not tb:
        abort(404)
    cur = next((r for r in tb["rows"] if r[0] == row), None)
    if not cur:
        abort(404)
    n = len(tb["header"])
    linked = sheets.is_linked(tb["title"])
    fin = finance.is_finance(tb["title"])
    is_people = _is_people_sheet(tb["title"])
    kaynak_j = sheets.col_find(tb["header"], "kaynak") if is_people else None
    old_sn = cur[1][0].strip()
    old_people = people_of(tb, old_sn) if linked else []
    back = safe_back(request.values.get("back"))
    fin_new = _NO_FIN
    if request.method == "POST":
        values = read_form(n)
        if kaynak_j is not None and not values[kaynak_j]:
            values[kaynak_j] = _kaynak_default()
        people = _people_rows() if linked else []
        fin_new = _fin_entries() if linked else _NO_FIN
        if linked:
            values = apply_names(tb, values, people)
        new_sn = values[0].strip()
        err = None
        if fin:
            values, err = finance.prepare(tb, values, row)
        elif linked:
            others = {r[1][0].strip() for r in tb["rows"] if r[0] != row}
            if not _ad_ok(tb, values):
                err = "En az bir kişi (ad soyad) girmelisin."
            elif new_sn and new_sn in others:
                err = f"S.N. {new_sn} başka bir kayıtta var. Farklı bir numara yaz."
            elif people and not new_sn:
                err = "Kişileri dosyayla eşleştirmek için S.N. (dosya no) dolu olmalı."
        if not err:
            err = finance.check_ids(tb, values) or finance.check_people(people)
        fin_rows = None
        if not err and linked:
            err, fin_rows = check_fin_entries(people, new_sn, fin_new)
        if err:
            flash(err, "err")
            return render_template("form.html", tb=tb, values=values, mode="edit", row=row,
                                   orig=request.form.get("orig", ""), linked=linked, people=people,
                                   fin_new=fin_new, today=_today(), **_fin_context(tb, linked, old_sn),
                                   ceza_auto=_ceza_auto(tb, linked, old_sn),
                                   ad_col=_ad_col(tb, linked), ceza_col=_ceza_col(tb, linked), durum_col=_durum_col(tb, linked), fin_sheet=fin, back=back)
        try:
            changes = sheets.update_row(i, row, values, request.form.get("orig", ""))
        except sheets.Conflict:
            flash("Bu kayıt siz düzeltirken başka biri tarafından değiştirilmiş. "
                  "Güncel hali yüklendi, değişikliği tekrar yapın.", "err")
            return redirect(url_for("edit", i=i, row=row, back=back or None))
        if linked:
            sheets.save_people(tb["title"], old_sn, new_sn, people)
            if people != old_people:
                changes.append("Kişiler: " + ("; ".join(_pline(p) for p in people) or "(yok)"))
            if old_sn and new_sn and old_sn != new_sn:
                sheets.rename_dosya_marker(old_sn, new_sn)
            if fin_rows and any(fin_rows.values()):
                nf = save_fin_entries(fin_rows, new_sn)
                changes.append(f"Borç/ödeme/iptal: {nf} satır eklendi")
        if fin or linked or is_people:
            sync_durum()
        if changes:
            sheets.log(session["user"], "DÜZELT", tb["title"], row, " ; ".join(changes))
            flash("✅ Kayıt yapılmıştır (güncellendi).", "ok")
        else:
            flash("Değişiklik yapılmadı.", "ok")
        if back:
            return redirect(back)
        if fin:
            return redirect(url_for("sicil", s=finance.sicil_of(tb, values)))
        return redirect(url_for("sheet_view", i=i, q=request.form.get("back_q", "")))
    return render_template("form.html", tb=tb, values=cur[1], mode="edit", row=row,
                           orig=sheets.row_hash(cur[1]), linked=linked,
                           people=((old_people or seed_people(tb, cur[1])) if linked else []),
                           fin_new=_NO_FIN, today=_today(), **_fin_context(tb, linked, old_sn),
                           ceza_auto=_ceza_auto(tb, linked, old_sn),
                           ad_col=_ad_col(tb, linked), ceza_col=_ceza_col(tb, linked), durum_col=_durum_col(tb, linked), fin_sheet=fin, back=back)


# ===================== RAPOR (Excel indirme + e-posta) =====================
_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_NUM = re.compile(r"-?\d{1,3}(\.\d{3})+(,\d+)?|-?\d+(,\d+)?")
_MAIL = re.compile(r"^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$")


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


def _fill_sheet(ws, tb, rows, ex=None, debt=None, taksit_map=None):
    headers = list(tb["header"])
    nb = len(headers)
    if ex is not None:
        headers.append("KİŞİLER (SİCİL / TC)")
    if debt is not None:
        headers.append("BORÇ / KALAN")
    if taksit_map is not None:
        headers += ["ÖDENEN", "TAKSİTTE KALAN", "DURUM"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1B5FA8")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for rn, vals, _f in rows:
        line = [_cell(v, h) for v, h in zip(vals, tb["header"])]
        if ex is not None:
            line.append(ex.get(rn, ""))
        if debt is not None:
            line.append(debt.get(rn, ""))
        if taksit_map is not None:
            ti = taksit_map.get(rn)
            if ti:
                line += [float(ti["odenen"]), float(ti["kalan"]), ti["durum"]]
            else:
                line += ["", "", ""]
        ws.append(line)
    ws.freeze_panes = "A2"
    for j, h in enumerate(headers, 1):
        if j <= nb:
            longest = max([len(str(h))] + [len(str(r[1][j - 1]).split("\n")[0]) for r in rows[:300]])
        else:
            longest = 40
        ws.column_dimensions[get_column_letter(j)].width = min(max(10, longest + 2), 45)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")


def _fill_kalan(ws, fin):
    ws.append(["SİCİL", "ADI SOYADI", "TOPLAM BORÇ", "İPTAL", "TOPLAM ÖDEME", "KALAN"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1B5FA8")
    for e in sorted(fin["by"].values(), key=lambda e: -e["kalan"]):
        ws.append([e["sicil"] or "(sicilsiz)", e["ad"], float(e["borc"]), float(e["iptal"]),
                   float(e["odeme"]), float(e["kalan"])])
    ws.append(["", "TOPLAM", float(fin["borc"]), float(fin["iptal"]), float(fin["odeme"]), float(fin["kalan"])])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEF", (14, 36, 16, 14, 16, 16)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=6):
        for c in row:
            c.number_format = "#,##0.00"
    ws.freeze_panes = "A2"


def _xlsx_response(wb, name):
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return send_file(bio, as_attachment=True, download_name=name, mimetype=_XLSX)


def _today():
    return datetime.now(sheets.TZ).strftime("%d.%m.%Y")


def build_full_workbook():
    """Tüm sayfalar (güncel okunur) + 'Kalan borç' özeti. (wb, fin, sayılar) döner."""
    wb = Workbook()
    wb.remove(wb.active)
    used, counts = set(), []
    sheets._people["t"] = 0  # kişi listesini de güncel oku
    sheets.refresh_all(force=True)  # tüm sayfaları tek toplu istekle tazele (kota/timeout koruma)
    fin = None
    try:
        fin = finance.summary()
    except Exception as e:
        app.logger.exception(e)
    by = fin["by"] if fin else {}
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        ex = extra_txt(tb)
        debt = debt_txt(tb, by) if ex is not None else None
        tmap = (fin.get("taksit_by_row") if (fin and sheets.fold(tb["title"].strip()) == finance.TAKSIT) else None)
        _fill_sheet(wb.create_sheet(_safe_title(tb["title"], used)), tb, tb["rows"], ex, debt, tmap)
        counts.append((tb["title"], len(tb["rows"])))
    if fin:
        _fill_kalan(wb.create_sheet(_safe_title("Kalan borç", used)), fin)
    return wb, fin, counts


def parse_emails(text):
    ok, bad = [], []
    for x in re.split(r"[\s,;]+", text or ""):
        x = x.strip().lower()
        if not x:
            continue
        (ok if _MAIL.match(x) else bad).append(x)
    return list(dict.fromkeys(ok)), bad


def send_report(to, mode, user):
    """Tüm raporu Excel olarak e-postayla gönderir. Gönderilen alıcı sayısını döner."""
    if not mailer.configured():
        raise RuntimeError("E-posta ayarı yok: Render'da SMTP_USER ve SMTP_PASSWORD tanımlanmalı.")
    wb, fin, counts = build_full_workbook()
    bio = io.BytesIO()
    wb.save(bio)
    tarih = _today()
    lines = [f"Kaçak İnşaat Takip — rapor ({tarih})", ""]
    if fin:
        lines += [f"Toplam borç: {finance.tl(fin['borc'])} ₺",
                  f"Toplam ödeme: {finance.tl(fin['odeme'])} ₺",
                  f"Kalan: {finance.tl(fin['kalan'])} ₺", ""]
    lines += [f"{t}: {n} kayıt" for t, n in counts]
    lines += ["", "Ekteki Excel dosyasında tüm sayfalar ve 'Kalan borç' özeti vardır.",
              "Dosya kişisel veri (ad, TC kimlik no, vergi no) içerir; yalnızca yetkili kişilerle paylaşın.",
              "", "Bu e-posta Kaçak İnşaat Takip uygulaması tarafından " +
              ("otomatik" if mode == "otomatik" else f"{user} tarafından") + " gönderildi."]
    mailer.send(to, f"Kaçak inşaat raporu — {tarih}", "\n".join(lines),
                [(f"kacak-insaat-rapor-{tarih}.xlsx", bio.getvalue(), _XLSX)])
    return len(to)


@app.route("/rapor")
@login_required
def rapor():
    cards = [{"i": i, "title": t} for i, t in enumerate(sheets.titles())]
    recipients, last = [], None
    try:
        recipients = sheets.get_recipients()
        last = sheets.get_state("SON_GONDERIM")
    except Exception as e:
        app.logger.exception(e)
    return render_template("rapor.html", cards=cards, recipients=recipients, last=last,
                           smtp_ok=mailer.configured(), cron_ok=bool(os.environ.get("CRON_TOKEN")))


@app.route("/rapor/odeme-durumu", methods=["GET", "POST"])
@login_required
@post_only
def odeme_durumu_guncelle():
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(url_for("rapor"))
    n = sync_durum()
    sheets.log(session["user"], "ÖDEME DURUMU", "K.İNŞAAT", "", f"{n} dosya güncellendi")
    flash(f"✅ Kayıt yapılmıştır — ÖDEME DURUMU yeniden hesaplandı: {n} dosya güncellendi.", "ok")
    return redirect(url_for("rapor"))


@app.route("/rapor/hepsi.xlsx")
@login_required
def rapor_hepsi():
    wb, _fin, _c = build_full_workbook()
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
    debt = debt_txt(tb, _fin_by()) if ex is not None else None
    rows = [r for r in tb["rows"] if _hit(q, r, ex)] if q else tb["rows"]
    wb = Workbook()
    wb.remove(wb.active)
    tmap = (finance.summary().get("taksit_by_row") if sheets.fold(tb["title"].strip()) == finance.TAKSIT else None)
    _fill_sheet(wb.create_sheet(_safe_title(tb["title"], set())), tb, rows, ex, debt, tmap)
    slug = re.sub(r"[^a-z0-9]+", "-", sheets.fold(tb["title"])).strip("-") or "sayfa"
    sheets.log(session["user"], "RAPOR", tb["title"], "",
               f"Excel indirildi ({len(rows)} satır" + (f", filtre: {q})" if q else ")"))
    return _xlsx_response(wb, f"{slug}-{_today()}.xlsx")


def _sicil_bazli(fin, kind):
    """Ödemeler / iptaller için sicil bazlı özet çalışma kitabı."""
    lst = "odemeler" if kind == "odeme" else "iptaller"
    tbx = fin["tb_" + kind]
    c = finance._cols(tbx["header"])
    wb = Workbook()
    ws = wb.active
    ws.title = "Ödemeler (sicil bazlı)" if kind == "odeme" else "İptaller (sicil bazlı)"
    ws.append(["SİCİL", "ADI SOYADI", "TC KİMLİK NO", "VERGİ NO", "ADET", "TOPLAM", "SON TARİH"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1B5FA8")
    rows, toplam, adet = [], Decimal(0), 0
    for e in fin["by"].values():
        items = e[lst]
        if not items:
            continue
        pi = fin["pidx"].get(e["key"], {})
        son = items[-1][1][c["tarih"]] if "tarih" in c else ""
        rows.append([e["sicil"] or "(sicilsiz)", e["ad"], ", ".join(pi.get("tc", [])),
                     ", ".join(pi.get("vergi", [])), len(items), float(e[kind]), son])
        toplam += e[kind]
        adet += len(items)
    rows.sort(key=lambda r: -r[5])
    for r in rows:
        ws.append(r)
    ws.append(["", "TOPLAM", "", "", adet, float(toplam), ""])
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
    for col, w in zip("ABCDEFG", (14, 34, 16, 14, 8, 16, 14)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2, min_col=6, max_col=6):
        for cell in row:
            cell.number_format = "#,##0.00"
    ws.freeze_panes = "A2"
    return wb


def _toplu(fin, kind):
    """Ödemeler / iptaller için tüm kayıtlar (toplu) + alt toplam."""
    tbx = fin["tb_" + kind]
    wb = Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("Ödemeler (toplu)" if kind == "odeme" else "İptaller (toplu)")
    _fill_sheet(ws, tbx, tbx["rows"])
    c = finance._cols(tbx["header"])
    if "tutar" in c:
        total = sum((sheets.to_dec(r[1][c["tutar"]]) or Decimal(0) for r in tbx["rows"]), Decimal(0))
        line = [""] * len(tbx["header"])
        line[0] = "TOPLAM"
        line[c["tutar"]] = float(total)
        ws.append(line)
        for cell in ws[ws.max_row]:
            cell.font = Font(bold=True)
    return wb


@app.route("/rapor/liste/<kind>/<mode>.xlsx")
@login_required
def rapor_liste(kind, mode):
    if kind not in ("odemeler", "iptaller") or mode not in ("sicil", "toplu"):
        abort(404)
    k = "odeme" if kind == "odemeler" else "iptal"
    fin = finance.summary()
    if fin["tb_" + k] is None:
        flash(f"{'ÖDEMELER' if k == 'odeme' else 'İPTALLER'} sayfası bulunamadı.", "err")
        return redirect(url_for("rapor"))
    wb = _sicil_bazli(fin, k) if mode == "sicil" else _toplu(fin, k)
    sheets.log(session["user"], "RAPOR", kind.upper(), "", f"{mode} Excel indirildi")
    return _xlsx_response(wb, f"{kind}-{'sicil-bazli' if mode == 'sicil' else 'toplu'}-{_today()}.xlsx")


@app.route("/rapor/kalan.xlsx")
@login_required
def rapor_kalan():
    fin = finance.summary()
    wb = Workbook()
    ws = wb.active
    ws.title = "Kalan borç"
    _fill_kalan(ws, fin)
    sheets.log(session["user"], "RAPOR", "KALAN BORÇ", "", f"{len(fin['by'])} sicil")
    return _xlsx_response(wb, f"kalan-borc-{_today()}.xlsx")


# ---------- E-posta: alıcılar, elle gönderim, haftalık otomatik ----------
@app.route("/rapor/eposta/alici-ekle", methods=["GET", "POST"])
@login_required
@post_only
def alici_ekle():
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(url_for("rapor"))
    ok, bad = parse_emails(request.form.get("adres", ""))
    added = [e for e in ok if sheets.add_recipient(e, session["user"])]
    if added:
        flash("Haftalık alıcı eklendi: " + ", ".join(added), "ok")
    elif ok:
        flash("Bu adres zaten listede.", "ok")
    if bad:
        flash("Geçersiz adres: " + ", ".join(bad), "err")
    if not ok and not bad:
        flash("E-posta adresi yaz.", "err")
    return redirect(url_for("rapor"))


@app.route("/rapor/eposta/alici-sil", methods=["GET", "POST"])
@login_required
@post_only
def alici_sil():
    if request.method == "POST" and not claim_nonce():
        flash("Bu işlem zaten yapıldı (çift tıklama engellendi).", "ok")
        return redirect(url_for("rapor"))
    em = request.form.get("adres", "")
    if sheets.remove_recipient(em):
        flash(f"Alıcı silindi: {em}", "ok")
    return redirect(url_for("rapor"))


@app.route("/rapor/eposta/gonder", methods=["GET", "POST"])
@login_required
@post_only
def eposta_gonder():
    if request.method == "POST" and not claim_nonce():
        flash("Bu e-posta zaten gönderildi (çift tıklama engellendi).", "ok")
        return redirect(url_for("rapor"))
    mod = request.form.get("mod", "manuel")
    if mod == "kayitli":
        to, bad = sheets.get_recipients(), []
    else:
        to, bad = parse_emails(request.form.get("adresler", ""))
    if bad:
        flash("Geçersiz adres: " + ", ".join(bad), "err")
        return redirect(url_for("rapor"))
    if not to:
        flash("Gönderilecek e-posta adresi yok.", "err")
        return redirect(url_for("rapor"))
    if len(to) > 20:
        flash("Tek seferde en fazla 20 adres.", "err")
        return redirect(url_for("rapor"))
    try:
        n = send_report(to, "elle", session["user"])
        sheets.set_state("SON_GONDERIM", f"Elle ({session['user']}) · {n} alıcı · başarılı", session["user"])
        sheets.log(session["user"], "RAPOR E-POSTA", "TÜMÜ", "", ", ".join(to))
        flash(f"✅ Rapor {n} adrese gönderildi: " + ", ".join(to), "ok")
    except Exception as e:
        app.logger.exception(e)
        sheets.set_state("SON_GONDERIM", f"Elle ({session['user']}) · HATA: {type(e).__name__}", session["user"])
        flash(f"Gönderilemedi: {type(e).__name__}: {str(e)[:200]}", "err")
    return redirect(url_for("rapor"))


@app.route("/cron/haftalik")
def cron_haftalik():
    """Dışarıdan (GitHub Actions / cron-job.org) çağrılır; kayıtlı alıcılara raporu yollar."""
    tok = os.environ.get("CRON_TOKEN", "")
    given = request.headers.get("X-Cron-Token") or request.args.get("token", "")
    if not tok or not hmac.compare_digest(given.encode(), tok.encode()):
        abort(403)
    last = sheets.get_state("SON_OTOMATIK")
    if last and not request.args.get("force"):
        try:
            age = datetime.now(sheets.TZ) - datetime.fromisoformat(last[0])
            if age.total_seconds() < 12 * 3600:
                return "Zaten gönderildi, atlandı.", 200
        except ValueError:
            pass
    sync_durum()  # rapor çıkmadan önce ödeme durumları güncel olsun
    to = sheets.get_recipients()
    if not to:
        return "Kayıtlı alıcı yok.", 200
    try:
        n = send_report(to, "otomatik", "")
    except Exception as e:
        app.logger.exception(e)
        sheets.set_state("SON_GONDERIM", f"Otomatik · HATA: {type(e).__name__}")
        return f"HATA: {type(e).__name__}: {str(e)[:200]}", 500
    sheets.set_state("SON_OTOMATIK", datetime.now(sheets.TZ).isoformat(timespec="seconds"))
    sheets.set_state("SON_GONDERIM", f"Otomatik · {n} alıcı · başarılı")
    sheets.log("otomatik", "RAPOR E-POSTA", "TÜMÜ", "", ", ".join(to))
    return f"OK: {n} alıcıya gönderildi.", 200


@app.route("/saglik")
def saglik():
    """Uyandırma / sağlık kontrolü: giriş gerektirmez, veriyi arka planda ısıtır."""
    try:
        sheets.warm()
    except Exception:
        pass
    return "ok", 200


# Not: import sırasında warm() çalıştırılmaz; böylece Render uyanışı ve /login anında açılır.
# Arka plan ısıtması /saglik ucu ve TTL yenilemesi üzerinden tek kilitle yapılır.
