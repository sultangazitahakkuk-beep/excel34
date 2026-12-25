"""Google Sheets katmanı: okuma (önbellekli), ekleme, düzeltme, log."""
import os, json, time, threading, hashlib, re, datetime
from decimal import Decimal, InvalidOperation
from zoneinfo import ZoneInfo

import gspread
from gspread.utils import rowcol_to_a1
from google.oauth2.service_account import Credentials

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
TTL = int(os.getenv("CACHE_TTL", "60"))
LOG_TITLE = "_LOG"
TZ = ZoneInfo("Europe/Istanbul")

_TR = str.maketrans("çğıöşüâîû", "cgiosuaiu")


def fold(s):
    """Türkçe harfleri sadeleştir: 'İLGÜN' -> 'ilgun' (aramada ilgun yazınca bulunsun)."""
    s = str(s).replace("İ", "i").replace("I", "ı").lower()
    return s.translate(_TR)


# Başlık satırı hangi satırda? (sayfa adı -> satır no). Listede yoksa 1.
HEADER_ROW = {
    "gop odeme": 1,
    "id. para c.": 2,
    "ka.kanunu": 1,
    "k.insaat.": 1,
    "otopark": 2,
    "emlak ver.": 1,
    "k.ins.par.": 2,
    "ecrimsil": 2,
    "ecrimisil": 2,
    "arac haciz": 3,
    "arac haczi": 3,
    "idari para cezasi": 2,
    "kabahatler kanunu": 1,
    "emlak vergisi": 1,
}


def _detect_header_row(values):
    """Adı listede olmayan sayfalarda başlık satırı: ilk 6 satırdan, en az 2 dolu hücresi olan ilk satır."""
    for k, r in enumerate(values[:6], start=1):
        if sum(1 for x in r if str(x).strip()) >= 2:
            return k
    return 1

_lock = threading.RLock()
_book = None
_ws_cache = {"t": 0, "list": []}
_tables = {}
_people = {"t": 0, "g": {}}
_gen = [0]        # her invalidate'te artar: arka plan yenilemesi yazmadan önce okunmuş eski veriyi geri koymasın
_ver = [0]        # tablolar değiştikçe artar: önbellekli hesaplar için sürüm
_refreshing = {"on": False}
_pg = {"t": None, "g": {}}
_write_lock = threading.Lock()


class Conflict(Exception):
    """Kayıt, siz düzeltirken başkası tarafından değiştirilmiş."""


_book_lock = threading.Lock()


def is_transient(e):
    """Geçici Google/ağ hataları (tekrar denenebilir)."""
    name = type(e).__name__
    if name in ("Timeout", "ReadTimeout", "ConnectTimeout", "ConnectionError", "ChunkedEncodingError",
                "RemoteDisconnected", "TimeoutError", "SSLError"):
        return True
    resp = getattr(e, "response", None)
    return getattr(resp, "status_code", 0) in (429, 500, 502, 503, 504)


def _retry(fn, tries=2):
    delay = 0.5
    for k in range(tries):
        try:
            return fn()
        except Exception as e:
            if not is_transient(e) or k == tries - 1:
                raise
            time.sleep(delay)
            delay *= 1.5


def book():
    global _book
    if _book is None:
        with _book_lock:
            if _book is None:
                t0 = time.time()
                info = json.loads(os.environ["GOOGLE_CREDENTIALS_JSON"])
                creds = Credentials.from_service_account_info(info, scopes=SCOPES)
                _book = gspread.authorize(creds).open_by_key(os.environ["SHEET_ID"])
                print(f"[SHEETS] book() acildi: {time.time() - t0:.2f} sn", flush=True)
    return _book


def _visible(wl):
    """'_' ile başlayan ve gizli listedeki sayfalar uygulamada görünmez."""
    return [w for w in wl if not w.title.startswith("_") and fold(w.title.strip()) not in HIDDEN_SHEETS]


_ws_fetch = threading.Lock()


def worksheets():
    with _lock:
        if _ws_cache["list"] and time.time() - _ws_cache["t"] <= 1800:
            return _ws_cache["list"]
    with _ws_fetch:  # ağ işlemi _lock dışında: diğer istekler kilitlenmesin
        with _lock:
            if _ws_cache["list"] and time.time() - _ws_cache["t"] <= 1800:
                return _ws_cache["list"]
        t0 = time.time()
        lst = _ensure_finance(_visible(_retry(lambda: book().worksheets())))
        with _lock:
            _ws_cache["list"] = lst
            _ws_cache["t"] = time.time()
        print(f"[SHEETS] worksheets() ({len(lst)} sayfa): {time.time() - t0:.2f} sn", flush=True)
        return lst


def titles():
    return [w.title.strip() for w in worksheets()]


def col_letter(j):
    return rowcol_to_a1(1, j + 1)[:-1]


def row_hash(vals):
    return hashlib.sha1("\x1f".join(str(v).strip() for v in vals).encode()).hexdigest()


def data_version():
    return _ver[0]


def _title_range(t):
    return "'" + t.replace("'", "''") + "'"


def _build_table(i, ws, values):
    hr = HEADER_ROW.get(fold(ws.title.strip())) or _detect_header_row(values)
    raw = values[hr - 1] if len(values) >= hr else []
    data = values[hr:]

    last = 0
    for j, h in enumerate(raw):
        if str(h).strip():
            last = max(last, j + 1)
    for r in data:
        for j in range(len(r) - 1, -1, -1):
            if str(r[j]).strip():
                last = max(last, j + 1)
                break
    last = max(last, 1)

    header = []
    for j in range(last):
        h = str(raw[j] if j < len(raw) else "").replace("\n", " ").strip()
        header.append(h or f"Sütun {col_letter(j)}")

    rows = []
    for k, r in enumerate(data):
        r = [str(x) for x in r]
        r = (r + [""] * last)[:last]
        if any(x.strip() for x in r):
            rows.append((hr + 1 + k, r, fold(" ".join(r))))

    suggest = {}
    for j, h in enumerate(header):
        fh = fold(h)
        if "durum" in fh or "mahalle" in fh or "borc turu" in fh or "iptal turu" in fh:
            vals = {r[1][j].strip() for r in rows if r[1][j].strip()}
            if "borc turu" in fh:
                vals |= set(DEFAULT_BORC_TURU)
            if "iptal turu" in fh:
                vals |= set(DEFAULT_IPTAL_TURU)
            if "odeme" in fh and "durum" in fh:
                vals |= set(DEFAULT_DURUM)
            vals = sorted(vals)
            if 0 < len(vals) <= 60:
                suggest[j] = vals

    return {"t": time.time(), "i": i, "title": ws.title.strip(), "hr": hr,
            "header": header, "rows": rows, "suggest": suggest}


def _fetch_one(i, ws):
    table = _build_table(i, ws, _retry(ws.get_all_values))
    with _lock:
        _tables[i] = table
        _ver[0] += 1
    return table


_refresh_lock = threading.Lock()


def refresh_all(force=False):
    """Tüm sayfaları TEK Google isteğiyle okuyup önbelleğe koyar. Aynı anda çift okuma yapmaz."""
    with _refresh_lock:
        if not force:
            with _lock:
                if _tables and all(time.time() - c["t"] <= TTL for c in _tables.values()):
                    return True
        t0 = time.time()
        gen0 = _gen[0]
        wl = worksheets()
        res = _retry(lambda: book().values_batch_get([_title_range(w.title) for w in wl]))
        vrs = res.get("valueRanges", [])
        new = {i: _build_table(i, ws, (vrs[i].get("values", []) if i < len(vrs) else []))
               for i, ws in enumerate(wl)}
        _migrate_finance_headers_from_tables(wl, new)
        with _lock:
            if _gen[0] != gen0:
                return False
            _tables.clear()
            _tables.update(new)
            _ver[0] += 1
        print(f"[SHEETS] refresh_all ({len(wl)} sayfa): {time.time() - t0:.2f} sn", flush=True)
        return True


def _bg_refresh():
    """Eski veriyi hemen göstermeye devam ederken arka planda yeniler."""
    with _lock:
        if _refreshing["on"]:
            return
        _refreshing["on"] = True

    def run():
        try:
            refresh_all(force=True)
        except Exception as e:
            print(f"[SHEETS] bg_refresh hata: {type(e).__name__}: {e}", flush=True)
        finally:
            with _lock:
                _refreshing["on"] = False
    threading.Thread(target=run, daemon=True).start()


def warm():
    """Önbellek boş ya da eskiyse arka planda ısıt (uyandırma / sağlık kontrolü için)."""
    with _lock:
        stale = (not _tables) or any(time.time() - c["t"] > TTL for c in _tables.values())
    if stale:
        _bg_refresh()


def get_table(i, fresh=False):
    wl = worksheets()
    if i < 0 or i >= len(wl):
        return None
    with _lock:
        c = _tables.get(i)
        empty = not _tables
    if c is not None and not fresh:
        if time.time() - c["t"] > TTL:
            _bg_refresh()  # eski veriyi hemen ver, yenisini arkada oku
        return c
    if not fresh and empty:  # soğuk başlangıç: tek kilitli toplu okuma (warm ile çakışmaz)
        try:
            if refresh_all():
                with _lock:
                    c = _tables.get(i)
                if c is not None:
                    return c
        except Exception as e:
            print(f"[SHEETS] get_table({i}) refresh_all hata: {type(e).__name__}: {e}", flush=True)
            if is_transient(e):
                raise
    return _fetch_one(i, wl[i])


def invalidate(i=None):
    with _lock:
        _gen[0] += 1
        _ver[0] += 1
        _people["t"] = 0
        if i is None:
            _tables.clear()
            _ws_cache["list"] = []
        else:
            _tables.pop(i, None)


def match(query, folded_text):
    terms = fold(query).split()
    return all(t in folded_text for t in terms)


def next_number(tb):
    h = fold(tb["header"][0]).strip(" :.")
    if h not in ("no", "s.no", "s. no", "s.n", "sn", "sira", "sira no", "sira numarasi"):
        return ""
    nums = []
    for _, r, _f in tb["rows"]:
        raw = str(r[0]).strip()
        if not raw:
            continue
        if re.fullmatch(r"\d{1,3}(\.\d{3})+", raw):
            nums.append(int(raw.replace(".", "")))
            continue
        try:
            val = float(raw.replace(",", "."))
            if val.is_integer():
                nums.append(int(val))
        except ValueError:
            pass
    return str(max(nums) + 1) if nums else "1"


_ID_COL = re.compile(r"\btc\b|kimlik|vergi no|sicil|evrak")


_CEZA_NUM = re.compile(r"\s*[\d.,]+\s*(tl|₺|try)?\s*", re.I)


def _prep(values, header, numeric=(), strict=()):
    out = []
    for j, (v, h) in enumerate(zip(values, header)):
        v = str(v).strip()
        if j in strict and _CEZA_NUM.fullmatch(v):
            d = to_dec(v)
            if d is not None:
                out.append(float(d) if d % 1 else int(d))
                continue
        if j in numeric:
            d = to_dec(v)
            if d is not None:
                out.append(float(d) if d % 1 else int(d))  # sayı olarak yaz: yerel ayardan bağımsız
                continue
        if v.isdigit() and (v.startswith("0") or _ID_COL.search(fold(h))):
            v = "'" + v  # sayı değil metin olarak kalsın (başındaki 0 kaybolmasın)
        out.append(v)
    return out


def _locked(f):
    def w(*a, **k):
        with _write_lock:
            return f(*a, **k)
    w.__name__ = f.__name__
    return w


@_locked
def append_row(i, values):
    tb = get_table(i, fresh=True)
    ws = worksheets()[i]
    row = max([r[0] for r in tb["rows"]], default=tb["hr"]) + 1
    if row > ws.row_count:
        ws.add_rows(max(10, row - ws.row_count))
    n = len(tb["header"])
    rng = f"A{row}:{col_letter(n - 1)}{row}"
    ws.update(values=[_prep(values, tb["header"], _num_cols(tb), _ceza_cols(tb))], range_name=rng,
              value_input_option="USER_ENTERED")
    invalidate(i)
    return row


@_locked
def update_row(i, row, values, orig_hash):
    tb = get_table(i)
    ws = worksheets()[i]
    n = len(tb["header"])
    rng = f"A{row}:{col_letter(n - 1)}{row}"
    live = ws.get(rng)
    live = (list(live[0]) if live else [])
    live = [str(x) for x in (live + [""] * n)[:n]]
    if row_hash(live) != orig_hash:
        invalidate(i)
        raise Conflict()
    ws.update(values=[_prep(values, tb["header"], _num_cols(tb), _ceza_cols(tb))], range_name=rng,
              value_input_option="USER_ENTERED")
    invalidate(i)
    changes = []
    for h, old, new in zip(tb["header"], live, values):
        if old.strip() != str(new).strip():
            changes.append(f"{h}: '{old.strip()}' → '{str(new).strip()}'")
    return changes


def _log_sync(user, action, sheet, row, detail=""):
    """İşlem günlüğü: '_LOG' sayfasına yazar. Hata verirse uygulamayı bozmaz."""
    try:
        b = book()
        try:
            ws = b.worksheet(LOG_TITLE)
        except gspread.WorksheetNotFound:
            ws = b.add_worksheet(LOG_TITLE, rows=1000, cols=6)
            ws.append_row(["Zaman", "Kullanıcı", "İşlem", "Sayfa", "Satır", "Detay"])
        now = datetime.datetime.now(TZ).strftime("%d.%m.%Y %H:%M:%S")
        ws.append_row([now, user, action, sheet, row, detail[:2000]], value_input_option="RAW")
    except Exception:
        pass


def log(user, action, sheet, row, detail=""):
    """İşlem günlüğü arka planda yazılır; kayıt işlemi bunu beklemez."""
    threading.Thread(target=_log_sync, args=(user, action, sheet, row, detail), daemon=True).start()


# ---------- Ek kişiler (ayrı "KİŞİLER" sayfası, S.N. ile eşleşir) ----------
PEOPLE_TITLE = "KİŞİLER"
PEOPLE_HEADER = ["KAYNAK", "S.N.", "ADI SOYADI", "SİCİL", "TC KİMLİK NO", "VERGİ NO"]
_people_hdr = {"ok": False}
# Uygulamada hiç gösterilmeyen / okunmayan sayfalar (Drive'da durabilir). Ad: fold edilmiş hâli.
HIDDEN_SHEETS = {"siciller"}
# Ek kişi desteği olan sayfalar (sayfa adı, fold edilmiş hâliyle)
PEOPLE_SHEETS = {"k.insaat."}


LINKED_NAMES = {"k.insaat", "kacak insaat"}


def src_key(name):
    """Kaçak inşaat sayfasının eski/yeni adları (K.İNŞAAT., KAÇAK İNŞAAT) aynı anahtara düşer."""
    f = fold(str(name).strip()).rstrip(". ")
    return "kacak-insaat" if f in LINKED_NAMES else fold(str(name).strip())


def is_linked(title):
    return src_key(title) == "kacak-insaat"


def _people_ws(create=False):
    b = book()
    try:
        ws = b.worksheet(PEOPLE_TITLE)
    except gspread.WorksheetNotFound:
        if not create:
            return None
        ws = b.add_worksheet(PEOPLE_TITLE, rows=1000, cols=len(PEOPLE_HEADER))
        ws.update(values=[PEOPLE_HEADER], range_name="A1:F1")
        _people_hdr["ok"] = True
        invalidate()
        return ws
    if not _people_hdr["ok"]:
        _people_hdr["ok"] = True
        try:  # eski 4 sütunlu KİŞİLER sayfasına TC / VERGİ NO başlıklarını ekle
            if ws.row_values(1)[:len(PEOPLE_HEADER)] != PEOPLE_HEADER:
                ws.update(values=[PEOPLE_HEADER], range_name="A1:F1")
        except Exception:
            pass
    return ws


def people_groups():
    """{(sayfa_fold, S.N.): [(satır, ad, sicil, tc, vergi), ...]} — KİŞİLER tablosundan (ek istek yok)."""
    i = find_sheet(fold(PEOPLE_TITLE))
    if i is None:
        return {}
    tb = get_table(i)
    if tb is None:
        return {}
    if _pg["t"] == tb["t"]:
        return _pg["g"]
    g = {}
    for rn, vals, _f in tb["rows"]:
        r = ([str(x).strip() for x in vals] + [""] * 6)[:6]
        g.setdefault((src_key(r[0]), r[1]), []).append((rn, r[2], r[3], r[4], r[5]))
    _pg["t"], _pg["g"] = tb["t"], g
    return g


def _txt(v):
    v = str(v).strip()
    return "'" + v if v.isdigit() else v


@_locked
def save_people(title, old_sn, new_sn, persons):
    """persons: [(ad, sicil, tc, vergi), ...]. Eski satırları yeniden kullanır, fazlasını ekler, silinenleri boşaltır."""
    persons = [tuple(str(x).strip() for x in p) for p in persons if any(str(x).strip() for x in p)]
    ws = _people_ws(create=bool(persons))
    if ws is None:
        return
    key = (src_key(title), str(old_sn).strip())
    vals = ws.get_all_values()
    old_rows = []
    for k, r in enumerate(vals[1:], start=2):
        r = (list(r) + [""] * 6)[:6]
        if (src_key(r[0]), r[1].strip()) == key:
            old_rows.append(k)
    new = [[title.strip(), str(new_sn).strip(), a, _txt(sc), _txt(tc), _txt(vg)]
           for a, sc, tc, vg in persons]
    data = []
    for idx, row in enumerate(old_rows):
        line = new[idx] if idx < len(new) else [""] * 6
        data.append({"range": f"A{row}:F{row}", "values": [line]})
    extra = new[len(old_rows):]
    if extra:
        start = len(vals) + 1
        end = start + len(extra) - 1
        if end > ws.row_count:
            ws.add_rows(max(10, end - ws.row_count))
        data.append({"range": f"A{start}:F{end}", "values": extra})
    if data:
        ws.batch_update(data, value_input_option="USER_ENTERED")
    j = find_sheet(fold(PEOPLE_TITLE))
    invalidate(j)


# ---------- Borç / ödeme sayfaları ----------
FINANCE_SHEETS = {
    "BORÇLAR": ["SİCİL", "ADI SOYADI", "BORÇ TÜRÜ", "TARİH", "K.NO./AÇIKLAMA", "TUTAR", "TC KİMLİK NO", "VERGİ NO"],
    "ÖDEMELER": ["SİCİL", "ADI SOYADI", "TARİH", "MAKBUZ NO", "AÇIKLAMA", "TUTAR", "TC KİMLİK NO", "VERGİ NO"],
    "İPTALLER": ["SİCİL", "ADI SOYADI", "TARİH", "İPTAL TÜRÜ", "K.NO./AÇIKLAMA", "TUTAR", "TC KİMLİK NO", "VERGİ NO"],
    "TAKSİTLER": ["SİCİL", "ADI SOYADI", "DOSYA NO", "TAKSİT NO", "VADE TARİHİ", "TUTAR", "ÖNCEKİ ÖDEME", "AÇIKLAMA", "TC KİMLİK NO", "VERGİ NO"],
}
FIN_KEYS = {fold(t) for t in FINANCE_SHEETS}
DEFAULT_IPTAL_TURU = ["TAM İPTAL", "KISMİ İPTAL"]
DEFAULT_DURUM = ["TAHSİL", "İPTAL"]
DEFAULT_BORC_TURU = ["Kaçak inşaat cezası", "İdari para cezası", "Emlak vergisi",
                     "Ecrimisil / kira bedeli", "Otopark", "GOP ödemesi"]
_ensured = {"done": False}
_hdr_migrated = {"done": False}


def _ensure_finance(lst):
    """BORÇLAR / ÖDEMELER / İPTALLER sayfaları yoksa bir kere oluşturur; varsa ek Google isteği yapmaz."""
    if _ensured["done"]:
        return lst
    _ensured["done"] = True
    try:
        have = {fold(w.title.strip()) for w in lst}
        missing = [(t, h) for t, h in FINANCE_SHEETS.items() if fold(t) not in have]
        if missing:
            b = book()
            for t, h in missing:
                ws = b.add_worksheet(t, rows=2000, cols=len(h))
                ws.update(values=[h], range_name=f"A1:{col_letter(len(h) - 1)}1")
            lst = _visible(b.worksheets())
    except Exception:
        pass
    return lst


def _migrate_finance_headers_from_tables(wl, new_tables):
    """Toplu okunan başlıklardan TC KİMLİK NO / VERGİ NO eksikse ekler (ek okuma isteği yapmaz)."""
    if _hdr_migrated["done"]:
        return
    _hdr_migrated["done"] = True
    for i, w in enumerate(wl):
        if fold(w.title.strip()) not in FIN_KEYS:
            continue
        tb = new_tables.get(i)
        if not tb or not tb["header"]:
            continue
        try:
            hdr = tb["header"]
            low = [fold(h) for h in hdr]
            need = []
            if not any(re.search(r"\btc\b|kimlik", f) for f in low):
                need.append("TC KİMLİK NO")
            if not any("vergi" in f for f in low):
                need.append("VERGİ NO")
            if need:
                j = len(hdr)
                w.update(values=[need], range_name=f"{col_letter(j)}1:{col_letter(j + len(need) - 1)}1")
                tb["header"] = list(hdr) + need
        except Exception:
            pass


def find_sheet(foldname):
    for i, w in enumerate(worksheets()):
        if fold(w.title.strip()) == foldname:
            return i
    return None


def _num_cols(tb):
    if fold(tb["title"].strip()) in FIN_KEYS:
        return {j for j, h in enumerate(tb["header"]) if fold(h) in ("tutar", "onceki odeme")}
    return set()


def _ceza_cols(tb):
    """Kişi/borç bağlantılı sayfalarda CEZA TUTARI sayı olarak yazılsın (yerel ayardan bağımsız)."""
    if is_linked(tb["title"]):
        return {j for j, h in enumerate(tb["header"]) if "ceza" in fold(h)}
    return set()


def to_dec(v):
    """'8000', '8.000,50', '8,000.50', 8000.5 -> Decimal. Çözülemezse None. (Tek ayraç: virgül=ondalık; 3'lü nokta=binlik)"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = re.sub(r"[^\d.,\-]", "", str(v))
    if not re.search(r"\d", s):
        return None
    neg = s.startswith("-")
    s = s.replace("-", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", "") if s.count(",") > 1 else s.replace(",", ".")
    elif "." in s and re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        d = Decimal(s)
    except InvalidOperation:
        return None
    return -d if neg else d


# ---------- SİCİLLER (kişi kayıt defteri: sicil + ad + TC + vergi no) ----------
def split_sicil(v):
    return [x for x in re.split(r"[\s,;/]+", str(v)) if x.strip()]


def skey(v):
    return fold(str(v).strip())


def colmap(header):
    """Başlıklardan sütun yerlerini bul: sicil, ad, tutar, tarih, tc, vergi."""
    d = {}
    for j, h in enumerate(header):
        f = fold(h).strip()
        if "sicil" in f and "sicil" not in d:
            d["sicil"] = j
        elif "adi" in f and ("soyad" in f or "soyar" in f) and "ad" not in d:
            d["ad"] = j
        elif f == "tutar" and "tutar" not in d:
            d["tutar"] = j
        elif f == "tarih" and "tarih" not in d:
            d["tarih"] = j
        elif (re.search(r"\btc\b", f) or "kimlik" in f) and "tc" not in d:
            d["tc"] = j
        elif ("vergi" in f or re.search(r"\bvkn\b", f)) and "vergi" not in d:
            d["vergi"] = j
        elif "ceza" in f and "ceza" not in d:
            d["ceza"] = j
        elif "odeme" in f and "durum" in f and "odeme_durum" not in d:
            d["odeme_durum"] = j
    return d


# ---------- Ayarlar (_AYARLAR sayfası): rapor alıcıları ve gönderim durumu ----------
SETTINGS_TITLE = "_AYARLAR"
SETTINGS_HEADER = ["TÜR", "DEĞER", "EKLEYEN", "ZAMAN"]


def _now_str():
    return datetime.datetime.now(TZ).strftime("%d.%m.%Y %H:%M")


def _settings_ws(create=False):
    b = book()
    try:
        return b.worksheet(SETTINGS_TITLE)
    except gspread.WorksheetNotFound:
        if not create:
            return None
        ws = b.add_worksheet(SETTINGS_TITLE, rows=200, cols=4)
        ws.update(values=[SETTINGS_HEADER], range_name="A1:D1")
        return ws


def settings_rows():
    ws = _settings_ws()
    if ws is None:
        return []
    out = []
    for k, r in enumerate(ws.get_all_values()[1:], start=2):
        r = (list(r) + [""] * 4)[:4]
        if any(x.strip() for x in r):
            out.append((k,) + tuple(x.strip() for x in r))
    return out  # (satır, tür, değer, ekleyen, zaman)


def get_recipients():
    return [r[2] for r in settings_rows() if r[1] == "HAFTALIK_ALICI"]


@_locked
def add_recipient(email, user):
    email = email.strip().lower()
    if email in [x.lower() for x in get_recipients()]:
        return False
    ws = _settings_ws(create=True)
    row = len(ws.get_all_values()) + 1
    ws.update(values=[["HAFTALIK_ALICI", email, user, _now_str()]],
              range_name=f"A{row}:D{row}", value_input_option="RAW")
    return True


@_locked
def remove_recipient(email):
    ws = _settings_ws()
    if ws is None:
        return 0
    n = 0
    for k, tur, val, _u, _z in settings_rows():
        if tur == "HAFTALIK_ALICI" and val.lower() == email.strip().lower():
            ws.update(values=[["", "", "", ""]], range_name=f"A{k}:D{k}", value_input_option="RAW")
            n += 1
    return n


def get_state(key):
    for _k, tur, val, _u, z in settings_rows():
        if tur == key:
            return val, z
    return None


@_locked
def set_state(key, value, user=""):
    ws = _settings_ws(create=True)
    rows = [r for r in settings_rows() if r[1] == key]
    line = [key, str(value), user, _now_str()]
    if rows:
        k = rows[0][0]
        ws.update(values=[line], range_name=f"A{k}:D{k}", value_input_option="RAW")
    else:
        k = len(ws.get_all_values()) + 1
        ws.update(values=[line], range_name=f"A{k}:D{k}", value_input_option="RAW")


# ---------- Dosya numarası değişince BORÇLAR / İPTALLER açıklamalarındaki "Dosya <S.N.>" etiketi ----------
def rename_dosya_marker(old_sn, new_sn):
    """BORÇLAR ve İPTALLER'de 'Dosya <eski>' ile başlayan açıklamaları yeni dosya numarasıyla günceller."""
    old, new = f"Dosya {str(old_sn).strip()}", f"Dosya {str(new_sn).strip()}"
    total = 0
    old_raw, new_raw = str(old_sn).strip(), str(new_sn).strip()
    for name in ("borclar", "iptaller", "taksitler"):
        i = find_sheet(name)
        if i is None:
            continue
        tb = get_table(i)
        j = col_find(tb["header"], "aciklama")
        dj = col_find(tb["header"], "dosya") if name == "taksitler" else None
        if j is None and dj is None:
            continue
        cells = []
        for rn, vals, _f in tb["rows"]:
            if j is not None:
                v = vals[j].strip()
                if v == old or v.startswith(old + " "):
                    cells.append((rn, j, new + v[len(old):]))
            if dj is not None and vals[dj].strip() == old_raw:
                cells.append((rn, dj, new_raw))
        total += set_cells(i, cells) if cells else 0
    return total


def col_find(header, *needles):
    """Başlığı verilen parçaların (fold) hepsini içeren ilk sütunun yeri (yoksa None)."""
    for j, h in enumerate(header):
        f = fold(h)
        if all(n in f for n in needles):
            return j
    return None


@_locked
def append_rows(i, rows):
    """Birden fazla satırı tek yazmayla sayfanın sonuna ekler. İlk satırın numarasını döner."""
    if not rows:
        return None
    tb = get_table(i, fresh=True)
    ws = worksheets()[i]
    n = len(tb["header"])
    last = col_letter(n - 1)
    start = max([r[0] for r in tb["rows"]], default=tb["hr"]) + 1
    end = start + len(rows) - 1
    if end > ws.row_count:
        ws.add_rows(max(10, end - ws.row_count))
    data = [{"range": f"A{start}:{last}{end}",
             "values": [_prep(r, tb["header"], _num_cols(tb), _ceza_cols(tb)) for r in rows]}]
    ws.batch_update(data, value_input_option="USER_ENTERED")
    invalidate(i)
    return start


@_locked
def clear_row(i, row):
    """Satırın tüm hücrelerini boşaltır (satır numaraları kaymasın diye satır silinmez)."""
    tb = get_table(i, fresh=True)
    ws = worksheets()[i]
    n = len(tb["header"])
    ws.update(values=[[""] * n], range_name=f"A{row}:{col_letter(n - 1)}{row}", value_input_option="RAW")
    invalidate(i)


@_locked
def clear_rows(i, rows):
    """Birden fazla satırı tek Google isteğiyle boşaltır."""
    rows = sorted({int(r) for r in rows})
    if not rows:
        return 0
    tb = get_table(i, fresh=True)
    ws = worksheets()[i]
    n = len(tb["header"])
    last = col_letter(n - 1)
    blank = [[""] * n]
    data = [{"range": f"A{r}:{last}{r}", "values": blank} for r in rows]
    ws.batch_update(data, value_input_option="RAW")
    invalidate(i)
    return len(rows)


@_locked
def set_cells(i, cells):
    """cells: [(satır, sütun_no(0'dan), değer)] — yalnızca bu hücreleri yazar (satırın geri kalanına dokunmaz)."""
    if not cells:
        return 0
    ws = worksheets()[i]
    data = [{"range": f"{col_letter(j)}{rn}", "values": [[v]]} for rn, j, v in cells]
    ws.batch_update(data, value_input_option="USER_ENTERED")
    invalidate(i)
    return len(cells)
