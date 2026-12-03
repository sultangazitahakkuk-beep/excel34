"""Google Sheets katmanı: okuma (önbellekli), ekleme, düzeltme, log."""
import os, json, time, threading, hashlib, re, datetime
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
    "arac haciz": 3,
}

_lock = threading.RLock()
_book = None
_ws_cache = {"t": 0, "list": []}
_tables = {}


class Conflict(Exception):
    """Kayıt, siz düzeltirken başkası tarafından değiştirilmiş."""


def book():
    global _book
    if _book is None:
        info = json.loads(os.environ["GOOGLE_CREDENTIALS_JSON"])
        creds = Credentials.from_service_account_info(info, scopes=SCOPES)
        _book = gspread.authorize(creds).open_by_key(os.environ["SHEET_ID"])
    return _book


def worksheets():
    with _lock:
        if not _ws_cache["list"] or time.time() - _ws_cache["t"] > 300:
            _ws_cache["list"] = [w for w in book().worksheets() if not w.title.startswith("_")]
            _ws_cache["t"] = time.time()
        return _ws_cache["list"]


def titles():
    return [w.title.strip() for w in worksheets()]


def col_letter(j):
    return rowcol_to_a1(1, j + 1)[:-1]


def row_hash(vals):
    return hashlib.sha1("\x1f".join(str(v).strip() for v in vals).encode()).hexdigest()


def get_table(i, fresh=False):
    wl = worksheets()
    if i < 0 or i >= len(wl):
        return None
    ws = wl[i]
    with _lock:
        c = _tables.get(i)
        if c and not fresh and time.time() - c["t"] < TTL:
            return c

    values = ws.get_all_values()
    hr = HEADER_ROW.get(fold(ws.title.strip()), 1)
    raw = values[hr - 1] if len(values) >= hr else []
    data = values[hr:]

    last = 0
    for j, h in enumerate(raw):
        if h.strip():
            last = max(last, j + 1)
    for r in data:
        for j in range(len(r) - 1, -1, -1):
            if str(r[j]).strip():
                last = max(last, j + 1)
                break
    last = max(last, 1)

    header = []
    for j in range(last):
        h = (raw[j] if j < len(raw) else "").replace("\n", " ").strip()
        header.append(h or f"Sütun {col_letter(j)}")

    rows = []
    for k, r in enumerate(data):
        r = (list(r) + [""] * last)[:last]
        if any(str(x).strip() for x in r):
            rows.append((hr + 1 + k, r, fold(" ".join(r))))

    suggest = {}
    for j, h in enumerate(header):
        fh = fold(h)
        if "durum" in fh or "mahalle" in fh:
            vals = sorted({r[1][j].strip() for r in rows if r[1][j].strip()})
            if 0 < len(vals) <= 60:
                suggest[j] = vals

    table = {"t": time.time(), "i": i, "title": ws.title.strip(), "hr": hr,
             "header": header, "rows": rows, "suggest": suggest}
    with _lock:
        _tables[i] = table
    return table


def invalidate(i=None):
    with _lock:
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
    if h not in ("no", "s.no", "s.n", "sira"):
        return ""
    nums = []
    for _, r, _f in tb["rows"]:
        try:
            nums.append(int(float(str(r[0]).replace(",", "."))))
        except ValueError:
            pass
    return str(max(nums) + 1) if nums else "1"


_ID_COL = re.compile(r"\btc\b|kimlik|vergi no|sicil|evrak")


def _prep(values, header):
    out = []
    for v, h in zip(values, header):
        v = str(v).strip()
        if v.isdigit() and (v.startswith("0") or _ID_COL.search(fold(h))):
            v = "'" + v  # sayı değil metin olarak kalsın (başındaki 0 kaybolmasın)
        out.append(v)
    return out


def append_row(i, values):
    tb = get_table(i, fresh=True)
    ws = worksheets()[i]
    row = max([r[0] for r in tb["rows"]], default=tb["hr"]) + 1
    if row > ws.row_count:
        ws.add_rows(max(10, row - ws.row_count))
    n = len(tb["header"])
    rng = f"A{row}:{col_letter(n - 1)}{row}"
    ws.update(values=[_prep(values, tb["header"])], range_name=rng,
              value_input_option="USER_ENTERED")
    invalidate(i)
    return row


def update_row(i, row, values, orig_hash):
    tb = get_table(i)
    ws = worksheets()[i]
    n = len(tb["header"])
    rng = f"A{row}:{col_letter(n - 1)}{row}"
    live = ws.get(rng)
    live = (list(live[0]) if live else [])
    live = (live + [""] * n)[:n]
    if row_hash(live) != orig_hash:
        invalidate(i)
        raise Conflict()
    ws.update(values=[_prep(values, tb["header"])], range_name=rng,
              value_input_option="USER_ENTERED")
    invalidate(i)
    changes = []
    for h, old, new in zip(tb["header"], live, values):
        if old.strip() != str(new).strip():
            changes.append(f"{h}: '{old.strip()}' → '{str(new).strip()}'")
    return changes


def log(user, action, sheet, row, detail=""):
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
