"""Borç / ödeme hesapları: sicil üzerinden kalan tutar."""
import re
from decimal import Decimal

import sheets

fold = sheets.fold
D0 = Decimal(0)
BORC = "borclar"
ODEME = "odemeler"


def is_finance(title):
    return fold(title.strip()) in (BORC, ODEME)


def tl(d):
    if d is None:
        return ""
    s = f"{Decimal(d).quantize(Decimal('0.01')):,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


split_sicil = sheets.split_sicil
skey = sheets.skey
_cols = sheets.colmap


def people_index():
    """Tüm sayfalardaki SİCİL sütunlarından {anahtar: {'sicil':..., 'names':[...]}}"""
    idx = {}
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        c = _cols(tb["header"])
        if "sicil" not in c:
            continue
        for _rn, vals, _f in tb["rows"]:
            names = vals[c["ad"]].strip() if "ad" in c else ""
            tc = vals[c["tc"]].strip() if "tc" in c else ""
            vg = vals[c["vergi"]].strip() if "vergi" in c else ""
            for s in split_sicil(vals[c["sicil"]]):
                e = idx.setdefault(skey(s), {"sicil": s, "names": [], "tc": [], "vergi": []})
                if tc and tc not in e["tc"]:
                    e["tc"].append(tc)
                if vg and vg not in e["vergi"]:
                    e["vergi"].append(vg)
                for nm in [x.strip() for x in names.split("\n") if x.strip()]:
                    if nm not in e["names"]:
                        e["names"].append(nm)
    return idx


def summary():
    ib, io_ = sheets.find_sheet(BORC), sheets.find_sheet(ODEME)
    pidx = people_index()
    res = {"ib": ib, "io": io_, "pidx": pidx, "by": {}, "borc": D0, "odeme": D0,
           "kalan": D0, "bad": 0, "tb_borc": None, "tb_odeme": None}
    by = res["by"]

    def ent(k, s):
        return by.setdefault(k, {"key": k, "sicil": s, "ad": "", "borc": D0, "odeme": D0,
                                 "kalan": D0, "borclar": [], "odemeler": []})

    for kind, idx, lst in (("borc", ib, "borclar"), ("odeme", io_, "odemeler")):
        if idx is None:
            continue
        tb = sheets.get_table(idx)
        res["tb_" + kind] = tb
        c = _cols(tb["header"])
        if "tutar" not in c:
            continue
        for rn, vals, _f in tb["rows"]:
            s = vals[c["sicil"]].strip() if "sicil" in c else ""
            d = sheets.to_dec(vals[c["tutar"]])
            if d is None:
                res["bad"] += 1
                d = D0
            e = ent(skey(s), s)
            e[kind] += d
            e[lst].append((rn, vals))
            res[kind] += d
            if not e["ad"] and "ad" in c and vals[c["ad"]].strip():
                e["ad"] = vals[c["ad"]].strip()
    for k, e in by.items():
        e["kalan"] = e["borc"] - e["odeme"]
        if not e["ad"]:
            e["ad"] = " / ".join(pidx.get(k, {}).get("names", [])[:3])
    res["kalan"] = res["borc"] - res["odeme"]
    return res


def prepare(tb, values):
    """Kayıttan önce: sicil zorunlu, tek sicil, tutar geçerli; ad boşsa sicilden doldur."""
    c = _cols(tb["header"])
    values = list(values)
    if "sicil" not in c or "tutar" not in c:
        return values, None
    s = values[c["sicil"]].strip()
    if not s:
        return values, "Sicil boş olamaz. Borç ve ödeme sicil üzerinden takip edilir."
    if len(split_sicil(s)) > 1:
        return values, "Tek sicil yaz. Her kişinin borcunu ayrı kayıt olarak gir."
    d = sheets.to_dec(values[c["tutar"]])
    if d is None or d <= 0:
        return values, "Tutar geçerli bir sayı olmalı (örn. 8000 veya 8.000,50)."
    if "ad" in c and not values[c["ad"]].strip():
        names = people_index().get(skey(s), {}).get("names", [])
        if names:
            values[c["ad"]] = " / ".join(names[:3])
    return values, None


def prefill(tb, values, args, today):
    c = _cols(tb["header"])
    if "sicil" in c and args.get("sicil"):
        values[c["sicil"]] = args.get("sicil")
    if "ad" in c and args.get("ad"):
        values[c["ad"]] = args.get("ad")
    if "tarih" in c and not values[c["tarih"]]:
        values[c["tarih"]] = today
    return values


def sicil_of(tb, values):
    c = _cols(tb["header"])
    return values[c["sicil"]].strip() if "sicil" in c else ""


def find_candidates(q, fin):
    """Sicil, isim, TC veya vergi no ile eşleşen kişiler (kalan borçlarıyla)."""
    by, pidx = fin["by"], fin["pidx"]
    fq = fold(q)
    qd = re.sub(r"\D", "", q) if re.fullmatch(r"[\d\s]+", q.strip()) else ""
    out = []
    for k in set(by) | set(pidx):
        if not k:
            continue
        p = pidx.get(k, {})
        names = " / ".join(p.get("names", [])[:3]) or by.get(k, {}).get("ad", "")
        ids = [re.sub(r"\D", "", x) for x in p.get("tc", []) + p.get("vergi", [])]
        if fq in k or fq in fold(names) or (len(qd) >= 4 and any(qd in i for i in ids)):
            out.append({"sicil": (by.get(k) or p)["sicil"], "ad": names,
                        "kalan": by[k]["kalan"] if k in by else None,
                        "tc": ", ".join(p.get("tc", [])), "vergi": ", ".join(p.get("vergi", []))})
    out.sort(key=lambda c: c["sicil"])
    return out


def _bad_ids(v, pattern):
    for t in [x for x in re.split(r"[\s,;/]+", str(v)) if x]:
        if not re.fullmatch(pattern, t):
            return True
    return False


_TC_MSG = "TC kimlik no 11 haneli rakam olmalı."
_VN_MSG = "Vergi no 10 haneli rakam olmalı (şahıs için 11 haneli TC no da olabilir)."


def check_ids(tb, values):
    c = _cols(tb["header"])
    if "tc" in c and _bad_ids(values[c["tc"]], r"\d{11}"):
        return _TC_MSG
    if "vergi" in c and _bad_ids(values[c["vergi"]], r"\d{10,11}"):
        return _VN_MSG
    return None


def check_people(people):
    for _a, _s, tc, vg in people:
        if tc and _bad_ids(tc, r"\d{11}"):
            return _TC_MSG
        if vg and _bad_ids(vg, r"\d{10,11}"):
            return _VN_MSG
    return None


def collect_for_siciller():
    """K.İNŞAAT (ek kişi destekli sayfalar) ve KİŞİLER sayfalarındaki sicil, ad, TC, vergi no."""
    items = []
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        sf = fold(tb["title"].strip())
        if not (sheets.is_linked(tb["title"]) or sf == "kisiler"):
            continue
        c = _cols(tb["header"])
        if "sicil" not in c:
            continue
        for _rn, vals, _f in tb["rows"]:
            sl = split_sicil(vals[c["sicil"]])

            def g(k):
                return vals[c[k]].strip().replace("\n", " / ") if k in c and len(sl) == 1 else ""
            for s in sl:
                items.append((s, g("ad"), g("tc"), g("vergi")))
    return items


def linked_records(key):
    """Bu sicile ait kaçak inşaat kayıtları (ana satır sicili veya ek kişi olarak)."""
    g = sheets.people_groups()
    ek = {k for k, ps in g.items() if any(p[2] and skey(p[2]) == key for p in ps)}
    out = []
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        if not sheets.is_linked(tb["title"]):
            continue
        c = _cols(tb["header"])
        sf = fold(tb["title"].strip())
        rows = []
        for rn, vals, _f in tb["rows"]:
            main = "sicil" in c and key in [skey(x) for x in split_sicil(vals[c["sicil"]])]
            sn = vals[0].strip()
            if main or (sn and (sf, sn) in ek):
                rows.append((rn, vals))
        if rows:
            out.append({"tb": tb, "rows": rows})
    return out


def check_siciller(tb, values, row=None):
    """SİCİLLER sayfasında sicil boş olamaz ve tekrar edemez."""
    if fold(tb["title"].strip()) != "siciller":
        return None
    c = _cols(tb["header"])
    if "sicil" not in c:
        return None
    s = values[c["sicil"]].strip()
    if not s:
        return "Sicil boş olamaz."
    if len(split_sicil(s)) > 1:
        return "Tek sicil yaz. Her kişi ayrı satırda olmalı."
    for rn, vals, _f in tb["rows"]:
        if rn != row and skey(vals[c["sicil"]]) == skey(s):
            return f"Sicil {s} zaten kayıtlı (satır {rn})."
    return None
