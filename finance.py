"""Borç / ödeme hesapları: sicil üzerinden kalan tutar."""
import re, datetime
from decimal import Decimal

import sheets

fold = sheets.fold
D0 = Decimal(0)
BORC = "borclar"
ODEME = "odemeler"
IPTAL = "iptaller"
TAKSIT = "taksitler"


def is_finance(title):
    return fold(title.strip()) in (BORC, ODEME, IPTAL, TAKSIT)


def _parse_date(s):
    s = str(s or "").strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def tl(d):
    if d is None:
        return ""
    s = f"{Decimal(d).quantize(Decimal('0.01')):,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


split_sicil = sheets.split_sicil
skey = sheets.skey
_cols = sheets.colmap


_memo = {"pv": None, "pidx": None, "sv": None, "sum": None}


def people_index():
    """Tüm sayfalardaki SİCİL sütunlarından {anahtar: {'sicil':..., 'names':[...]}}"""
    v = sheets.data_version()
    if _memo["pv"] == v and _memo["pidx"] is not None:
        return _memo["pidx"]
    idx = {}
    seen = {}
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        c = _cols(tb["header"])
        if "sicil" not in c:
            continue
        ci_sc = c["sicil"]
        ci_ad = c.get("ad")
        ci_tc = c.get("tc")
        ci_vg = c.get("vergi")
        for _rn, vals, _f in tb["rows"]:
            raw_sc = vals[ci_sc]
            if not raw_sc or not raw_sc.strip():
                continue
            names = vals[ci_ad].strip() if ci_ad is not None else ""
            tc = vals[ci_tc].strip() if ci_tc is not None else ""
            vg = vals[ci_vg].strip() if ci_vg is not None else ""
            for s in split_sicil(raw_sc):
                k = skey(s)
                if k not in idx:
                    idx[k] = {"sicil": s, "names": [], "tc": [], "vergi": []}
                    seen[k] = (set(), set(), set())
                e = idx[k]
                sn, stc, svg = seen[k]
                if tc and tc not in stc:
                    stc.add(tc)
                    e["tc"].append(tc)
                if vg and vg not in svg:
                    svg.add(vg)
                    e["vergi"].append(vg)
                if names:
                    for nm in names.split("\n"):
                        nm = nm.strip()
                        if nm and nm not in sn:
                            sn.add(nm)
                            e["names"].append(nm)
    _memo["pv"], _memo["pidx"] = v, idx
    return idx


def summary():
    v = sheets.data_version()
    if _memo["sv"] == v and _memo["sum"] is not None:
        return _memo["sum"]
    res = _summary()
    _memo["sv"], _memo["sum"] = v, res
    return res


def _summary():
    ib, io_, ii, it = (sheets.find_sheet(BORC), sheets.find_sheet(ODEME),
                       sheets.find_sheet(IPTAL), sheets.find_sheet(TAKSIT))
    pidx = people_index()
    res = {"ib": ib, "io": io_, "ii": ii, "it": it, "pidx": pidx, "by": {}, "borc": D0, "odeme": D0,
           "iptal": D0, "kalan": D0, "bad": 0, "tb_borc": None, "tb_odeme": None, "tb_iptal": None,
           "tb_taksit": None, "taksit_by_row": {}}
    by = res["by"]

    def ent(k, s):
        return by.setdefault(k, {"key": k, "sicil": s, "ad": "", "borc": D0, "odeme": D0, "iptal": D0,
                                 "kalan": D0, "borclar": [], "odemeler": [], "iptaller": [],
                                 "taksitler": [], "taksit_plan": [], "taksit_ozet": None})

    for kind, idx, lst in (("borc", ib, "borclar"), ("odeme", io_, "odemeler"), ("iptal", ii, "iptaller")):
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

    # TAKSİTLER: her taksit satırına yapılan ödemeler sırayla (FIFO) dağıtılır
    raw_taksit = {}
    if it is not None:
        tb = sheets.get_table(it)
        res["tb_taksit"] = tb
        c = _cols(tb["header"])
        if "tutar" in c:
            j_dosya = sheets.col_find(tb["header"], "dosya")
            j_tno = sheets.col_find(tb["header"], "taksit")
            j_vade = sheets.col_find(tb["header"], "vade")
            if j_vade is None:
                j_vade = c.get("tarih")
            j_onc = sheets.col_find(tb["header"], "onceki")
            j_ack = sheets.col_find(tb["header"], "aciklama")
            for rn, vals, _f in tb["rows"]:
                s = vals[c["sicil"]].strip() if "sicil" in c else ""
                d = sheets.to_dec(vals[c["tutar"]])
                if d is None:
                    d = D0
                onc = sheets.to_dec(vals[j_onc]) if (j_onc is not None and vals[j_onc].strip()) else D0
                if onc is None:
                    onc = D0
                k = skey(s)
                e = ent(k, s)
                e["taksitler"].append((rn, vals))
                if not e["ad"] and "ad" in c and vals[c["ad"]].strip():
                    e["ad"] = vals[c["ad"]].strip()
                raw_taksit.setdefault(k, []).append({
                    "rn": rn,
                    "sicil": s,
                    "ad": vals[c["ad"]].strip() if "ad" in c else "",
                    "dosya": vals[j_dosya].strip() if j_dosya is not None else "",
                    "no": vals[j_tno].strip() if j_tno is not None else "",
                    "vade": vals[j_vade].strip() if j_vade is not None else "",
                    "tutar": max(d, D0),
                    "onceki": max(onc, D0),
                    "ack": vals[j_ack].strip() if j_ack is not None else "",
                })

    today_d = datetime.datetime.now(sheets.TZ).date()
    for k, e in by.items():
        e["kalan"] = e["borc"] - e["iptal"] - e["odeme"]
        if not e["ad"]:
            e["ad"] = " / ".join(pidx.get(k, {}).get("names", [])[:3])
        items = raw_taksit.get(k)
        if items:
            items.sort(key=lambda x: x["rn"])
            baseline = items[0]["onceki"]
            avail = max(e["odeme"] - baseline, D0)
            tot_t, tot_o, tot_k, paid_cnt, late_cnt = D0, D0, D0, 0, 0
            plan = []
            for item in items:
                tut = item["tutar"]
                odn = min(tut, avail)
                avail -= odn
                kal = max(tut - odn, D0)
                vd = _parse_date(item["vade"])
                overdue = bool(kal > 0 and vd and vd < today_d)
                if tut > 0 and kal <= 0:
                    durum, cls = "ÖDENDİ", "b-ok"
                    paid_cnt += 1
                elif odn > 0:
                    if overdue:
                        durum, cls = "KISMİ · GECİKMİŞ", "b-late"
                        late_cnt += 1
                    else:
                        durum, cls = "KISMİ ÖDENDİ", "b-part"
                else:
                    if overdue:
                        durum, cls = "GECİKMİŞ", "b-late"
                        late_cnt += 1
                    else:
                        durum, cls = "BEKLİYOR", "b-wait"
                rec = dict(item, ad=item["ad"] or e["ad"], odenen=odn, kalan=kal,
                           durum=durum, cls=cls, overdue=overdue)
                plan.append(rec)
                res["taksit_by_row"][item["rn"]] = rec
                tot_t += tut
                tot_o += odn
                tot_k += kal
            e["taksit_plan"] = plan
            e["taksit_ozet"] = {
                "adet": len(plan),
                "odenen_adet": paid_cnt,
                "geciken": late_cnt,
                "toplam": tot_t,
                "odenen": tot_o,
                "kalan": tot_k,
                "onceki": baseline,
            }
    res["kalan"] = res["borc"] - res["iptal"] - res["odeme"]
    return res


def dosya_kisiler(tb, sn):
    """Bir kaçak inşaat dosyasının kişileri; her biri için net borç (borç - iptal) ve borç/ödeme/iptal özeti."""
    g = sheets.people_groups()
    by = summary()["by"]
    out = []
    for _r, a, sc, tc, vg in g.get((sheets.src_key(tb["title"]), str(sn).strip()), []):
        e = by.get(skey(sc)) if sc else None
        net = max(e["borc"] - e["iptal"], D0) if e else D0
        out.append({"ad": a, "sicil": sc, "tc": tc, "vergi": vg, "e": e, "net": net,
                    "ok": bool(sc and e and net > 0)})
    return out


def prepare(tb, values, row=None):
    """Kayıttan önce: sicil zorunlu, tek sicil, tutar geçerli; ad boşsa sicilden doldur.
    İPTALLER'de iptal tutarı sicilin güncel net borcunu aşamaz."""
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
    if fold(tb["title"].strip()) == IPTAL:
        e = summary()["by"].get(skey(s))
        if not e or e["borc"] <= 0:
            return values, "Bu sicilin BORÇLAR'da borcu yok; iptal edilecek borç bulunamadı."
        mevcut = sum((sheets.to_dec(v[c["tutar"]]) or D0 for rn, v in e["iptaller"] if rn == row), D0)
        limit = e["borc"] - (e["iptal"] - mevcut)
        if d > limit:
            return values, f"İptal tutarı sicilin iptal edilebilir borcunu aşıyor (en fazla {tl(limit)} ₺)."
        tur_j = sheets.col_find(tb["header"], "iptal", "turu")
        if tur_j is not None and fold(values[tur_j]).strip().startswith("tam") and d != limit:
            return values, (f"Tam iptalde tutar sicilin güncel borcuna ({tl(limit)} ₺) eşit olmalı. "
                            "Kısmi iptal seç ya da dosyanın İptal sayfasını kullan.")
    pi = people_index().get(skey(s), {})
    if "ad" in c and not values[c["ad"]].strip():
        names = pi.get("names", [])
        if names:
            values[c["ad"]] = " / ".join(names[:3])
    if "tc" in c and not values[c["tc"]].strip() and pi.get("tc"):
        values[c["tc"]] = ", ".join(pi["tc"])
    if "vergi" in c and not values[c["vergi"]].strip() and pi.get("vergi"):
        values[c["vergi"]] = ", ".join(pi["vergi"])
    return values, None


def prefill(tb, values, args, today):
    c = _cols(tb["header"])
    if "sicil" in c and args.get("sicil"):
        values[c["sicil"]] = args.get("sicil")
    if "ad" in c and args.get("ad"):
        values[c["ad"]] = args.get("ad")
    if "tarih" in c and not values[c["tarih"]]:
        values[c["tarih"]] = today
    if "tutar" in c and args.get("tutar") and not values[c["tutar"]]:
        values[c["tutar"]] = args.get("tutar")
    if args.get("aciklama"):
        j = sheets.col_find(tb["header"], "aciklama")
        if j is not None and not values[j]:
            values[j] = args.get("aciklama")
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
        sf = sheets.src_key(tb["title"])
        rows = []
        for rn, vals, _f in tb["rows"]:
            main = "sicil" in c and key in [skey(x) for x in split_sicil(vals[c["sicil"]])]
            sn = vals[0].strip()
            if main or (sn and (sf, sn) in ek):
                rows.append((rn, vals))
        if rows:
            out.append({"tb": tb, "rows": rows})
    return out


TAHSIL = "TAHSİL"
IPTAL_DURUM = "İPTAL"


def compute_updates():
    """Kaçak inşaat satırlarında değişmesi gereken hücreler: [(sayfa_no, satır, sütun, yeni_değer)].
    Yalnızca borcu sistemde (BORÇLAR) olan dosyalar:
      CEZA TUTARI   = dosya toplamı = kişilerin (borç - iptal) toplamı (ödemeyle düşmez);
      ÖDEME DURUMU  = tamamen iptal -> İPTAL; kalan <= 0 -> TAHSİL; aksi halde boş
                      (yalnızca boş / TAHSİL / İPTAL ise; elle yazılmış başka durumlara dokunulmaz)."""
    by = summary()["by"]
    g = sheets.people_groups()
    out = []
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        if not sheets.is_linked(tb["title"]):
            continue
        c = _cols(tb["header"])
        cz, od = c.get("ceza"), c.get("odeme_durum")
        if cz is None and od is None:
            continue
        sf = sheets.src_key(tb["title"])
        for rn, vals, _f in tb["rows"]:
            ps = g.get((sf, vals[0].strip()), [])
            ents = [by[k] for k in {skey(p[2]) for p in ps if p[2]} if k in by]
            borc = sum((e["borc"] for e in ents), D0)
            iptal = sum((e["iptal"] for e in ents), D0)
            if borc <= 0 and iptal <= 0:
                continue
            net = max(borc - iptal, D0)
            if cz is not None:
                cur = sheets.to_dec(vals[cz])
                if cur is None or cur != net:
                    out.append((i, rn, cz, float(net) if net % 1 else int(net)))
            if od is not None:
                # bir kişinin fazla ödemesi başkasının kalan borcunu kapatmaz: yalnızca pozitif kalanlar toplanır
                kalan = sum((max(e["kalan"], D0) for e in ents), D0)
                cf = fold(vals[od].strip())
                if iptal > 0 and net <= 0:
                    want = IPTAL_DURUM
                elif kalan <= 0:
                    want = TAHSIL
                else:
                    want = ""
                if cf in ("", "tahsil", "iptal") and fold(want) != cf:
                    out.append((i, rn, od, want))
    out += _tc_backfill()
    return out


def _tc_backfill():
    """BORÇLAR / ÖDEMELER / İPTALLER'de TC ve vergi no hücresi boşsa sicilden doldurur."""
    pidx = people_index()
    out = []
    for i, _t in enumerate(sheets.titles()):
        tb = sheets.get_table(i)
        if not is_finance(tb["title"]):
            continue
        c = _cols(tb["header"])
        if "sicil" not in c or ("tc" not in c and "vergi" not in c):
            continue
        for rn, vals, _f in tb["rows"]:
            pi = pidx.get(skey(vals[c["sicil"]]))
            if not pi:
                continue
            for key in ("tc", "vergi"):
                if key in c and not vals[c[key]].strip() and pi.get(key):
                    v = ", ".join(pi[key])
                    out.append((i, rn, c[key], "'" + v if v.isdigit() else v))
    return out


def dosya_kayitlari(tb, sn):
    """Dosyadaki kişilerin sicilleri üzerinden BORÇLAR / ÖDEMELER / İPTALLER satırları (sayfa sırasıyla)."""
    fin = summary()
    by = fin["by"]
    keys = {skey(p["sicil"]) for p in dosya_kisiler(tb, sn) if p["sicil"]}
    out = {"borc": [], "odeme": [], "iptal": []}
    for k in keys:
        e = by.get(k)
        if e:
            out["borc"] += e["borclar"]
            out["odeme"] += e["odemeler"]
            out["iptal"] += e["iptaller"]
    for v in out.values():
        v.sort(key=lambda r: r[0])
    return out, fin
