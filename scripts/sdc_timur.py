"""
SDC Timur & SDC Barat — pipeline data untuk view SDC di dashboard NDC & RDC.
Kedua wilayah memakai rumus yang sama; bedanya hanya sumber & format sheet (lihat TIMUR / BARAT di bawah).

Sumber : Google Sheet "NEW TARIKAN DATA SDC TIMUR" (tab per site, "Backup < October", "SOKEN SDC")
         + Master Asset roster (hasil fetch_master_asset di build_dashboard.py).
Output : data_SDC_TIMUR.json / data_SDC_BARAT.json — agregat harian per site + status harian per nopol.
         Sengaja TIDAK memuat nama / NIP / no. telepon karena halaman ini publik.

Aturan (disepakati Des 2026):
- Hari operasional 7 hari: Minggu dihitung untuk Ritase, Avl, Utl, demand.
- Ritase = LC unik / nopol-hari aktif, armada internal (roster Master Asset) saja.
- Utl    = unit jalan / unit available. Avl = (asset - NA) / asset.
  NA = idle >= LONG_IDLE hari berturut-turut (aturan sama dgn pilot NOPOL_PAIRED_LC), basis LC.
- MPP    = orang-hari yg muncul di LC / (roster SOKEN x hari Senin-Sabtu), basis LC, bukan aktual/kehadiran.
- Loading H-1: Plan Delivery = H-0. Hanya LC dgn req stuffing (TANGGALMUAT) tepat H-1 yg dihitung; req H-0 dikeluarkan.
  Tercapai bila tanggal Check In <= H-1. Check In kosong = tidak tercapai. Dibandingkan per TANGGAL, bukan jam.
- OLF    = sum CBM / sum kapasitas, trip store armada internal. CBM per LC dibatasi maks = kapasitas armada; yg > ODD_CBM x kapasitas dicatat (salah input).
- Barat: jenis kiriman dari huruf LC (C/L customer, D/T store, H hub) + tujuan hub Ketapang (J784). Luar Kota = 1 hari.
- Barat: Loading H-1 & On Time tidak dihitung utk site-bulan yg kolom Check In-nya hampir kosong (< CIN_MIN terisi).
- Avl & Driver Utilization (mulai Okt 2026) dari Google Sheet "Reporting Transport Barat & Timur", baris JENIS DELIVERY = H-1 (realisasi):
  Avl = AVB ARMADA / ASET ARMADA. Driver Utl = KEHADIRAN MP ACTUAL / PLAN KEHADIRAN (sama dgn NDC/RDC). Tidak di-cap 100%.
  Rumus basis LC di atas hanya dipakai kalau periode / sheet reporting-nya tidak ada.
- Type "Internal HP" (HP = hanya proses) bukan trip: LC-nya tidak dihitung sama sekali (trip, DO, OLF, SLA).
- Timur: tab site (dari "Master (Site ) SDC") sejak 30-31 Des 2026 hanya berisi Internal. LC External Okt dst. diambil dari
  tab "DUPLIKATE" (EXTERNAL_TAB) untuk bulan yg ada di tab site; LC yg sudah ada di tab site tidak ditimpa.
- LC dobel di sheet di-dedupe per (site, LC). Data ditampilkan s/d H-1.
"""
import datetime, json, os, re
from collections import defaultdict

SDC_SPREADSHEET_ID = "16I9vZ1JXH2tcP095xEcWjxdfMZnoiTFJk_7cxsAWRmM"
BACKUP_TAB = "Backup < October"
SOKEN_TAB  = "SOKEN SDC"
EXTERNAL_TAB = "DUPLIKATE"
DATA_START = datetime.date(2026, 5, 1)
MPP_START  = datetime.date(2026, 10, 1)   # roster SOKEN = snapshot terkini, tdk berlaku mundur jauh
LONG_IDLE  = 5
ODD_CBM    = 3
EPOCH = datetime.date(1899, 12, 30)

# key, nama tab, kode WMS, kata kunci di Alokasi Site Master Asset
SITES = [
    ("MANADO",  "Manado",  "WMWHSE12", "MANADO"),
    ("PALU",    "Palu",    "WMWHSE32", "PALU"),
    ("KENDARI", "Kendari", "WMWHSE26", "KENDARI"),
    ("AMBON",   "Maluku",  "WMWHSE6",  "AMBON"),
    ("TERNATE", "Ternate", "WMWHSE30", "TERNATE"),
    ("ABEPURA", "Abepura", "WMWHSE28", "ABEPURA"),
    ("SORONG",  "Sorong",  "WMWHSE31", "SORONG"),
    ("LOMBOK",  "Lombok",  "WMWHSE34", "LOMBOK"),
    ("KUPANG",  "Kupang",  "WMWHSE35", "KUPANG"),
]
CODE2SITE = {c: k for k, _, c, _ in SITES}

# NIP di LC yg beda penulisan dgn SOKEN (ID beda, atau kolom ID diisi nama panggilan)
ID_ALIAS = {
    "AMBON":  {"M0054": "E05254"},
    "KUPANG": {"GILANG": "E02371"},
    "LOMBOK": {"REZA": "E06187", "ROMZI": "E05721", "MADE": "E05720", "ADI": "146129", "ADI NUGRAHA": "146129"},
}

_MON = {m: i for i, ms in enumerate(
    ["jan", "feb peb", "mar", "apr", "may mei", "jun", "jul", "aug agu agt", "sep", "oct okt", "nov", "dec des"], 1)
    for m in ms.split()}


def parse_date(v):
    if v is None or v == "": return None
    if isinstance(v, (int, float)):
        return EPOCH + datetime.timedelta(days=int(v)) if 40000 < v < 60000 else None
    s = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m: y, mo, d = map(int, m.groups())
    else:
        m = re.match(r"^(\d{1,2})[-/ ]([A-Za-z]{3})[A-Za-z]*[-/ ](\d{4})", s)
        if not m or m.group(2).lower() not in _MON: return None
        d, mo, y = int(m.group(1)), _MON[m.group(2).lower()], int(m.group(3))
    try: return datetime.date(y, mo, d)
    except ValueError: return None


def parse_stamp(v):
    """Tanggal dari kolom jam (TANGGALMUAT / Check In). Teks di sheet berformat 'YYYY-MM-DD hh:mm' atau US 'M/D/YYYY hh:mm'."""
    d = parse_date(v)
    if d: return d
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4}|\d{2})\b", txt(v))
    if not m: return None
    y = int(m.group(3)); y += 2000 if y < 100 else 0
    try: return datetime.date(y, int(m.group(1)), int(m.group(2)))
    except ValueError: return None


def num(v):
    if v is None or v == "": return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip().replace("Rp", "").replace(",", "")
    try: return float(s)
    except ValueError: return None


def txt(v):
    if v is None: return ""
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return str(v).strip()


def norm_nopol(v): return re.sub(r"[^A-Z0-9]", "", txt(v).upper())


def is_process_only(v):
    """Type 'Internal HP' / 'Internal Hp' = hanya proses di sistem, tidak ada pengiriman."""
    return "HP" in txt(v).upper().split()


def delivery_type(carrier):
    c = txt(carrier).upper()
    if "CUST" in c: return "customer"
    if "STORE" in c or "STRORE" in c: return "store"
    return "other"


COLS = {"lc": "LC", "site": "site", "carrier": "CARRIERID", "nopol": "NOPOL", "status": "Status LC", "type": "Type",
        "dp": "Stop", "cbm": "CBM", "cap": "CBM ARMADA", "do": "TOTAL DO", "drv": "DriverId", "drvn": "DriverName",
        "crw": "Crew1Id", "crwn": "Crew1Name", "date": "PLANDELIVERYDATE", "sla": "SLA Check In", "ujp": "UJP",
        "muat": "TANGGALMUAT", "cin": "Check In"}
COLS_OPT = {"ship": "Reqshipto1", "jalur": "Jalur", "line": "SHIPPINGLINE"}


def read_tab(values, lc_first=False):
    """values = [header, *rows] -> list of dict (kolom dicari by nama header persis).
    lc_first: nomor LC ada di kolom pertama walau header-nya TRANSNO / TANGGAL (sheet Barat)."""
    if not values: return []
    head = [txt(h).upper() for h in values[0]]
    if lc_first: head[0] = "LC"
    missing = [h for h in COLS.values() if h.upper() not in head]
    if missing: raise RuntimeError(f"kolom tidak ketemu: {missing}")
    ix = {k: head.index(h.upper()) for k, h in COLS.items()}
    ix.update({k: head.index(h.upper()) for k, h in COLS_OPT.items() if h.upper() in head})
    out = []
    for r in values[1:]:
        g = lambda k: r[ix[k]] if ix[k] < len(r) else ""
        lc = txt(g("lc")).upper()
        d = parse_date(g("date"))
        if not re.match(r"^\d{6}", lc) or not d: continue
        out.append({**{k: g(k) for k in ix}, "lc": lc, "date": d})
    return out


HUB_CODE = {"H056": "Balikpapan", "H059": "Palangkaraya", "J753": "Singkawang", "J784": "Ketapang"}


def hub_dest(r):
    """Tujuan hub sebuah LC, atau None kalau bukan kiriman hub."""
    code = txt(r.get("ship")).upper()
    if r["lc"][6:7] != "H" and code != "J784": return None
    if code in HUB_CODE: return HUB_CODE[code]
    t = (txt(r.get("jalur")) + " " + txt(r.get("line"))).upper()
    return next((n for n in HUB_CODE.values() if n.upper() in t), "Lainnya")


def barat_type(r):
    if hub_dest(r): return "hub"
    return {"C": "customer", "L": "customer", "D": "store", "T": "store"}.get(r["lc"][6:7], "other")


TIMUR = {"sites": SITES, "start": DATA_START, "mpp_start": MPP_START, "type": lambda r: delivery_type(r["carrier"]),
         "backup": BACKUP_TAB, "external": EXTERNAL_TAB, "by_code": False, "lc_first": False, "cin_min": 0, "min_run": 1, "alok": None}

BARAT_SPREADSHEET_ID = "1ROYvCgg55dxg4UYz3a3Y_AUIGy0lHQaZuthwwQLjSM4"
CIN_MIN = 0.2
BARAT = {
    "sites": [("BANJARMASIN", "BANJARMASIN", "WMWHSE7", ""), ("SAMARINDA", "SAMARINDA", "WMWHSE9", ""),
              ("PONTIANAK", "PONTIANAK", "WMWHSE15", ""), ("BATAM", "BATAM", "WMWHSE8", ""),
              ("NAGOYA", "NAGOYA", "WMWHSE13", ""), ("TARAKAN", "TARAKAN", "WMWHSE29", ""),
              ("PANGKALPINANG", "PANGKAL PINANG", "WMWHSE27", "")],
    "start": datetime.date(2026, 10, 1), "mpp_start": datetime.date(2026, 12, 1), "type": barat_type,   # list MPP = posisi Des 2026
    "backup": None, "by_code": True,     # sebagian LC Banjarmasin/Batam tertempel di dua tab -> site ikut kode WMS
    "lc_first": True, "cin_min": CIN_MIN,
    "min_run": 5,                        # unit di luar roster dianggap aset site kalau jalan >= 5 hari di bulan itu
    # Alokasi Site di Master Asset: armada Nagoya = AHI/FBI BATAM
    "alok": {"BANJARMASIN": ("SDC HCI BANJARMASIN", "SDC AHI BANJARMASIN", "SDC FBI BANJAR"), "SAMARINDA": ("SDC HCI SAMARINDA", "SDC AHI SAMARINDA", "SDC FBI SAMARINDA"),
             "PONTIANAK": ("SDC HCI PONTIANAK", "SDC AHI PONTIANAK", "SDC FBI PONTIANAK"), "BATAM": ("SDC HCI BATAM",),
             "NAGOYA": ("SDC AHI BATAM", "SDC FBI BATAM"), "TARAKAN": ("SDC HCI TARAKAN", "SDC AHI TARAKAN"),
             "PANGKALPINANG": ("SDC HCI PANGKAL", "SDC AHI PANGKAL", "SDC FBI PANGKAL")},
}


def read_soken(values):
    """Tab SOKEN: blok per site ditandai 'SDC <NAMA>' di kolom D; NIP di D, job desk di F."""
    roster, cur = defaultdict(list), None
    for r in values:
        c = [txt(x) for x in r] + [""] * 8
        nip = c[3].upper()
        if nip.startswith("SDC "):
            name = nip[4:].strip(); cur = next((k for k, *_ in SITES if k == name or name == "MALUKU" and k == "AMBON"), None)
        elif cur and nip and nip != "NIP" and "DRIVER" in c[5].upper():
            nip = ID_ALIAS.get(cur, {}).get(nip, nip)
            if nip not in roster[cur]: roster[cur].append(nip)
    return dict(roster)


def name_key(v):
    """Nama tanpa gelar & tanda baca, urutan kata diabaikan ('SIRAIT RIZAL' = 'RIZAL SIRAIT')."""
    return " ".join(sorted(re.sub(r"[^A-Z ]", " ", txt(v).upper().split(",")[0]).split()))


def read_soken_barat(values):
    """List MPP Barat (header SITE, NIK, NAMA, JOB TITLE, KETERANGAN; urutan kolom bebas kalau ada header).
    Baris selain 'SDC <site>' (mis. RDC Tamora) dan yg KETERANGAN-nya RESIGN dilewati. -> {site: {NIK: nama}}"""
    keys, out, ix = {k for k, *_ in BARAT["sites"]}, defaultdict(dict), None
    for r in values:
        c = [txt(x).upper() for x in r]
        if "NIK" in c and "SITE" in c: ix = {h: i for i, h in enumerate(c) if h}; continue
        if not ix:                               # tanpa header: urutan SITE, NIK, NAMA, JOB TITLE, BU, KETERANGAN
            j = next((i for i, x in enumerate(c) if re.search(r"\bSDC\s", x)), None)
            if j is None or len(c) < j + 4 or "DRIVER" not in c[j + 3]: continue
            ix = {h: j + i for i, h in enumerate(("SITE", "NIK", "NAMA", "JOB TITLE", "BU", "KETERANGAN"))}
        g = lambda h: c[ix[h]] if h in ix and ix[h] < len(c) else ""
        m = re.search(r"\bSDC\s+(.+)$", g("SITE")); key = m.group(1).replace(" ", "") if m else None
        if key in keys and g("NIK") and "DRIVER" in g("JOB TITLE") and "RESIGN" not in g("KETERANGAN"):
            out[key][g("NIK")] = g("NAMA")
    return dict(out)


BARAT["soken"] = read_soken_barat


def soken_matcher(people):
    """Cari NIK roster dari ID + nama di LC: NIK sama -> nama sama -> nama panggilan (hanya kalau cocok ke 1 orang)."""
    full, word = defaultdict(set), defaultdict(set)
    for nik, nm in people.items():
        full[name_key(nm)].add(nik)
        for w in name_key(nm).split(): word[w].add(nik)
    one = lambda x: next(iter(x)) if len(x) == 1 else None
    def find(i, nm):
        i = txt(i).upper()
        if i in people: return i
        hit = one(full.get(name_key(nm), ())) if name_key(nm) else None
        if hit: return hit
        nick = name_key(i or nm)
        return one(full.get(nick, ())) or one(word.get(nick, ())) if nick and not re.search(r"\d{4}", i) else None
    return find


def _month_iter(a, b):
    y, m = a.year, a.month
    while (y, m) <= (b.year, b.month):
        yield f"{y:04d}-{m:02d}"
        m += 1
        if m > 12: y, m = y + 1, 1


def build_payload(tabs, soken_values, master_months, master_windows, today, timestamp, cfg=TIMUR):
    """tabs = {nama_tab: values}. today = tanggal WIB (data dipotong s/d H-1)."""
    end = today - datetime.timedelta(days=1)
    SITES, DATA_START, MPP_START = cfg["sites"], cfg["start"], cfg["mpp_start"]
    CODE2SITE = {c: k for k, _, c, _ in SITES}

    def is_site(alok, key, kw):
        a = alok.upper()
        return a.startswith(cfg["alok"][key]) if cfg["alok"] else a.startswith("SDC") and kw in a

    # 1) Kumpulkan LC. Bulan yg sudah ada di tab site -> backup diabaikan utk bulan itu. Dedupe per LC.
    by_site, dup, status_open = {}, {}, {}
    backup = defaultdict(list)
    for r in read_tab(tabs.get(cfg["backup"]) or []):
        k = CODE2SITE.get(txt(r["site"]).upper())
        if k: backup[k].append(r)
    extra = defaultdict(list)
    for r in read_tab(tabs.get(cfg.get("external")) or []):
        k = CODE2SITE.get(txt(r["site"]).upper())
        if k and txt(r["type"]).upper().startswith("EXT"): extra[k].append(r)
    live_by = {k: read_tab(tabs.get(t) or [], cfg["lc_first"]) for k, t, _, _ in SITES}
    if cfg["by_code"]:
        pool = defaultdict(list)
        for home in (False, True):               # salinan di tab site sendiri menang (dibaca terakhir)
            for k, rows in live_by.items():
                for r in rows:
                    own = CODE2SITE.get(txt(r["site"]).upper(), k)
                    if (own == k) == home: pool[own].append(r)
        live_by = pool
    for key, tab, _, _ in SITES:
        live = live_by[key]
        live_months = {r["date"].strftime("%Y-%m") for r in live}
        rows = [r for r in backup[key] if r["date"].strftime("%Y-%m") not in live_months] + live
        have = {r["lc"] for r in live}
        rows += [r for r in extra[key] if r["lc"] not in have and r["date"].strftime("%Y-%m") in live_months]
        rows = [r for r in rows if DATA_START <= r["date"] <= end and not is_process_only(r["type"])]
        uniq = {}
        for r in rows: uniq[r["lc"]] = r          # baris terakhir menang
        by_site[key], dup[key] = list(uniq.values()), len(rows) - len(uniq)
        status_open[key] = sum(txt(r["status"]).upper() != "CHECKOUT" for r in uniq.values())
    if cfg.get("external"):
        lm = max((r["date"] for v in live_by.values() for r in v if r["date"] <= end), default=None)
        xm = max((r["date"] for v in extra.values() for r in v if r["date"] <= end), default=None)
        if lm and (xm is None or xm < lm - datetime.timedelta(days=2)):
            print(f"  ! LC External di tab {cfg['external']} baru s/d {xm}, tab site sudah s/d {lm}: trip external kurang")
    if not any(by_site.values()): raise RuntimeError("SDC Timur: tidak ada baris data terbaca")
    all_max = max(r["date"] for v in by_site.values() for r in v)
    dates = [DATA_START + datetime.timedelta(days=i) for i in range((all_max - DATA_START).days + 1)]
    didx = {d: i for i, d in enumerate(dates)}

    # 2) Roster armada per bulan (Master Asset) + backfill unit yg jalan tapi hilang dari roster bulan tsb
    site_meta, fleet, daily, notes = [], [], [], []
    roster = cfg.get("soken", read_soken)(soken_values or [])
    hub = defaultdict(lambda: [0, 0]); odd = []
    ever = defaultdict(dict)
    month_roster = defaultdict(lambda: defaultdict(set))
    for mk, st in master_months.items():
        for alok, types in st.items():
            for key, _, _, kw in SITES:
                if not is_site(alok, key, kw): continue
                for typ, nps in types.items():
                    if typ == "PASSENGER": continue
                    for n in nps:
                        n = norm_nopol(n); ever[key][n] = typ; month_roster[key][mk].add(n)

    def window(key, kw, mk, n):
        for alok, w in (master_windows.get(mk) or {}).items():
            if is_site(alok, key, kw):
                for np_, fromto in w.items():
                    if norm_nopol(np_) == n: return fromto
        return (None, None)

    for si, (key, tab, _, kw) in enumerate(SITES):
        rows = by_site[key]
        if not rows:
            site_meta.append({"key": key, "last": None, "start": None, "roster": len(roster.get(key, []))}); continue
        trips = defaultdict(lambda: defaultdict(int))
        for r in rows: trips[norm_nopol(r["nopol"])][r["date"]] += 1
        last = max(r["date"] for r in rows)
        own_dates = sorted(d for n in ever[key] for d in trips.get(n, {}))
        # mulai hitung armada saat data site sudah rutin (>= 5 hari jalan dlm 7 hari pertama)
        start, sset = None, set(own_dates)
        for d in sorted(sset):
            if sum((d + datetime.timedelta(days=j)) in sset for j in range(7)) >= 5: start = d; break
        start = start or (own_dates[0] if own_dates else last)
        months = list(_month_iter(start, last))
        latest_known = max((m for m in master_months), default=None)
        for n, typ in sorted(ever[key].items()):
            cells, imputed = {}, []
            run = trips.get(n, {})
            first_run = min(run) if run else None
            for mk in months:
                y, m = map(int, mk.split("-"))
                a = max(start, datetime.date(y, m, 1))
                b = min(last, (datetime.date(y + (m == 12), m % 12 + 1, 1) - datetime.timedelta(days=1)))
                inr = n in month_roster[key].get(mk, ())
                if not inr and latest_known and mk > latest_known: inr = n in month_roster[key].get(latest_known, ())
                if inr:
                    wf, wt = window(key, kw, mk, n)
                    if wf: a = max(a, datetime.date.fromisoformat(wf))
                    if wt: b = min(b, datetime.date.fromisoformat(wt))
                elif sum(a <= d <= b for d in run) >= cfg["min_run"]:
                    a = max(a, first_run); imputed.append(mk)
                else: continue
                d = a
                while d <= b: cells[d] = run.get(d, 0); d += datetime.timedelta(days=1)
            if not cells: continue
            # idle panjang -> NA
            ds, streak, na = sorted(cells), [], set()
            for d in ds + [None]:
                if d is not None and cells[d] == 0: streak.append(d); continue
                if len(streak) >= LONG_IDLE: na.update(streak)
                streak = []
            s = ["."] * len(dates)
            for d in ds: s[didx[d]] = "N" if d in na else ("I" if cells[d] == 0 else str(min(cells[d], 9)))
            fleet.append({"s": si, "n": n, "t": typ, "d": "".join(s)})
            if imputed: notes.append({"s": si, "n": n, "m": imputed})

        # 3) Agregat harian
        people = set(roster.get(key, [])); alias = ID_ALIAS.get(key, {})
        find = soken_matcher(roster[key]) if isinstance(roster.get(key), dict) else None
        agg = defaultdict(lambda: defaultdict(float)); who = defaultdict(set)
        # site-bulan dgn Check In hampir kosong: SLA & Loading H-1 tidak dihitung (bukan 0%)
        fill = defaultdict(lambda: [0, 0])
        for r in rows: f = fill[r["date"].strftime("%Y-%m")]; f[0] += 1; f[1] += bool(txt(r["cin"]))
        nocin = {m for m, (n, k) in fill.items() if k < cfg["cin_min"] * n}
        for r in rows:
            a = agg[r["date"]]; td = cfg["type"](r); internal = txt(r["type"]).upper().startswith("INT")
            do = num(r["do"]) or 0
            a["ti" if internal else "te"] += 1
            a["dc" if td == "customer" else "ds" if td == "store" else "do"] += do
            if td == "hub":
                a["ht"] += 1; a["hd"] += do; hub[(si, didx[r["date"]], hub_dest(r))][0] += 1; hub[(si, didx[r["date"]], hub_dest(r))][1] += do
            has_cin = r["date"].strftime("%Y-%m") not in nocin
            sla = txt(r["sla"]).upper() if has_cin else ""
            if sla == "HIT": a["sh"] += 1
            elif sla in ("MIS", "MISS"): a["sm"] += 1
            h1 = r["date"] - datetime.timedelta(days=1)
            if has_cin and parse_stamp(r["muat"]) == h1:
                cin = parse_stamp(r["cin"])
                a["hn"] += 1; a["hk"] += bool(cin and cin <= h1)
            if not internal: continue
            if td == "customer":
                a["ct"] += 1; a["cd"] += do; a["cp"] += num(r["dp"]) or 0
            elif td == "store":
                cbm, cap = num(r["cbm"]), num(r["cap"])
                if cbm is not None and cap:
                    # muatan tidak mungkin melebihi kapasitas -> CBM disamakan dgn kapasitas (maks 100% per LC)
                    if cbm > ODD_CBM * cap: odd.append([si, didx[r["date"]], r["lc"], round(cbm, 2), cap])
                    a["ol"] += min(cbm, cap); a["oc"] += cap; a["on"] += 1; a["ox"] += cbm > cap
            u = num(r["ujp"]) or 0
            if u > 0: a["uj"] += u; a["un"] += 1
            for i, nm in ((r["drv"], r["drvn"]), (r["crw"], r["crwn"])):
                if find: p = find(i, nm)
                else: p = txt(i).upper() or txt(nm).upper(); p = alias.get(p, p)
                if p in people: who[r["date"]].add(p)
        for d, a in sorted(agg.items()):
            if d >= MPP_START: a["mp"] = len(who[d])
            daily.append([si, didx[d]] + [round(a[k], 2) if a[k] % 1 else int(a[k]) for k in DAILY_KEYS])
        site_meta.append({"key": key, "start": start.isoformat(), "last": last.isoformat(),
                          "roster": len(people), "dup": dup[key], "open": status_open[key], "nocin": sorted(nocin)})
    return {"odd": odd, "hub": [[*k, t, round(d)] for k, (t, d) in sorted(hub.items())], "timestamp": timestamp, "date0": DATA_START.isoformat(), "days": len(dates), "mpp_start": MPP_START.isoformat(),
            "long_idle": LONG_IDLE, "sites": site_meta, "keys": DAILY_KEYS, "daily": daily, "fleet": fleet, "imputed": notes}


# ti/te trip internal/external; dc/ds/do DO customer/store/lain; sh/sm SLA hit/miss; ct/cd/cp trip/DO/DP customer internal;
# ol/oc CBM (maks = kapasitas)/kapasitas store internal; on/ox jumlah LC-nya / yg CBM-nya melebihi kapasitas; uj/un total UJP / jumlah LC ber-UJP; mp orang jalan;
# hn/hk LC req stuffing H-1 / yg check in-nya paling lambat H-1; ht/hd trip / DO hub (sudah termasuk di ti+te / do)
DAILY_KEYS = ["ti", "te", "dc", "ds", "do", "sh", "sm", "ct", "cd", "cp", "ol", "oc", "uj", "un", "mp", "hn", "hk", "ht", "hd", "on", "ox"]


REPORT_SPREADSHEET_ID = "16n7OqFzu0TWZaGGt2VdGq5PN24ySTfJzANb1YfFCaYw"
REPORT_ALIAS = {"MALUKU": "AMBON"}            # nama tab -> key site
REPORT_COLS = ["ASET ARMADA", "AVB ARMADA", "UTL ARMADA", "JUMLAH MANPOWER", "PLAN KEHADIRAN", "KEHADIRAN MP ACTUAL"]
ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")


def report_key(title):
    k = re.sub(r"[^A-Z]", "", txt(title).upper()); k = REPORT_ALIAS.get(k, k)
    return k if any(k == s[0] for s in SITES + BARAT["sites"]) else None


def read_report(values):
    """Satu tab site -> {iso: [aset, avb, utl, manpower, plan, aktual]}. Kolom dicari dari nama header (posisi beda antar site).
    Hanya baris H-1 (realisasi) yg aset & avb-nya terisi; tanggal dobel -> baris terakhir menang."""
    if not values: return {}
    head = [txt(h).upper() for h in values[0]]
    miss = [c for c in REPORT_COLS if c not in head]
    if miss: raise RuntimeError(f"kolom reporting tidak ketemu: {miss}")
    ix, out = [head.index(c) for c in REPORT_COLS], {}
    for r in values[1:]:
        d = parse_date(r[0]) if len(r) > 1 and txt(r[1]).upper() == "H-1" else None
        if not d: continue
        v = [num(r[i]) if i < len(r) else None for i in ix]
        if v[0] and v[1] is not None: out[d.isoformat()] = [None if x is None else int(x) if x == int(x) else x for x in v]
    return out


def fetch_report(service):
    names = {}
    for x in service.spreadsheets().get(spreadsheetId=REPORT_SPREADSHEET_ID, fields="sheets.properties.title").execute().get("sheets", []):
        t = x["properties"]["title"]; k = report_key(t)
        if k: names[k] = t
    if not names: raise RuntimeError("tab site tidak ketemu")
    keys = list(names)
    res = service.spreadsheets().values().batchGet(
        spreadsheetId=REPORT_SPREADSHEET_ID, ranges=["'" + names[k].replace("'", "''") + "'!A:AN" for k in keys],
        valueRenderOption="UNFORMATTED_VALUE", dateTimeRenderOption="SERIAL_NUMBER").execute()["valueRanges"]
    return {k: read_report(v.get("values", [])) for k, v in zip(keys, res)}


def attach_report(payload, service, reg, now_wib):
    """Isi payload['rep'] = {asof, live, rows: [[site, hari, aset, avb, utl, manpower, plan, aktual]]}, dipotong s/d H-1.
    Sheet tidak kebaca -> pakai yg paling baru antara hasil build terakhir dan data_SDC_REPORT.json (salinan manual)."""
    date0 = datetime.date.fromisoformat(payload["date0"]); keys = [s["key"] for s in payload["sites"]]
    end = now_wib.date() - datetime.timedelta(days=1)
    def rows_of(data):
        out = []
        for i, k in enumerate(keys):
            for iso, v in sorted((data.get(k) or {}).items()):
                d = datetime.date.fromisoformat(iso)
                if date0 <= d <= end: out.append([i, (d - date0).days] + v)
        return out
    try:
        rows = rows_of(fetch_report(service))
        if not rows: raise RuntimeError("tidak ada baris H-1 yg terisi")
        payload["rep"] = {"asof": now_wib.strftime("%Y-%m-%d %H:%M"), "live": True, "rows": rows}
        print(f"  ✓ Reporting SDC {reg}: {len(rows)} site-hari"); return payload
    except Exception as e:
        print(f"  ✗ Reporting SDC {reg}: {type(e).__name__}: {e}")
    cand = []
    try:
        old = json.load(open(os.path.join(ROOT, f"data_SDC_{reg}.json"), encoding="utf-8"))
        if old.get("rep") and old["date0"] == payload["date0"] and [s["key"] for s in old["sites"]] == keys: cand.append(old["rep"])
    except Exception: pass
    try:
        seed = json.load(open(os.path.join(ROOT, "data_SDC_REPORT.json"), encoding="utf-8"))
        cand.append({"asof": seed["asof"], "rows": rows_of(seed["sites"])})
    except Exception: pass
    if cand:
        payload["rep"] = {**max(cand, key=lambda c: c["asof"]), "live": False}
        print(f"    pakai salinan per {payload['rep']['asof']}: {len(payload['rep']['rows'])} site-hari")
    return payload


def fetch_payload(service, master_months, master_windows, now_wib, timestamp):
    names = [t for _, t, _, _ in SITES] + [BACKUP_TAB]
    # tab External boleh tidak ada (nama diganti / dihapus): build tetap jalan, cuma tanpa External
    titles = [x["properties"]["title"] for x in service.spreadsheets().get(
        spreadsheetId=SDC_SPREADSHEET_ID, fields="sheets.properties.title").execute().get("sheets", [])]
    if EXTERNAL_TAB in titles: names.append(EXTERNAL_TAB)
    res = service.spreadsheets().values().batchGet(
        spreadsheetId=SDC_SPREADSHEET_ID, ranges=[f"'{n}'!A:BP" for n in names] + [f"'{SOKEN_TAB}'!A:H"],
        valueRenderOption="UNFORMATTED_VALUE", dateTimeRenderOption="SERIAL_NUMBER").execute()["valueRanges"]
    tabs = {n: v.get("values", []) for n, v in zip(names, res)}
    return attach_report(build_payload(tabs, res[-1].get("values", []), master_months, master_windows, now_wib.date(), timestamp), service, "TIMUR", now_wib)


def fetch_barat(service, master_months, master_windows, now_wib, timestamp):
    names = [t for _, t, _, _ in BARAT["sites"]]
    res = service.spreadsheets().values().batchGet(
        spreadsheetId=BARAT_SPREADSHEET_ID, ranges=[f"'{n}'!A:BR" for n in names],
        valueRenderOption="UNFORMATTED_VALUE", dateTimeRenderOption="SERIAL_NUMBER").execute()["valueRanges"]
    tabs = {n: v.get("values", []) for n, v in zip(names, res)}
    # List MPP dibaca dari tab yg namanya mengandung "SOKEN" di sheet Barat (nama & NIK tidak ditaruh di repo).
    soken = []
    try:
        meta = service.spreadsheets().get(spreadsheetId=BARAT_SPREADSHEET_ID, fields="sheets.properties.title").execute()
        titles = [x["properties"]["title"] for x in meta.get("sheets", [])]
        for t in (x for x in titles if "SOKEN" in x.upper()):
            q = t.replace("'", "''")
            v = service.spreadsheets().values().get(spreadsheetId=BARAT_SPREADSHEET_ID, range=f"'{q}'!A:Z",
                                                    valueRenderOption="UNFORMATTED_VALUE").execute().get("values", [])
            n = {k: len(x) for k, x in read_soken_barat(v).items()}
            print(f"  Soken Barat, tab '{t}': {n or 'tidak ada baris SDC yang terbaca'}")
            if n: soken = v; break
        else: print("  Soken Barat: tidak ada tab SOKEN yang terbaca, MPP dikosongkan")
    except Exception as e:
        print(f"  Soken Barat gagal dibaca, MPP dikosongkan ({type(e).__name__})")
    return attach_report(build_payload(tabs, soken, master_months, master_windows, now_wib.date(), timestamp, BARAT), service, "BARAT", now_wib)
