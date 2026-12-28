"""
SDC Timur — pipeline data untuk view "SDC Timur" di dashboard NDC & RDC.

Sumber : Google Sheet "NEW TARIKAN DATA SDC TIMUR" (tab per site, "Backup < October", "SOKEN SDC")
         + Master Asset roster (hasil fetch_master_asset di build_dashboard.py).
Output : data_SDC_TIMUR.json — agregat harian per site + status harian per nopol.
         Sengaja TIDAK memuat nama / NIP / no. telepon karena halaman ini publik.

Aturan (disepakati Des 2026):
- Hari operasional 7 hari: Minggu dihitung untuk Ritase, Avl, Utl, demand.
- Ritase = LC unik / nopol-hari aktif, armada internal (roster Master Asset) saja.
- Utl    = unit jalan / unit available. Avl = (asset - NA) / asset.
  NA = idle >= LONG_IDLE hari berturut-turut (aturan sama dgn pilot NOPOL_PAIRED_LC), basis LC.
- MPP    = orang-hari yg muncul di LC / (roster SOKEN x hari Senin-Sabtu), basis LC, bukan aktual/kehadiran.
- Loading H-1: Plan Delivery = H-0. Hanya LC dgn req stuffing (TANGGALMUAT) tepat H-1 yg dihitung; req H-0 dikeluarkan.
  Tercapai bila tanggal Check In <= H-1. Check In kosong = tidak tercapai. Dibandingkan per TANGGAL, bukan jam.
- OLF    = sum CBM / sum kapasitas, trip store armada internal.
- LC dobel di sheet di-dedupe per (site, LC). Data ditampilkan s/d H-1.
"""
import datetime, re
from collections import defaultdict

SDC_SPREADSHEET_ID = "16I9vZ1JXH2tcP095xEcWjxdfMZnoiTFJk_7cxsAWRmM"
BACKUP_TAB = "Backup < October"
SOKEN_TAB  = "SOKEN SDC"
DATA_START = datetime.date(2026, 5, 1)
MPP_START  = datetime.date(2026, 10, 1)   # roster SOKEN = snapshot terkini, tdk berlaku mundur jauh
LONG_IDLE  = 5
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
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})", txt(v))
    if not m: return None
    try: return datetime.date(int(m.group(3)), int(m.group(1)), int(m.group(2)))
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


def delivery_type(carrier):
    c = txt(carrier).upper()
    if "CUST" in c: return "customer"
    if "STORE" in c or "STRORE" in c: return "store"
    return "other"


COLS = {"lc": "LC", "site": "site", "carrier": "CARRIERID", "nopol": "NOPOL", "status": "Status LC", "type": "Type",
        "dp": "Stop", "cbm": "CBM", "cap": "CBM ARMADA", "do": "TOTAL DO", "drv": "DriverId", "drvn": "DriverName",
        "crw": "Crew1Id", "crwn": "Crew1Name", "date": "PLANDELIVERYDATE", "sla": "SLA Check In", "ujp": "UJP",
        "muat": "TANGGALMUAT", "cin": "Check In"}


def read_tab(values):
    """values = [header, *rows] -> list of dict (kolom dicari by nama header persis)."""
    if not values: return []
    head = [txt(h).upper() for h in values[0]]
    missing = [h for h in COLS.values() if h.upper() not in head]
    if missing: raise RuntimeError(f"kolom tidak ketemu: {missing}")
    ix = {k: head.index(h.upper()) for k, h in COLS.items()}
    out = []
    for r in values[1:]:
        g = lambda k: r[ix[k]] if ix[k] < len(r) else ""
        lc = txt(g("lc")).upper()
        d = parse_date(g("date"))
        if not re.match(r"^\d{6}", lc) or not d: continue
        out.append({**{k: g(k) for k in COLS}, "lc": lc, "date": d})
    return out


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


def _month_iter(a, b):
    y, m = a.year, a.month
    while (y, m) <= (b.year, b.month):
        yield f"{y:04d}-{m:02d}"
        m += 1
        if m > 12: y, m = y + 1, 1


def build_payload(tabs, soken_values, master_months, master_windows, today, timestamp):
    """tabs = {nama_tab: values}. today = tanggal WIB (data dipotong s/d H-1)."""
    end = today - datetime.timedelta(days=1)

    # 1) Kumpulkan LC. Bulan yg sudah ada di tab site -> backup diabaikan utk bulan itu. Dedupe per LC.
    by_site, dup, status_open = {}, {}, {}
    backup = defaultdict(list)
    for r in read_tab(tabs.get(BACKUP_TAB) or []):
        k = CODE2SITE.get(txt(r["site"]).upper())
        if k: backup[k].append(r)
    for key, tab, _, _ in SITES:
        live = read_tab(tabs.get(tab) or [])
        live_months = {r["date"].strftime("%Y-%m") for r in live}
        rows = [r for r in backup[key] if r["date"].strftime("%Y-%m") not in live_months] + live
        rows = [r for r in rows if DATA_START <= r["date"] <= end]
        uniq = {}
        for r in rows: uniq[r["lc"]] = r          # baris terakhir menang
        by_site[key], dup[key] = list(uniq.values()), len(rows) - len(uniq)
        status_open[key] = sum(txt(r["status"]).upper() != "CHECKOUT" for r in uniq.values())
    if not any(by_site.values()): raise RuntimeError("SDC Timur: tidak ada baris data terbaca")
    all_max = max(r["date"] for v in by_site.values() for r in v)
    dates = [DATA_START + datetime.timedelta(days=i) for i in range((all_max - DATA_START).days + 1)]
    didx = {d: i for i, d in enumerate(dates)}

    # 2) Roster armada per bulan (Master Asset) + backfill unit yg jalan tapi hilang dari roster bulan tsb
    site_meta, fleet, daily, notes = [], [], [], []
    roster = read_soken(soken_values or [])
    ever = defaultdict(dict)
    month_roster = defaultdict(lambda: defaultdict(set))
    for mk, st in master_months.items():
        for alok, types in st.items():
            if not alok.upper().startswith("SDC"): continue
            for key, _, _, kw in SITES:
                if kw not in alok.upper(): continue
                for typ, nps in types.items():
                    if typ == "PASSENGER": continue
                    for n in nps:
                        n = norm_nopol(n); ever[key][n] = typ; month_roster[key][mk].add(n)

    def window(key, kw, mk, n):
        for alok, w in (master_windows.get(mk) or {}).items():
            if alok.upper().startswith("SDC") and kw in alok.upper():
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
                elif any(a <= d <= b for d in run):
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
        agg = defaultdict(lambda: defaultdict(float)); who = defaultdict(set)
        for r in rows:
            a = agg[r["date"]]; td = delivery_type(r["carrier"]); internal = txt(r["type"]).upper().startswith("INT")
            do = num(r["do"]) or 0
            a["ti" if internal else "te"] += 1
            a["dc" if td == "customer" else "ds" if td == "store" else "do"] += do
            sla = txt(r["sla"]).upper()
            if sla == "HIT": a["sh"] += 1
            elif sla in ("MIS", "MISS"): a["sm"] += 1
            h1 = r["date"] - datetime.timedelta(days=1)
            if parse_stamp(r["muat"]) == h1:
                cin = parse_stamp(r["cin"])
                a["hn"] += 1; a["hk"] += bool(cin and cin <= h1)
            if not internal: continue
            if td == "customer":
                a["ct"] += 1; a["cd"] += do; a["cp"] += num(r["dp"]) or 0
            elif td == "store":
                cbm, cap = num(r["cbm"]), num(r["cap"])
                if cbm is not None and cap: a["ol"] += cbm; a["oc"] += cap
            u = num(r["ujp"]) or 0
            if u > 0: a["uj"] += u; a["un"] += 1
            for i, nm in ((r["drv"], r["drvn"]), (r["crw"], r["crwn"])):
                p = txt(i).upper() or txt(nm).upper(); p = alias.get(p, p)
                if p in people: who[r["date"]].add(p)
        for d, a in sorted(agg.items()):
            if d >= MPP_START: a["mp"] = len(who[d])
            daily.append([si, didx[d]] + [round(a[k], 2) if a[k] % 1 else int(a[k]) for k in DAILY_KEYS])
        site_meta.append({"key": key, "start": start.isoformat(), "last": last.isoformat(),
                          "roster": len(people), "dup": dup[key], "open": status_open[key]})
    return {"timestamp": timestamp, "date0": DATA_START.isoformat(), "days": len(dates), "mpp_start": MPP_START.isoformat(),
            "long_idle": LONG_IDLE, "sites": site_meta, "keys": DAILY_KEYS, "daily": daily, "fleet": fleet, "imputed": notes}


# ti/te trip internal/external; dc/ds/do DO customer/store/lain; sh/sm SLA hit/miss; ct/cd/cp trip/DO/DP customer internal;
# ol/oc CBM/kapasitas store internal; uj/un total UJP / jumlah LC ber-UJP; mp orang jalan;
# hn/hk LC req stuffing H-1 / yg check in-nya paling lambat H-1
DAILY_KEYS = ["ti", "te", "dc", "ds", "do", "sh", "sm", "ct", "cd", "cp", "ol", "oc", "uj", "un", "mp", "hn", "hk"]


def fetch_payload(service, master_months, master_windows, now_wib, timestamp):
    names = [t for _, t, _, _ in SITES] + [BACKUP_TAB]
    res = service.spreadsheets().values().batchGet(
        spreadsheetId=SDC_SPREADSHEET_ID, ranges=[f"'{n}'!A:BP" for n in names] + [f"'{SOKEN_TAB}'!A:H"],
        valueRenderOption="UNFORMATTED_VALUE", dateTimeRenderOption="SERIAL_NUMBER").execute()["valueRanges"]
    tabs = {n: v.get("values", []) for n, v in zip(names, res)}
    return build_payload(tabs, res[-1].get("values", []), master_months, master_windows, now_wib.date(), timestamp)
