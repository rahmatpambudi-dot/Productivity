#!/usr/bin/env python3
"""
Build NDC & RDC Dashboard
- Fetches all raw rows from Google Sheets API
- Saves slim data.json (only needed columns)
- Saves data_utilisasi.json (utilisasi MPP & Armada)
- Injects timestamp into HTML template
"""

import os, json, datetime, re
from collections import defaultdict
from google.oauth2 import service_account
from googleapiclient.discovery import build as gapi_build

SPREADSHEET_ID = "1wumoDA8SrXmaEXRkI_2lNlvof9JVtsXceeE2qhLtb7A"

# Master Asset roster — new spreadsheet (as of Sep 2026), single long roster table
# (one row per nopol per month) instead of the old one-tab-per-month layout. The old
# spreadsheet ID below is kept only as a comment for history; it stopped being updated
# around July 2026 and is no longer the source.
# OLD_MASTER_ASSET_SPREADSHEET_ID = "1I20iRUWcJplXcefl_-E0li_Af-lV2vBawCaz4_Phm4I"
MASTER_ASSET_SPREADSHEET_ID = "1R30vW1JD94RPjVhmGeyvu2uOmR9xomAfd8SfczzN7qA"
MASTER_ASSET_TAB = "Data Verifikasi dan Tagihan"
GOOGLE_SHEETS_EPOCH = datetime.date(1899, 12, 30)
# { "YYYY-MM": { alokasi_site: { nopol: [from_iso|None, to_iso|None] } } } — filled by fetch_master_asset()
MASTER_ASSET_WINDOWS = {}

# NOPOL-level PIC-tracked utilization pilot ("NOPOL_PAIRED_LC"), one tab per site.
# Add a new { key, tab } pair here when a new site's pilot tab is created.
PILOT_SPREADSHEET_ID = "1creSwU_Fso0OgF5eZBp65oOfV67maGKBYLKeYyhLsO0"
PILOT_SHEETS = [
    { "key": "JABABEKA", "tab": "JABABEKA" },
    { "key": "CIKUPA",   "tab": "CIKUPA"   },
]
PILOT_LC_RE = re.compile(r'^\d{6}[A-Z]\d{2,4}$')
PILOT_NA_KEYWORDS = ["ADA BARANG NON M","ISI BARANG NON M","ADA BONGKARAN NON M","KARDUS","BARANG IT SET BOX",
    "ADA BARANG KASUR","ADA BARANG JURONG","ADA BARANG REAPIR","MEDIX","ASTOR","ASTORE","BONGKARAN",
    "SVC","ARMADA SERVICE","SERVICE","SVB","SERVIS","GANTI BAN","STARTER","STATER","DIBENGKEL","MASUK MR",
    "PHYSICAL CHECK","PINTU RUSAK","KELISTRIKAN","BOX KEROPOS","REPAIR","DELAYSERVICE","GENERAL CLEANING",
    "INS","ASURANSI","DIPINJAM","EX WO","JANGAN DIMUAT","TOLAKAN","GAADA KUNCINYA"]
PILOT_NA_EXACT = {"PLN","RBR"}
# Case-sensitive exact strings confirmed Utilized despite an incidental NA-looking word
# inside them (e.g. a Luar Kota store trip that also mentions "service" as a side note).
PILOT_UTIL_EXPLICIT = {
    "DK- B3 SATELIT CIKUPA / TANGERANG/24,94", "LAMPUNG HCI", "H034 WH HCI HUB CIREBON",
    "H031 WH HCI LAMPUNG",
    "DK B1 ST SELMA KALIBATA on site jam 08.00 (1) & GANDARIA (2) & PONDOK INDAH (3)/Zyllem",
    "AZKO BALI - SEBELUM JALAN SERVICE HINO TERLEBIH DAHULU", "AZKO BALI / PLAN SERVICE",
    "A564 ST AHI INDRAMAYU MALL & A326 ST AHI CIREBON", "ADA MADIX BUAT MIKO MALL DARI TASIK",
    "H050 WH HCI HUB GARUT & J31G ST HCIR INFORMA TASIKMALAYA",
    "Tangerang","Jakarta Selatan","Jakarta Barat","Bogor Kabupaten","Serang","Jakarta Timur","Cilegon",
    "Bogor","Bekasi","Jakarta Pusat","JAKARTA PUSAT","Jakarta Utara",
    "HUB LAMPUNG","HUB CIKUPA","HUB BANDUNG","HUB BOGOR","HUB CIREBON","HUB UTARA",
    "HCI CIREBON","HCI LAMPUNG","JALUR DEKAT","jalur dekat","DO JABABEKA+KEMBANGAN",
    "Zyllem BARANG ASTOR KE PAMERAN PALEM SEMI","Zyllem AYB",
}
# "DK" (Dalam Kota) and "LK" (Luar Kota) are both real-trip prefixes — a cell starting
# with either one is a delivery description, not a status note.
PILOT_UTIL_PREFIXES = ["DK","LK ","FBI-LK","AHI-LK","PLAN LK","ST ","ST.","LANGSIR","RIT","PLAN RIT","CUST RIT","PERBANTUAN","WH "]
PILOT_UTIL_KEYWORDS = ["AZKO","ATARU","CHATIME","GDC ","MOLLY","TGI","NEKA","GUDANG","JALAN","PAMERAN","PROJECT","RACKING"]

def pilot_classify_cell(raw):
    """Returns (status, detail) for one NOPOL_PAIRED_LC cell. status is UTIL/NA/EMPTY.
    Mirrors the classification rules agreed with the PIC team — see chat history for
    the reasoning behind each bucket (ada-muatan/service/dipinjam -> NA and excluded
    from the utilization denominator; LK/DK/ST/hub/store mentions -> UTIL)."""
    parts = [p.strip() for p in re.split(r'[,\n]', raw) if p.strip()]
    if not parts:
        return ('EMPTY', None)
    if all(PILOT_LC_RE.match(p) for p in parts):
        return ('UTIL', ', '.join(parts))
    v = raw.strip()
    u = v.upper()
    if v in PILOT_UTIL_EXPLICIT:
        return ('UTIL', v)
    if u in PILOT_NA_EXACT:
        return ('NA', v)
    for kw in PILOT_NA_KEYWORDS:
        if kw in u:
            return ('NA', v)
    for pre in PILOT_UTIL_PREFIXES:
        if u.startswith(pre):
            return ('UTIL', v)
    for kw in PILOT_UTIL_KEYWORDS:
        if kw in u:
            return ('UTIL', v)
    return ('NA', v)  # unrecognized freestyle text defaults to NA (conservative)

def pilot_site_to_owner(site):
    s = (site or '').upper()
    if 'AHI' in s: return 'AHI'
    if 'HCI' in s: return 'HCI'
    if 'FBI' in s: return 'FBI'
    if 'KLS' in s: return 'KLS'
    return 'OTHER'

def fetch_pilot_data(service, today_iso):
    """Fetches each site's NOPOL_PAIRED_LC tab and returns
    { site_key: {"source":..., "dates":[...], "types": {TYPE: [{nopol,owner,cells},...]}} }.
    Only dates up to today (WIB) are included, so future empty columns never drag
    down the utilization % before that day has actually happened."""
    out = {}
    for ps in PILOT_SHEETS:
        try:
            result = service.spreadsheets().values().get(
                spreadsheetId=PILOT_SPREADSHEET_ID,
                range=f"'{ps['tab']}'!A:ZZ",
                valueRenderOption="FORMATTED_VALUE",
            ).execute()
            rows = result.get("values", [])
        except Exception as e:
            print(f"  ✗ Pilot data {ps['key']}: {e}")
            continue
        if len(rows) < 2:
            continue
        header = rows[0]
        # Locate the fixed columns by name (position varies: Cikupa has an extra
        # leading "KODE NOPOL" column that Jababeka doesn't).
        hdr_up = [str(h).strip().upper() for h in header]
        def col(name):
            for i, hh in enumerate(hdr_up):
                if hh == name: return i
            return -1
        i_nopol = col('NOPOL')
        i_type  = col('TYPE2')
        i_site  = col('SITE NAME')
        if -1 in (i_nopol, i_type, i_site):
            print(f"  ✗ Pilot data {ps['key']}: missing NOPOL/TYPE2/SITE NAME column")
            continue
        date_start = i_site + 1
        date_cols = []  # (row_index, iso_date)
        for i in range(date_start, len(header)):
            h = str(header[i]).strip()
            if not h: continue
            parsed = _parse_pilot_date_header(h)
            if parsed and parsed <= today_iso:
                date_cols.append((i, parsed))
        if not date_cols:
            continue
        dates = [d for _, d in date_cols]

        types = defaultdict(list)
        for r in rows[1:]:
            if len(r) <= i_nopol or not str(r[i_nopol]).strip():
                continue
            nopol = str(r[i_nopol]).strip()
            typ = str(r[i_type]).strip() if i_type < len(r) else ''
            site = str(r[i_site]).strip() if i_site < len(r) else ''
            owner = pilot_site_to_owner(site)
            cells = []
            for col_idx, _ in date_cols:
                raw = str(r[col_idx]) if col_idx < len(r) and r[col_idx] is not None else ''
                status, detail = pilot_classify_cell(raw)
                cells.append({'s': status, 'd': detail})
            types[typ].append({'nopol': nopol, 'owner': owner, 'cells': cells})

        out[ps['key']] = {
            'source': f"NOPOL_PAIRED_LC Google Sheet - {ps['tab']} tab",
            'dates': dates,
            'types': {t: v for t, v in types.items()},
        }
        total_nopol = sum(len(v) for v in types.values())
        print(f"  ✓ Pilot data {ps['key']}: {total_nopol} nopol, {len(dates)} hari ({dates[0]} s/d {dates[-1]})")
    return out

def _parse_pilot_date_header(h):
    """Header cells are date-formatted (e.g. '9/1/2026'); returns 'YYYY-MM-DD' or None."""
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', h)
    if not m:
        return None
    mth, day, yr = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return datetime.date(yr, mth, day).isoformat()
    except ValueError:
        return None

# ── SDA: status harian per nopol (sheet Availability SDA, PIC Sidoarjo) ──────────
# Sheet Utilisasi PIC Sidoarjo cuma level site (CORP SIDOARJO). File ini dipakai template
# (applySdaBuFromNopolStatus) untuk membagi angka CORP SIDOARJO ke BU per hari.
SDA_AVAIL_SPREADSHEET_ID = "17AcqFBwTOTydCfTkGFaVoH53bcP-nr3nuxuWn6eybK4"
SDA_AVAIL_TAB = "SDA"
SDA_CODE_UTIL = {'DCS', 'DST', 'PLN', 'PST', 'KIR', 'LOD'}   # Delivery customer/store, Perbantuan, Uji KIR, Loading
SDA_CODE_IDLE = {'IDL'}
SDA_CODE_NA   = {'SVC', 'SVB', 'SVL', 'RBR', 'GCL', 'POL'}   # Service, Service Besar/Luar, Rebranding, General Cleaning, urus dokumen
SDA_CODE_REPLACED = {'SAP'}                                  # Service, slot diisi armada pengganti (MRP) → unit gak dihitung
SDA_BU_GROUP = {'HCI': 'HCI', 'AHI': 'AHI', 'TGI': 'AHI', 'FBI': 'FBI', 'KLS': 'KLS'}

def _sda_type_group(t):
    t = (t or '').strip().upper()
    return 'CDE' if t.startswith('CDE') and 'PICK' not in t else t

# ── Status harian per nopol dari tab lain di sheet Availability (format sama dgn tab SDA) ──
# Dipakai template buat nyebut nopol/jenis idle (jumlah idle tetap dari sheet Utilisasi).
AVAIL_EXTRA_TABS = {'CIKUPA': 'Cikupa', 'SDA': 'SDA'}

def fetch_avail_tab_status(service, tab, today_iso):
    """Baca tab (Site, Type, Kode Armada, Nopol, kolom tanggal m/d/yyyy) →
    { 'dates': [YYYY-MM-DD...], 'units': [ {'nopol','type','kode','c':[kode per tanggal]} ] }."""
    result = service.spreadsheets().values().get(
        spreadsheetId=SDA_AVAIL_SPREADSHEET_ID,
        range=f"'{tab}'!A:ZZ",
        valueRenderOption="FORMATTED_VALUE",
    ).execute()
    rows = result.get("values", [])
    if len(rows) < 2:
        return None
    hdr = [str(h).strip() for h in rows[0]]
    hdr_up = [h.upper() for h in hdr]
    def col(name):
        return hdr_up.index(name) if name in hdr_up else -1
    i_type, i_kode, i_nopol = col('TYPE'), col('KODE ARMADA'), col('NOPOL')
    if -1 in (i_type, i_nopol):
        print(f"  ✗ Availability tab {tab}: kolom Type/Nopol tidak ketemu")
        return None
    date_cols = [(i, _parse_pilot_date_header(h)) for i, h in enumerate(hdr) if i > i_nopol]
    date_cols = [(i, d) for i, d in date_cols if d and d <= today_iso]
    units = []
    for r in rows[1:]:
        nopol = str(r[i_nopol]).strip().upper() if i_nopol < len(r) else ''
        if not nopol:
            continue
        units.append({
            'nopol': nopol,
            'type': str(r[i_type]).strip().upper() if i_type < len(r) else '',
            'kode': (str(r[i_kode]).strip().upper() if i_kode >= 0 and i_kode < len(r) else ''),
            'c': [(str(r[i]).strip().upper() if i < len(r) and r[i] is not None else '') for i, _ in date_cols],
        })
    return {'tab': tab, 'dates': [d for _, d in date_cols], 'units': units}

def fetch_sda_bu_status(service, master_asset, today_iso):
    """Baca tab SDA (Site, Type, Kode Armada, Nopol, lalu kolom tanggal) dan kembalikan
    { 'bu_counts': { 'YYYY-MM-DD': { BU: [asset, utilize, idle, na] } }, ... }.
    BU = tag Master Asset bulan itu (TGI digabung AHI). Unit MRP (Kode Armada 'MRP…') dipasangkan
    per hari ke unit sendiri ber-type sama yang lagi SAP / NA / kosong di tengah masa aktifnya, dan
    ikut BU unit yang digantikan; MRP tanpa pasangan ikut BU-nya di Master Asset, kalau tidak ada → 'MRP'.
    Sel kosong & SAP = unit tidak dihitung hari itu (slotnya diisi MRP / unit belum-sudah di site)."""
    result = service.spreadsheets().values().get(
        spreadsheetId=SDA_AVAIL_SPREADSHEET_ID,
        range=f"'{SDA_AVAIL_TAB}'!A:ZZ",
        valueRenderOption="FORMATTED_VALUE",
    ).execute()
    rows = result.get("values", [])
    if len(rows) < 2:
        return None
    hdr = [str(h).strip() for h in rows[0]]
    hdr_up = [h.upper() for h in hdr]
    def col(name):
        return hdr_up.index(name) if name in hdr_up else -1
    i_type, i_kode, i_nopol = col('TYPE'), col('KODE ARMADA'), col('NOPOL')
    if -1 in (i_type, i_kode, i_nopol):
        print("  ✗ SDA availability: kolom Type/Kode Armada/Nopol tidak ketemu")
        return None
    date_cols = [(i, _parse_pilot_date_header(h)) for i, h in enumerate(hdr) if i > i_nopol]
    date_cols = [(i, d) for i, d in date_cols if d and d <= today_iso]
    units = []
    for r in rows[1:]:
        nopol = str(r[i_nopol]).strip().upper() if i_nopol < len(r) else ''
        if not nopol:
            continue
        units.append({
            'nopol': nopol,
            'type': str(r[i_type]).strip() if i_type < len(r) else '',
            'mrp': (str(r[i_kode]).strip().upper() if i_kode < len(r) else '').startswith('MRP'),
            'cells': {d: (str(r[i]).strip().upper() if i < len(r) and r[i] is not None else '') for i, d in date_cols},
        })
    # BU per nopol per bulan dari Master Asset
    bu_month, bu_any = {}, {}
    for mk in sorted(master_asset):
        for site_key, types in master_asset[mk].items():
            if not site_key.upper().startswith('NDC SIDOARJO'):
                continue
            bu = site_key.upper().replace('NDC SIDOARJO', '').strip()
            for _typ, nps in types.items():
                for np_ in nps:
                    np_ = str(np_).strip().upper()
                    bu_month[(mk, np_)] = bu
                    bu_any[np_] = bu
    def bu_of(np_, d):
        return bu_month.get((d[:7], np_)) or bu_any.get(np_)
    # Masa aktif unit sendiri (sel terisi pertama s/d terakhir)
    span = {}
    for u in units:
        filled = [d for _, d in date_cols if u['cells'].get(d)]
        span[u['nopol']] = (filled[0], filled[-1]) if filled else None
    own = [u for u in units if not u['mrp']]
    mrp = [u for u in units if u['mrp']]
    prev, unknown, out = {}, defaultdict(int), {}
    for _, d in date_cols:
        # 1) pairing MRP → unit yang digantikan
        cands = defaultdict(list)
        for u in own:
            v, sp = u['cells'].get(d, ''), span[u['nopol']]
            if not sp:
                continue
            if v in SDA_CODE_REPLACED or v in SDA_CODE_NA or (not v and sp[0] <= d <= sp[1]):
                rank = 0 if v in SDA_CODE_REPLACED else 1
                cands[_sda_type_group(u['type'])].append((rank, u['nopol']))
        for g in cands:
            cands[g].sort()
        used, partner = set(), {}
        for m in mrp:
            if not m['cells'].get(d, ''):
                prev.pop(m['nopol'], None)
                continue
            cs = [n for _, n in cands[_sda_type_group(m['type'])] if n not in used]
            p = prev.get(m['nopol'])
            pick = p if p in cs else (cs[0] if cs else None)
            if pick:
                used.add(pick); prev[m['nopol']] = pick; partner[m['nopol']] = pick
            else:
                prev.pop(m['nopol'], None)
        # 2) hitung status per BU
        day = {}
        for u in units:
            v = u['cells'].get(d, '')
            if not v or v in SDA_CODE_REPLACED:
                continue
            if u['mrp']:
                p = partner.get(u['nopol'])
                bu = bu_of(p, d) if p else bu_of(u['nopol'], d)
            else:
                bu = bu_of(u['nopol'], d)
            g = SDA_BU_GROUP.get(bu or '', 'MRP')
            if v in SDA_CODE_UTIL:   k = 1
            elif v in SDA_CODE_IDLE: k = 2
            else:
                k = 3
                if v not in SDA_CODE_NA:
                    unknown[v] += 1
            x = day.setdefault(g, [0, 0, 0, 0])
            x[0] += 1; x[k] += 1
        if day:
            out[d] = day
    if unknown:
        print(f"  ! SDA availability: kode tidak dikenal (dihitung NA): {dict(unknown)}")
    dates = sorted(out)
    print(f"  ✓ SDA availability: {len(units)} nopol ({len(mrp)} MRP), {len(dates)} hari"
          + (f" ({dates[0]} s/d {dates[-1]})" if dates else ""))
    return {
        'source': f"Availability SDA Google Sheet - {SDA_AVAIL_TAB} tab",
        'fields': ['asset', 'utilize', 'idle', 'na'],
        'codes': {'utilize': sorted(SDA_CODE_UTIL), 'idle': sorted(SDA_CODE_IDLE),
                  'na': sorted(SDA_CODE_NA), 'replaced': sorted(SDA_CODE_REPLACED)},
        'bu_counts': out,
    }

ARMADA_TYPE_NORMALIZE = {
    'CDD': 'CDD', 'CDD LONG CHASSIS': 'CDDLC', 'CDD LC': 'CDDLC', 'CDD PICK UP': 'CDD PICKUP', 'CDD PICKUP': 'CDD PICKUP',
    'CDE': 'CDE', 'CDE LONG CHASSIS': 'CDELC', 'CDE LC': 'CDELC', 'CDELC': 'CDELC', 'CDE PICK UP': 'CDE PICKUP', 'CDE PICKUP': 'CDE PICKUP',
    'FUSO': 'FUSO', 'FUSO GENAP': 'FUSO', 'MIN VAN OPS': 'MINI VAN BOX', 'MINI VAN BOX': 'MINI VAN BOX', 'MINI VANBOX': 'MINI VAN BOX', 'MVB': 'MINI VAN BOX',
    'MOTOR BOX': 'MOTOR BOX', 'PICK UP': 'PICKUP', 'PICKUP': 'PICKUP', 'PICKUP EXTRA': 'PICKUP',
    'VAN': 'MINI VAN BOX', 'VAN BOX': 'MINI VAN BOX', 'WINGBOX': 'WINGBOX', 'WINGBOX GANJIL': 'WINGBOX',
    'BIG MAMA': 'BIG MAMA', 'CONT-40': 'CONT-40', 'TRACTOR HEAD': 'TRACTOR HEAD',
}
def norm_armada_type(t):
    v = (t or '').strip().upper()
    if not v: return 'LAINNYA'
    return ARMADA_TYPE_NORMALIZE.get(v, v)

# Utilisasi sheet — same spreadsheet, different sheet name
UTIL_SHEET_NAME = "Utilisasi"  # adjust if sheet name is different

SHEETS = [
    { "name": "AHI JABABEKA",  "site": "JABABEKA" },
    { "name": "HCI JABABEKA",  "site": "JABABEKA" },
    { "name": "KLS JABABEKA",  "site": "JABABEKA" },
    { "name": "HCI CIKUPA",    "site": "CIKUPA"   },
    { "name": "CORP SIDOARJO", "site": "SDA"      },
    { "name": "CORP TALLO",    "site": "TALLO"    },
    { "name": "CORP TAMORA",   "site": "TAMORA"   },
]

def get_service():
    creds_json = os.environ.get("GSHEET_SERVICE_ACCOUNT")
    if not creds_json:
        raise ValueError("GSHEET_SERVICE_ACCOUNT env var not set")
    creds_info = json.loads(creds_json)
    creds = service_account.Credentials.from_service_account_info(
        creds_info, scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"]
    )
    return gapi_build("sheets", "v4", credentials=creds, cache_discovery=False)

def fetch_sheet(service, sheet_name, range_str="A:BF"):
    result = service.spreadsheets().values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"'{sheet_name}'!{range_str}",
        valueRenderOption="FORMATTED_VALUE",
        dateTimeRenderOption="FORMATTED_STRING"
    ).execute()
    rows = result.get("values", [])
    if len(rows) < 2:
        return {"headers": [], "data": []}
    headers = [str(h).strip() for h in rows[0]]
    data = [list(r) + [""] * (len(headers) - len(r)) for r in rows[1:]]
    return {"headers": headers, "data": data}

def map_cols(headers):
    h = [x.upper() for x in headers]
    def find(*names):
        for n in names:
            for i, hh in enumerate(h):
                if n.upper() in hh: return i
        return -1
    return {
        "lc":          find("LC"),
        "owner":       find("OWNER"),
        "date":        find("DELIVERY DATE", "DELIVERY DAT"),
        "typeArmada":  find("TYPE ARMADA", "TYPE ARMAD"),
        "typeDelivery":find("TYPE DELIVERY", "TYPE DELIVER"),
        "nopol":       find("NOPOL"),
        "do_":         find("DO"),
        "cbm":         find("CBM"),
        "capArmada":   find("CAPACITY ARMADA", "CAPACITY ARM"),
        "dp":          find("DP"),
        "shipArea":    find("SHIPMENT AREA", "SHIPMENT AR"),
        "kategori":    find("KATEGORI"),
        "tat":         find("TAT"),
        "olfDet":      find("OLF DETERMINE", "OLF DET"),
        "satelite":    find("SATELITE", "SATELIT"),
        "jenisArmada": find("JENIS ARMADA", "JENIS ARM"),
        "jalur":       find("JALUR"),
        "ujp":         find("UJP"),
        "totalCost":   find("TOTAL COST"),
        "profFee":     find("PROF FEE"),
        "sewaArmada":  find("SEWA ARMADA"),
        "jarak":       find("JARAK"),
        "drvId":       find("DRIVERID", "DRIVER ID", "DRIVER_ID"),
        "crewId":      find("CREW1ID", "CREW 1 ID", "CREW1 ID", "CREW_1_ID"),
        "sla":         find("SLA CHECK IN", "SLA CHECKIN"),
    }

_ID_MONTHS = {
    'januari':'jan','februari':'feb','maret':'mar','april':'apr','mei':'may','juni':'jun',
    'juli':'jul','agustus':'aug','september':'sep','oktober':'oct','november':'nov','desember':'dec',
    'agu':'aug','agt':'aug','okt':'oct','des':'dec','peb':'feb',
}

def parse_date_str(s):
    """Normalize date to YYYY-MM-DD string (toleran: jam, nama hari, bulan Indonesia, yyyy/mm/dd)"""
    if not s: return None
    s = str(s).strip()
    if not s: return None
    # buang jam di belakang: "11/29/2026 0:00:00", "2026-11-29T00:00:00", "29/11/2026 07.00"
    s = re.split(r"[ T]\d{1,2}[:.]\d{2}", s)[0].strip()
    # buang nama hari di depan: "Sabtu, 29 Nov 2026" / "Sat, 29 Nov 2026"
    s = re.sub(r"^[A-Za-z]+,\s*", "", s)
    # bulan Indonesia -> Inggris
    def _mon(m):
        w = m.group(0); return _ID_MONTHS.get(w.lower(), w)
    s = re.sub(r"[A-Za-z]+", _mon, s)
    for fmt in ("%m/%d/%Y","%d/%m/%Y","%Y-%m-%d","%Y/%m/%d","%d-%b-%Y","%d %b %Y","%d %B %Y",
                "%d-%B-%Y","%d-%b-%y","%d %b %y","%b %d, %Y","%B %d, %Y","%d.%m.%Y","%m/%d/%y","%d/%m/%y"):
        try:
            return datetime.datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except: pass
    m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$", s)
    if m:
        p1, p2, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if year < 100: year += 2000
        if 1 <= p1 <= 12 and 1 <= p2 <= 31:
            try: return datetime.date(year, p1, p2).strftime("%Y-%m-%d")
            except: pass
        if 1 <= p2 <= 12 and 1 <= p1 <= 31:
            try: return datetime.date(year, p2, p1).strftime("%Y-%m-%d")
            except: pass
    try:
        n = int(float(s.replace(",", ".")))
        if 40000 < n < 60000:
            d = datetime.date(1899, 12, 30) + datetime.timedelta(days=n)
            return d.strftime("%Y-%m-%d")
    except: pass
    return None

def cell(r, idx):
    if idx < 0 or idx >= len(r): return ""
    return str(r[idx]).strip()

def to_float(s):
    """Parse float from cell, strip commas"""
    if not s: return None
    try: return float(str(s).replace(',','').replace('%','').strip())
    except: return None

def safe_float(v, default=0):
    """Like to_float but returns default instead of None, ignores #REF! and sheet errors"""
    if v is None: return default
    try: return float(str(v).replace(',','').replace('%','').strip())
    except: return default

def clean_jarak(v):
    """Sanity bound for Jarak (KM) column. Source sheet occasionally has corrupt
    lookup values (negative, or absurdly large e.g. hundreds of thousands of km)
    that blow up KM/Cost-per-KM totals. Valid domestic trip distance is 0-3000km;
    outside that range we null it out (row/trip itself is still kept, just KM excluded)."""
    if v is None: return None
    if v < 0 or v > 3000: return None
    return v

def slim_row(r, cols, sheet_name, site):
    return {
        "sheet": sheet_name,
        "site":  site,
        "lc":    cell(r, cols["lc"]),
        "owner": cell(r, cols["owner"]),
        "date":  parse_date_str(cell(r, cols["date"])),
        "ta":    cell(r, cols["typeArmada"]).upper(),
        "td":    cell(r, cols["typeDelivery"]).lower(),
        "nopol": cell(r, cols["nopol"]),
        "do":    cell(r, cols["do_"]),
        "cbm":   cell(r, cols["cbm"]),
        "cap":   cell(r, cols["capArmada"]),
        "dp":    cell(r, cols["dp"]),
        "sa":    cell(r, cols["shipArea"]).upper(),
        "kat":   cell(r, cols["kategori"]).upper(),
        "tat":   cell(r, cols["tat"]),
        "od":    cell(r, cols["olfDet"]).strip().lower() if cols["olfDet"] >= 0 else "",
        "sat":   cell(r, cols["satelite"]).upper() if cols["satelite"] >= 0 else "",
        "ja":    cell(r, cols["jenisArmada"]).upper() if cols.get("jenisArmada", -1) >= 0 else "",
        "jalur": cell(r, cols["jalur"]).strip() if cols.get("jalur",-1) >= 0 else "",
        "ujp":   to_float(cell(r, cols["ujp"])) if cols.get("ujp",-1) >= 0 else None,
        "cost":  to_float(cell(r, cols["totalCost"])) if cols.get("totalCost",-1) >= 0 else None,
        "pf":    to_float(cell(r, cols["profFee"])) if cols.get("profFee",-1) >= 0 else None,
        "sewa":  to_float(cell(r, cols["sewaArmada"])) if cols.get("sewaArmada",-1) >= 0 else None,
        "jarak": clean_jarak(to_float(cell(r, cols["jarak"]))) if cols.get("jarak",-1) >= 0 else None,
        "drvId":  cell(r, cols["drvId"]).upper()  if cols.get("drvId",-1)  >= 0 else "",
        "crewId": cell(r, cols["crewId"]).upper() if cols.get("crewId",-1) >= 0 else "",
        "sla":    cell(r, cols["sla"]).strip().upper() if cols.get("sla",-1) >= 0 else "",
    }

def parse_tat_py(s):
    if not s: return None
    import re as _re
    m = _re.match(r'^(-?\d+):(\d{2})(?::(\d{2}))?$', str(s).strip())
    if m: return int(m.group(1)) + int(m.group(2))/60 + (int(m.group(3)) if m.group(3) else 0)/3600
    try:
        n = float(s)
        if 0 < n < 2: return n * 24
    except: pass
    return None

def to_num(s):
    """Parse number from cell, strip % sign if present"""
    if not s: return None
    s = str(s).strip().replace('%','').replace(',','.')
    try: return float(s)
    except: return None

# ── UTILISASI ──────────────────────────────────────────────────
def fetch_utilisasi(service, timestamp):
    """
    Fetch sheet Utilisasi (multi-header: row1=group, row2=sub-col).
    Expected structure (same as CSV):
      Col A  : Site Origin
      Col B  : TANGGAL
      Col C  : CAPACITY MPP (DRIVER) > Assets
      Col D  : Plan
      Col E  : Aktual
      Col F  : GAP
      Col G  : Kehadiran
      Col H  : Utilize
      Col I  : CAPACITY MPP (AST. DRIVER) > Assets
      Col J  : Plan
      Col K  : Aktual
      Col L  : GAP
      Col M  : Kehadiran
      Col N  : Utilize
      Col O  : CAPACITY MPP (STAFF UP) > Assets  (skipped — not needed)
      Col P  : Plan
      Col Q  : Aktual
      Col R  : GAP
      Col S  : Utilize
      Col T  : CAPACITY ARMADA > Assets
      Col U  : Availibility
      Col V  : Utilisasi
      Col W  : Ritase  (skipped)
      Col X  : Service (skipped)
      Col Y  : Idle    (skipped)
      Col Z  : Other Delivery (skipped)
    """
    print(f"  Fetching {UTIL_SHEET_NAME}...")
    try:
        raw = fetch_sheet(service, UTIL_SHEET_NAME, range_str="A:Z")
    except Exception as e:
        print(f"  ✗ {UTIL_SHEET_NAME}: {e}")
        return [], {}

    rows = raw["data"]
    if len(rows) < 2:
        print(f"  ✗ {UTIL_SHEET_NAME}: not enough rows")
        return [], {}

    # Kolom TANGGAL dibaca sebagai SERIAL NUMBER (nilai asli), bukan teks tampilan —
    # biar gak rusak kalau format tampilan diganti (mis. jadi "1-Jan" tanpa tahun, Nov 2026).
    serial_dates = None
    try:
        res = service.spreadsheets().values().get(
            spreadsheetId=SPREADSHEET_ID,
            range=f"'{UTIL_SHEET_NAME}'!B:B",
            valueRenderOption="UNFORMATTED_VALUE",
            dateTimeRenderOption="SERIAL_NUMBER",
        ).execute()
        serial_dates = res.get("values", [])
    except Exception as e:
        print(f"  ⚠ {UTIL_SHEET_NAME}: gagal ambil serial tanggal ({e}) — fallback ke teks")

    # Row 0 = group headers, Row 1 = sub-col headers, data starts row 2
    # But fetch_sheet already consumed row[0] as headers and rows[1:] as data
    # So raw["data"][0] is actually the sub-header row, data starts raw["data"][1]
    sub_headers = [str(x).strip().upper() for x in rows[0]]
    data_rows   = rows[1:]

    # Fixed column indices based on known structure
    # (robust: find by sub-header name)
    # Fixed column indices based on actual sheet structure:
    # A=0 Site, B=1 Tanggal
    # DRIVER: C=2 Assets, D=3 Plan, E=4 Aktual, F=5 GAP, G=6 Kehadiran, H=7 Utilize
    # AST.DRV: I=8 Assets, J=9 Plan, K=10 Aktual, L=11 GAP, M=12 Kehadiran, N=13 Utilize
    # STAFF UP: O=14 Assets, P=15 Plan, Q=16 Aktual, R=17 GAP, S=18 Utilize
    # ARMADA:  T=19 Assets, U=20 Availibility, V=21 Utilisasi, W=22 Ritase, X=23 Service, Y=24 Idle, Z=25 Other
    IDX = {
        'site':       0,
        'date':       1,
        'drv_plan':      3,   # DRIVER Plan
        'drv_aktual':    4,   # DRIVER Aktual
        'drv_kehadiran': 6,   # DRIVER Kehadiran
        'drv_utilize':   7,   # DRIVER Utilize
        'ast_plan':      9,   # AST.DRIVER Plan
        'ast_aktual':    10,  # AST.DRIVER Aktual
        'ast_kehadiran': 12,  # AST.DRIVER Kehadiran
        'ast_utilize':   13,  # AST.DRIVER Utilize
        'arm_assets': 19,  # ARMADA Assets
        'arm_avail':  20,  # ARMADA Availibility
        'arm_util':   21,  # ARMADA Utilisasi
        'arm_service':23,  # ARMADA Service
        'arm_idle':   24,  # ARMADA Idle
    }
    print(f"  Utilisasi col indices (hardcoded): {IDX}")

    debug_util = {"sub_headers": sub_headers}

    # contoh mentah Site/Tanggal — biar kalau format sheet berubah langsung keliatan di data_monthly._debug_util
    debug_util["raw_samples"] = [[cell(r, IDX['site']), cell(r, IDX['date'])] for r in data_rows[:5]] + \
                                [[cell(r, IDX['site']), cell(r, IDX['date'])] for r in data_rows[-5:]]
    skip_no_site = skip_bad_date = 0
    bad_date_samples = []

    util_rows = []
    for i, r in enumerate(data_rows):
        site = cell(r, IDX['site'])
        raw_date = cell(r, IDX['date'])
        date = None
        # data_rows[i] = baris sheet ke-(i+3) → index serial_dates i+2 (baris 1 grup header, baris 2 sub-header)
        if serial_dates is not None and i + 2 < len(serial_dates) and serial_dates[i + 2]:
            v = serial_dates[i + 2][0]
            if isinstance(v, (int, float)) and 40000 < v < 60000:
                date = (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).strftime("%Y-%m-%d")
        if not date:
            date = parse_date_str(raw_date)
        if not site:
            skip_no_site += 1
            continue
        if not date:
            skip_bad_date += 1
            if len(bad_date_samples) < 10: bad_date_samples.append([site, raw_date])
            continue

        drv_plan      = to_num(cell(r, IDX['drv_plan']))
        drv_aktual    = to_num(cell(r, IDX['drv_aktual']))
        drv_kehadiran = to_num(cell(r, IDX['drv_kehadiran']))
        drv_utilize   = to_num(cell(r, IDX['drv_utilize']))
        ast_plan      = to_num(cell(r, IDX['ast_plan']))
        ast_aktual    = to_num(cell(r, IDX['ast_aktual']))
        ast_kehadiran = to_num(cell(r, IDX['ast_kehadiran']))
        ast_utilize   = to_num(cell(r, IDX['ast_utilize']))
        arm_assets = to_num(cell(r, IDX['arm_assets']))
        arm_avail  = to_num(cell(r, IDX['arm_avail']))
        arm_util   = to_num(cell(r, IDX['arm_util']))
        arm_service= to_num(cell(r, IDX['arm_service']))
        arm_idle   = to_num(cell(r, IDX['arm_idle']))

        util_rows.append({
            'site':       site,
            'date':       date,
            'drv_plan':      drv_plan,
            'drv_aktual':    drv_aktual,
            'drv_kehadiran': drv_kehadiran,
            'drv_utilize':   drv_utilize,
            'ast_plan':      ast_plan,
            'ast_aktual':    ast_aktual,
            'ast_kehadiran': ast_kehadiran,
            'ast_utilize':   ast_utilize,
            'arm_assets': arm_assets,
            'arm_avail':  arm_avail,
            'arm_util':   arm_util,
            'arm_service':arm_service,
            'arm_idle':   arm_idle,
        })

    debug_util.update({"data_rows": len(data_rows), "parsed": len(util_rows),
                       "skip_no_site": skip_no_site, "skip_bad_date": skip_bad_date,
                       "bad_date_samples": bad_date_samples})
    print(f"  ✓ {UTIL_SHEET_NAME}: {len(util_rows)} rows "
          f"(dari {len(data_rows)} baris; skip site kosong={skip_no_site}, tanggal gagal parse={skip_bad_date})")
    if bad_date_samples:
        print(f"  ⚠ contoh tanggal gagal parse: {bad_date_samples[:5]}")
    if data_rows and len(util_rows) < 0.5 * len(data_rows):
        # Guard: jangan diam-diam publish dashboard dengan AVL/UTL kosong
        raise RuntimeError(f"Utilisasi: cuma {len(util_rows)}/{len(data_rows)} baris kebaca — "
                           f"cek format kolom Site/TANGGAL. Contoh: {debug_util['raw_samples'][:3]} / {bad_date_samples[:3]}")
    return util_rows, debug_util


def build_jababeka_asset_owner_map(master_asset):
    """
    nopol -> 'HCI JABABEKA' | 'AHI JABABEKA' | 'JAB_FBI' | 'JAB_KLS'
    Sumber utama: Master Asset roster (bulan terbaru yang tersedia).
    Fallback: hardcoded list (buat nopol yang belum ke-update di master, misal armada baru).
    """
    JBBK_FBI_NOPOL_FALLBACK = {
        'A8012ZV','A8607WX','A8386VX','A8976XA','B9015SCF','B9018SCF',
        'A8157ZC','A8232ZC','B9747SCE','A8710ZE','A8711ZE','A8709ZE',
        'A8541ZE','A8506ZD','A8088VC',
    }
    JBBK_KLS_NOPOL_FALLBACK = {
        'A8437ZH','A8481ZH','A8801XZ','A8537ZF','A8721VB','A8717VB',
        'A8757VB','A8759VB','A8912VB','A8910VB','A8020VC','A8542XB',
        'A8237VD','B9044BRO','B9068BEN','A8876ZX','A8002XW','A8503ZX',
        'A8048ZX','A8288YX','A8976XY','A8908XY','B9190SDB','B9642SCE',
        'A8098ZH','A8504ZX','A8339ZS','A8432ZS','A8159ZC','B9320SCE',
        'A8721ZV','A8553VB','A8961VB','A8983VB','A8017VC','A8373VC',
        'A8304VC','A8476VC','A8486VC','A8505VC','A8520VC',
    }
    owner_map = {}
    # 1. Fallback dulu (supaya master asset yang lebih baru bisa override kalau ada konflik)
    for n in JBBK_FBI_NOPOL_FALLBACK: owner_map[n] = 'JAB_FBI'
    for n in JBBK_KLS_NOPOL_FALLBACK: owner_map[n] = 'JAB_KLS'
    # 2. Master asset (sumber utama, prioritas lebih tinggi)
    if master_asset:
        latest_month = max(master_asset.keys())
        site_map = master_asset.get(latest_month, {})
        MASTER_KEY_TO_OWNER = {
            'NDC JABABEKA HCI': 'HCI JABABEKA',
            'NDC JABABEKA AHI': 'AHI JABABEKA',
            'NDC JABABEKA FBI': 'JAB_FBI',
            'NDC KLS JABABEKA': 'JAB_KLS',
        }
        for master_key, owner in MASTER_KEY_TO_OWNER.items():
            for jenis, nopols in site_map.get(master_key, {}).items():
                for n in nopols:
                    owner_map[n.strip().upper()] = owner
    return owner_map


def compute_ritase_by_site_date(all_rows, master_asset=None):
    """
    Compute per-site per-date:
      ritase_armada = unique LC / unique Nopol
      ritase_mpp    = unique LC / unique DriverId (non-empty)
    Returns dict: { (site, date): {'ritase_armada': float, 'ritase_mpp': float} }
    Site mapping aligns with UTIL_SITE_MAP (same as Sheets sheet names).

    NOTE — Jababeka (HCI/AHI/FBI/KLS): ritase_armada dihitung by ASSET OWNER, bukan by
    sheet/LC owner. Satu nopol bisa aja hari itu jalan bawa LC punya HCI paginya, terus
    siangnya bawa LC punya AHI — tapi ritase-nya harus tetap masuk ke owner ASET nopol
    tsb (misal AHI kalau nopol itu terdaftar sebagai aset AHI), bukan ke BU yang nge-log
    LC-nya. Makanya untuk Jababeka, ketiga sheet (HCI/AHI/KLS JABABEKA) di-pool jadi satu,
    lalu di-assign ulang ke owner aset sebenarnya pakai Master Asset roster.
    """
    JABABEKA_SHEETS = {'AHI JABABEKA', 'HCI JABABEKA', 'KLS JABABEKA'}
    asset_owner_map = build_jababeka_asset_owner_map(master_asset)

    SHEET_TO_UTIL_SITE = {
        'AHI JABABEKA':  'AHI JABABEKA',
        'HCI JABABEKA':  'HCI JABABEKA',
        'KLS JABABEKA':  'JAB_KLS',      # dulu di-skip, sekarang di-pool juga (nopolnya bisa aja punya HCI/AHI)
        'HCI CIKUPA':    'HCI CIKUPA',
        'CORP SIDOARJO': 'CORP SIDOARJO',
        'CORP TALLO':    'CORP TALLO',
        'CORP TAMORA':   'CORP TAMORA',
    }

    from collections import defaultdict
    # bucket: (util_site, date) -> {lc, nopol, drvid}
    buckets = defaultdict(lambda: {'lc': set(), 'nopol': set(), 'drvid': set()})

    for r in all_rows:
        sheet_name = r.get('sheet')
        util_site_fallback = SHEET_TO_UTIL_SITE.get(sheet_name)
        if not util_site_fallback: continue
        date = r.get('date')
        if not date: continue
        td = (r.get('td') or '').lower()
        if td == 'satelite': continue  # same exclusion as existing ritase logic

        lc    = r.get('lc', '')
        nopol = (r.get('nopol') or '').strip().upper()
        drvid = r.get('drvId', '')

        if sheet_name in JABABEKA_SHEETS:
            # asset-owner based: siapa pun yang nge-log LC-nya, ritase tetap masuk owner ASET nopol.
            # Kalau nopol nggak ketemu di master/fallback (armada baru/nggak terdaftar), default ke
            # owner sheet tempat LC itu di-log (fallback paling aman, nggak kehilangan data).
            util_site = asset_owner_map.get(nopol, util_site_fallback)
        else:
            util_site = util_site_fallback

        key = (util_site, date)
        if lc:    buckets[key]['lc'].add(lc)
        if nopol: buckets[key]['nopol'].add(nopol)
        if drvid: buckets[key]['drvid'].add(drvid)

    result = {}
    for (util_site, date), v in buckets.items():
        lc_cnt    = len(v['lc'])
        nopol_cnt = len(v['nopol'])
        drvid_cnt = len(v['drvid'])
        result[(util_site, date)] = {
            'ritase_armada': round(lc_cnt / nopol_cnt, 4) if nopol_cnt > 0 else None,
            'ritase_mpp':    round(lc_cnt / drvid_cnt, 4) if drvid_cnt > 0 else None,
        }
    return result


def compute_fbi_kls_util_by_date(all_rows):
    """
    Compute daily MPP & Armada metrics for JAB_FBI, JAB_KLS, SDA_HCI, SDA_AHI, SDA_FBI
    from trip data using fixed nopol lists.
    """
    import datetime

    FBI_NOPOL = {
        'A8012ZV','A8607WX','A8386VX','A8976XA','B9015SCF','B9018SCF',
        'A8157ZC','A8232ZC','B9747SCE','A8710ZE','A8711ZE','A8709ZE',
        'A8541ZE','A8506ZD','A8088VC',
    }
    KLS_NOPOL = {
        'A8437ZH','A8481ZH','A8801XZ','A8537ZF','A8721VB','A8717VB',
        'A8757VB','A8759VB','A8912VB','A8910VB','A8020VC','A8542XB',
        'A8237VD','B9044BRO','B9068BEN','A8876ZX','A8002XW','A8503ZX',
        'A8048ZX','A8288YX','A8976XY','A8908XY','B9190SDB','B9642SCE',
        'A8098ZH','A8504ZX','A8339ZS','A8432ZS','A8159ZC','B9320SCE',
        'A8721ZV','A8553VB','A8961VB','A8983VB','A8017VC','A8373VC',
        'A8304VC','A8476VC','A8486VC','A8505VC','A8520VC',
    }
    HCI_SDA_NOPOL = {
        'B9059BEN','B9057BEN','W8528PC','W8890NU','W8894NU','W8551PV',
        'W8911PS','W8746PV','W8745PV','W8906PS','W8847QD','W8851QD',
        'W8478QD','W8581QD','W8582QD','W8518QE','W8520QE','A8064ZV',
        'W8150PC','A8524VB','W8194QA','W8195QA','W8910PS','W8081QB',
        'W8082QB','W8108QB','W8265QC','W8264QC',
    }
    AHI_SDA_NOPOL = {
        'B9056BEN','A8572ZE','W8819QB','W8850QD','W8656QE','W8907PS',
        'W8908PS','W8479QD','W8555QC','W8744PV','A8653ZF','W8519QE',
        'W8342QA','W8224QB','W8225QB','W8776NU','W8262QC',
    }
    FBI_SDA_NOPOL = {
        'W8909PS','W8773NU','W8263QC',
    }
    HCI_TAMORA_NOPOL = {
        'BK8136LM','BK8022LM','BK8031LM','BK8009MI','BK8815MG',
        'BK8805MH','BK8806MH','BK8807MH','BK8803MH','BK8804MH',
        'BK8047MQ','BK8073MQ','BK8075MQ','BK8696MS','BK8871MS',
    }
    AHI_TAMORA_NOPOL = {
        'BK8299MH','BK8172LM','BK8135LM','BK8146LM','BK8192MQ',
        'BK8074MQ','BK8309MS','BK8646MS','BK8141LM','BK8647MS',
    }
    FBI_TAMORA_NOPOL = {
        'A8330VX','BK8099LM',
    }
    KLS_TAMORA_NOPOL = {
        'BK8191MQ','BK8633MS',
    }
    HCI_TALLO_NOPOL = {
        'A8348VA','DD8283SY','A8997ZD','DD8634RG','DD8632RG',
        'DD8987RG','DD8986RG','DD8705RM','DD8199SJ','DD8195AK',
        'DD8328KJ','DD8194AK','DD8394KL','DD8389QW',
    }
    AHI_TALLO_NOPOL = {
        'DD8173RV','DD8165UE','DD8633RG','DD8797SZ','DD8772UF','DD8140AK',
    }
    FBI_TALLO_NOPOL = {
        'A8609ZF',
    }

    # Libur nasional 2026
    HOLIDAYS = {
        '2026-01-01','2026-01-16','2026-02-17','2026-03-19',
        '2026-03-21','2026-03-22','2026-04-03','2026-04-05',
        '2026-05-01','2026-05-14','2026-05-27','2026-05-31',
        '2026-06-01','2026-06-16','2026-08-17','2026-08-25','2026-12-25',
    }
    KLS_CUTI = {
        '2026-03-20','2026-03-23','2026-03-24',
        '2026-06-02','2026-06-03','2026-06-04',
        '2026-06-05','2026-06-08',
    }
    KLS_EXCLUDE = HOLIDAYS | KLS_CUTI

    buckets = defaultdict(lambda: {'drvid': set(), 'nopol': set(), 'crewid': set()})

    for r in all_rows:
        date  = r.get('date')
        if not date: continue
        if (r.get('td') or '').lower() == 'satelite': continue

        nopol  = (r.get('nopol') or '').strip().upper()
        drvid  = r.get('drvId', '')
        crewid = r.get('crewId', '')

        if nopol in FBI_NOPOL:         bu = 'JAB_FBI'
        elif nopol in KLS_NOPOL:       bu = 'JAB_KLS'
        elif nopol in HCI_SDA_NOPOL:   bu = 'SDA_HCI'
        elif nopol in AHI_SDA_NOPOL:   bu = 'SDA_AHI'
        elif nopol in FBI_SDA_NOPOL:      bu = 'SDA_FBI'
        elif nopol in HCI_TAMORA_NOPOL:    bu = 'TAMORA_HCI'
        elif nopol in AHI_TAMORA_NOPOL:    bu = 'TAMORA_AHI'
        elif nopol in FBI_TAMORA_NOPOL:    bu = 'TAMORA_FBI'
        elif nopol in KLS_TAMORA_NOPOL:    bu = 'TAMORA_KLS'
        elif nopol in HCI_TALLO_NOPOL:     bu = 'TALLO_HCI'
        elif nopol in AHI_TALLO_NOPOL:     bu = 'TALLO_AHI'
        elif nopol in FBI_TALLO_NOPOL:     bu = 'TALLO_FBI'
        else: continue

        try:
            dow = datetime.date.fromisoformat(date).weekday()
        except: continue

        # Day exclusions
        if bu in ('JAB_FBI','SDA_FBI','TAMORA_FBI','TALLO_FBI'):
            if dow == 6: continue
            if date in HOLIDAYS: continue
        elif bu == 'JAB_KLS':
            if dow >= 5: continue
            if date in KLS_EXCLUDE: continue
        elif bu == 'TAMORA_KLS':
            if dow >= 5: continue
            if date in KLS_EXCLUDE: continue
        elif bu in ('SDA_HCI','SDA_AHI','TAMORA_HCI','TAMORA_AHI','TALLO_HCI','TALLO_AHI'):
            if dow == 6: continue
            if date in HOLIDAYS: continue

        if nopol: buckets[(bu, date)]['nopol'].add(nopol)
        if drvid: buckets[(bu, date)]['drvid'].add(drvid)
        if crewid: buckets[(bu, date)]['crewid'].add(crewid)

    result = {}
    for (bu, date), v in buckets.items():
        drv_cnt   = len(v['drvid'])
        nopol_cnt = len(v['nopol'])
        crew_cnt  = len(v['crewid'])
        result[(bu, date)] = {
            'drv_aktual':   drv_cnt,
            'drv_plan':     drv_cnt,
            'nopol_aktual': nopol_cnt,
            'crew_aktual':  crew_cnt if bu not in ('JAB_FBI','SDA_FBI','TAMORA_FBI','TALLO_FBI') else 0,
        }
    return result


def aggregate_monthly(all_rows, timestamp):
    """Pre-compute all metrics per site per month for data_monthly.json"""
    SITES = ['JABABEKA','CIKUPA','SDA','TALLO','TAMORA']
    SL = {'JABABEKA':'Jababeka','CIKUPA':'Cikupa','SDA':'Sidoarjo','TALLO':'Tallo','TAMORA':'Tamora'}

    buckets = defaultdict(list)
    for r in all_rows:
        if r.get('date') and r.get('site'):
            buckets[(r['site'], r['date'][:7])].append(r)

    months = sorted(set(mo for _, mo in buckets.keys()))
    result = []

    for mo in months:
        for site in SITES:
            sr = buckets.get((site, mo), [])
            if not sr: continue
            isJAB = site == 'JABABEKA'
            isCIK = site == 'CIKUPA'
            isSDA = site == 'SDA'
            srMain = [r for r in sr if r.get('sheet') != 'KLS JABABEKA'] if isJAB else sr

            olf_r = [r for r in srMain if r.get('td')=='store' and r.get('kat')=='REGULAR'
                     and not (isJAB and r.get('sheet')=='AHI JABABEKA' and r.get('owner')=='FBI')
                     and not (isSDA and r.get('owner')=='FBI')
                     and (not isCIK or 'non cikande' in (r.get('od') or ''))]
            oL = sum(safe_float(r.get('cbm')) for r in olf_r)
            oM = sum(safe_float(r.get('cap')) for r in olf_r)

            dpMx_r = [r for r in srMain if r.get('td')=='customer'
                      and not ((isJAB or isSDA) and r.get('owner')=='FBI')]
            dpNR_r = [r for r in dpMx_r if r.get('kat')=='NON REGULAR']
            drR = [r for r in srMain if r.get('td')=='customer' and r.get('ta')!='PICKUP'
                   and r.get('kat')=='REGULAR'
                   and not ((isJAB or isSDA) and r.get('owner')=='FBI')
                   and (not isCIK or 'NON SATELIT' in (r.get('sat') or ''))]

            cbmT = sum(safe_float(r.get('cbm')) for r in drR)
            doN  = sum(safe_float(r.get('do') ) for r in drR)
            dpN  = sum(safe_float(r.get('dp') ) for r in drR)

            daily = defaultdict(lambda: {'lc': set(), 'np': set()})
            for r in sr:
                td = r.get('td','')
                if td == 'satelite': continue
                if isCIK and (r.get('ja') or '').upper() == 'MIN VAN OPS': continue
                if r.get('date'): daily[r['date']]['lc'].add(r.get('lc','')); daily[r['date']]['np'].add(r.get('nopol',''))
            rit_vals = [len(v['lc'])/len(v['np']) for v in daily.values() if len(v['np'])>0]

            tatD_r = [r for r in srMain if r.get('td')=='customer' and r.get('kat')=='REGULAR'
                      and (not isCIK or 'NON SATELIT' in (r.get('sat') or ''))
                      and (isCIK or 'DALAM KOTA' in (r.get('sa') or ''))]
            tatD_v = [t for r in tatD_r if (t:=parse_tat_py(r.get('tat'))) is not None and 0<=t<=24]
            tatS_r = [r for r in srMain if r.get('td')=='store' and r.get('kat')=='REGULAR'
                      and (not isCIK or 'NON SATELIT' in (r.get('sat') or ''))
                      and (isCIK or 'DALAM KOTA' in (r.get('sa') or ''))]
            cutoff = 12 if isCIK else 24
            tatS_v = [t for r in tatS_r if (t:=parse_tat_py(r.get('tat'))) is not None and 0<=t<=cutoff]

            def _avg(lst): lst=[x for x in lst if x is not None]; return round(sum(lst)/len(lst),4) if lst else None
            def _avg_list(lst): return round(sum(lst)/len(lst),4) if lst else None

            result.append({
                'site': site, 'label': SL[site], 'month': mo,
                'ritase':   _avg(rit_vals),
                'olf':      round(oL/oM,4) if oM>0 else None,
                'dpStore':  _avg_list([safe_float(r.get('dp')) for r in olf_r]),
                'dpMix':    _avg_list([safe_float(r.get('dp')) for r in dpMx_r]),
                'dpNonReg': _avg_list([safe_float(r.get('dp')) for r in dpNR_r]),
                'dpReg':    _avg_list([safe_float(r.get('dp')) for r in drR]),
                'doTrip':   _avg_list([safe_float(r.get('do')) for r in drR]),
                'doDp':     round(doN/dpN,4) if dpN>0 else None,
                'cbmDo':    round(cbmT/doN,4) if doN>0 else None,
                'cbmDp':    round(cbmT/dpN,4) if dpN>0 else None,
                'tatDirect':_avg(tatD_v),
                'tatStore': _avg(tatS_v),
            })
    return {'timestamp': timestamp, 'monthly': result}


# ── Master Asset: in-month effective date window from "Keterangan" ──────────────
# A roster row covers a whole month, but Keterangan often records a mid-month move
# ("Dikirim ke Jababeka Tgl 24/10/2026", "Sewa tgl 01 Okt 2026", "Stop Sewa pertanggal
# 12 oktober 2026"). parse_asset_window() turns that into (from, to) so the dashboard can
# count assets per DATE. Only dates inside the row's own month apply; unrecognized text
# = active the whole month (safe default).
import calendar
MONTHS_ID = {
    'jan':1,'januari':1,'january':1,
    'feb':2,'februari':2,'february':2,'peb':2,
    'mar':3,'maret':3,'march':3,
    'apr':4,'april':4,
    'mei':5,'may':5,
    'jun':6,'juni':6,'june':6,
    'jul':7,'juli':7,'july':7,
    'agu':8,'agt':8,'ags':8,'agus':8,'agustus':8,'aug':8,'august':8,
    'sep':9,'sept':9,'september':9,
    'okt':10,'oktober':10,'oct':10,'october':10,
    'nov':11,'november':11,'nop':11,'nopember':11,
    'des':12,'desember':12,'dec':12,'december':12,
}
_MON_ALT = '|'.join(sorted(MONTHS_ID, key=len, reverse=True))
DATE_RE = re.compile(
    r'(?P<d1>\d{1,2})\s*[/\-.]\s*(?P<m1>\d{1,2})\s*[/\-.]\s*(?P<y1>\d{2,4})'
    r'|(?P<d2>\d{1,2})\s+(?P<m2>' + _MON_ALT + r')\.?(?:\s+(?P<y2>\d{4}))?(?![a-z])',
    re.I)
EXIT_RE  = re.compile(r'dikirim\s+ke|stop\s+sewa|mutasi\s+ke|di\s*tarik|tidak\s+di\s*pakai|off\s*hire|di\s*kembalikan|dikembalikan', re.I)
ENTRY_RE = re.compile(r'sewa|aktif|mutasi\s+dari|pindah', re.I)
GENERIC_PLACE = {'HUB','NDC','RDC','SDC','WH','SITE','BU','ALOKASI','SEMENTARA'}
BU_CODES = ('HCI', 'AHI', 'FBI', 'KLS', 'TGI')


def _dates(text, year):
    out = []
    for m in DATE_RE.finditer(text):
        try:
            if m.group('d1'):
                y = int(m.group('y1')); y = y + 2000 if y < 100 else y
                out.append((m.start(), datetime.date(y, int(m.group('m1')), int(m.group('d1')))))
            else:
                y = int(m.group('y2')) if m.group('y2') else year
                out.append((m.start(), datetime.date(y, MONTHS_ID[m.group('m2').lower()], int(m.group('d2')))))
        except ValueError:
            pass
    return out


def parse_asset_window(keterangan, year, month, alokasi_site=''):
    txt = (keterangan or '').strip()
    if not txt:
        return None, None
    first = datetime.date(year, month, 1)
    last = datetime.date(year, month, calendar.monthrange(year, month)[1])
    dates = [(p, d) for p, d in _dates(txt, year) if first <= d <= last]
    if not dates:
        return None, None
    f = t = None
    for pos, d in dates:
        before = txt[:pos]
        ex = list(EXIT_RE.finditer(before))
        ex_spans = [(m.start(), m.end()) for m in ex]
        en = [m for m in ENTRY_RE.finditer(before)
              if not any(a <= m.start() < b for a, b in ex_spans)]  # "sewa" inside "stop sewa"
        last_ex = ex[-1].start() if ex else -1
        last_en = en[-1].start() if en else -1
        if last_ex < 0 and last_en < 0:
            continue
        is_exit = last_ex > last_en
        if is_exit:
            # destination named after the exit phrase ("ke <X>") is this row's own site/BU →
            # the unit is ARRIVING here (e.g. "mutasi ke Hub Balikpapan" on the Balikpapan row)
            seg = txt[ex[-1].start():].upper()
            site_words = set(re.findall(r'[A-Z]+', (alokasi_site or '').upper())) - GENERIC_PLACE
            dests = []
            for mm in re.finditer(r'\bKE\s+((?:[A-Z]+\s+){0,2}[A-Z]+)', seg):
                words = [w for w in mm.group(1).split() if w not in GENERIC_PLACE]
                if words: dests.append(words[0])
            if any(d in site_words for d in dests):
                is_exit = False
        if is_exit:
            nd = d - datetime.timedelta(days=1)
            if nd >= first:
                t = nd if t is None else min(t, nd)
            else:
                t = first - datetime.timedelta(days=1)  # exited on day 1 → never active this month
        else:
            f = d if f is None else max(f, d)
    return (f.isoformat() if f and f > first else None), (t.isoformat() if t and t < last else None)


def fetch_master_asset(service):
    """Fetch Master Asset roster from the new spreadsheet: a single long roster table
    (one row per nopol per month, 'Bulan' column marks the month) instead of the old
    one-tab-per-month layout. Returns { 'YYYY-MM': { site: { normalized_type: [nopol,...] } } }.
    Uses UNFORMATTED_VALUE so the 'Bulan' date column comes back as a Sheets serial
    number regardless of its display format — avoids guessing a date string format."""
    try:
        result = service.spreadsheets().values().get(
            spreadsheetId=MASTER_ASSET_SPREADSHEET_ID,
            range=f"'{MASTER_ASSET_TAB}'!A:W",
            valueRenderOption="UNFORMATTED_VALUE",
        ).execute()
        rows = result.get("values", [])
    except Exception as e:
        print(f"  ✗ Master Asset: {e}")
        return {}
    if len(rows) < 2:
        print("  ✗ Master Asset: sheet empty")
        return {}

    headers = [str(h).strip().upper() for h in rows[0]]
    def col(*names):
        for n in names:
            for i, hh in enumerate(headers):
                if n in hh: return i
        return -1
    i_bulan   = col('BULAN')
    i_nopol   = col('NOPOL')
    i_alokasi = col('ALOKASI SITE')
    i_typearm = col('TYPE ARMADA')
    i_ket     = col('KETERANGAN')
    if -1 in (i_bulan, i_nopol, i_alokasi, i_typearm):
        print(f"  ✗ Master Asset: missing BULAN/NOPOL/ALOKASI SITE/TYPE ARMADA column (found: {headers})")
        return {}

    by_month = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))
    skipped_bad_date = 0
    for r in rows[1:]:
        if len(r) <= max(i_bulan, i_nopol, i_alokasi, i_typearm):
            continue
        bulan_raw = r[i_bulan]
        try:
            serial = float(bulan_raw)
        except (TypeError, ValueError):
            skipped_bad_date += 1
            continue
        d = GOOGLE_SHEETS_EPOCH + datetime.timedelta(days=serial)
        month_key = f"{d.year:04d}-{d.month:02d}"
        nopol = str(r[i_nopol] or '').strip().upper()
        site_key = str(r[i_alokasi] or '').strip()
        typ = norm_armada_type(r[i_typearm] if i_typearm < len(r) else '')
        if not nopol or not site_key:
            continue
        if 'TAMORA' in site_key.upper() and typ == 'CDE':
            typ = 'CDELC'
        by_month[month_key][site_key][typ].append(nopol)
        if i_ket >= 0 and i_ket < len(r):
            try:
                wf, wt = parse_asset_window(str(r[i_ket] or ''), d.year, d.month, site_key)
            except Exception:
                wf = wt = None
            if wf or wt:
                MASTER_ASSET_WINDOWS.setdefault(month_key, {}).setdefault(site_key, {})[nopol] = [wf, wt]

    months_out = {m: {s: dict(t) for s, t in st.items()} for m, st in by_month.items()}
    for month_key, sites in sorted(months_out.items()):
        total_nopol = sum(len(v) for t in sites.values() for v in t.values())
        print(f"  ✓ Master Asset {month_key}: {total_nopol} nopol, {len(sites)} site")
    if skipped_bad_date:
        print(f"  (skipped {skipped_bad_date} rows with unparseable Bulan value)")
    n_win = sum(len(v) for st in MASTER_ASSET_WINDOWS.values() for v in st.values())
    print(f"  ✓ Master Asset date windows (dari Keterangan): {n_win} nopol-bulan")
    return months_out


def build():
    now_wib = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7)))
    timestamp = now_wib.strftime("%d %b %Y %H:%M WIB")
    print(f"Building at {timestamp}")

    service = get_service()
    all_rows = []
    total = 0

    # TEMP DEBUG — diagnosing why HCI JABABEKA / KLS JABABEKA yield 0 rows.
    # Captured per-sheet and written to debug_build.json so we can inspect it
    # without needing GitHub Actions log access (Azure Blob redirect issue).
    import traceback
    debug_info = []

    for s in SHEETS:
        print(f"  Fetching {s['name']}...")
        sheet_debug = {"name": s["name"], "site": s["site"]}
        try:
            raw = fetch_sheet(service, s["name"])
            sheet_debug["raw_data_rows"] = len(raw["data"])
            sheet_debug["headers"] = raw["headers"]
            if not raw["headers"]:
                print(f"  ✗ {s['name']}: empty")
                sheet_debug["status"] = "empty_headers"
                debug_info.append(sheet_debug)
                continue

            cols = map_cols(raw["headers"])
            sheet_debug["cols"] = cols
            h_up = [x.upper() for x in raw["headers"]]

            if s["name"] == "HCI CIKUPA":
                tat_cols = [i for i, h in enumerate(h_up) if h == "TAT"]
                if tat_cols: cols["tat"] = tat_cols[-1]
                sat_i = next((i for i, h in enumerate(h_up) if "SATELIT" in h), -1)
                cols["satelite"] = sat_i
                olf_i = next((i for i, h in enumerate(h_up) if "OLF DETERMINE" in h), -1)
                if olf_i < 0: olf_i = next((i for i, h in enumerate(h_up) if "OLF" in h), -1)
                if olf_i < 0: olf_i = next((i for i, h in enumerate(h_up) if "DETERMINE" in h), -1)
                cols["olfDet"] = olf_i
                sa_cols = [i for i, h in enumerate(h_up) if "SHIPMENT" in h]
                if sa_cols: cols["shipArea"] = sa_cols[-1]
                print(f"  CIKUPA cols: tat={cols['tat']}, sat={cols['satelite']}, olfDet={cols['olfDet']}, shipArea={cols['shipArea']}")

            print(f"  {s['name']} col indices: do={cols['do_']} cbm={cols['cbm']} cap={cols['capArmada']} dp={cols['dp']} kat={cols['kategori']}")

            # sample first 3 raw date cells (before parsing) to catch format issues
            sheet_debug["sample_date_cells"] = [cell(r, cols["date"]) for r in raw["data"][:3]]
            sheet_debug["sample_parsed_dates"] = [parse_date_str(cell(r, cols["date"])) for r in raw["data"][:3]]

            for r in raw["data"]:
                row = slim_row(r, cols, s["name"], s["site"])
                if row["date"]:
                    all_rows.append(row)

            cnt = len([r for r in raw["data"] if parse_date_str(cell(r, cols["date"]))])
            total += cnt
            print(f"  ✓ {s['name']}: {cnt} rows")
            sheet_debug["status"] = "ok"
            sheet_debug["parsed_rows"] = cnt

        except Exception as e:
            print(f"  ✗ {s['name']}: {e}")
            sheet_debug["status"] = "exception"
            sheet_debug["error"] = str(e)
            sheet_debug["traceback"] = traceback.format_exc()

        debug_info.append(sheet_debug)

    try:
        _dbg_base = os.path.dirname(os.path.abspath(__file__))
        _dbg_path = os.path.join(_dbg_base, '..', 'debug_build.json')
        with open(_dbg_path, 'w', encoding='utf-8') as _dbgf:
            json.dump({"timestamp": timestamp, "sheets": debug_info}, _dbgf, ensure_ascii=False, indent=2)
        print(f"debug_build.json written: {len(debug_info)} sheets")
    except Exception as _e:
        print(f"  ✗ failed writing debug_build.json: {_e}")

    print(f"\nTotal rows: {total}")

    print("  Fetching Master Asset roster...")
    try:
        master_asset = fetch_master_asset(service)
    except Exception as e:
        print(f"  ✗ Master Asset: {e}")
        master_asset = {}

    # SDC Timur & Barat — data & aturan terpisah dari NDC/RDC (lihat scripts/sdc_timur.py).
    # Kalau gagal, file lama dibiarkan supaya dashboard NDC/RDC tetap ke-build.
    import sdc_timur
    for sdc_name, sdc_fetch in (("TIMUR", sdc_timur.fetch_payload), ("BARAT", sdc_timur.fetch_barat)):
        print(f"  Fetching SDC {sdc_name}...")
        try:
            sdc_payload = sdc_fetch(service, master_asset, MASTER_ASSET_WINDOWS, now_wib, timestamp)
            sdc_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', f'data_SDC_{sdc_name}.json')
            with open(sdc_path, 'w', encoding='utf-8') as f:
                json.dump(sdc_payload, f, ensure_ascii=False, separators=(',',':'))
            print(f"  ✓ SDC {sdc_name}: {len(sdc_payload['daily'])} site-hari, {len(sdc_payload['fleet'])} nopol")
        except Exception as e:
            print(f"  ✗ SDC {sdc_name}: {e} — pakai data_SDC_{sdc_name}.json sebelumnya")

    print("  Fetching NOPOL-level pilot data (Jababeka/Cikupa)...")
    today_iso_wib = now_wib.date().isoformat()
    try:
        pilot_data = fetch_pilot_data(service, today_iso_wib)
    except Exception as e:
        print(f"  ✗ Pilot data: {e}")
        pilot_data = {}

    print("  Fetching SDA availability (status harian per nopol)...")
    try:
        sda_bu_status = fetch_sda_bu_status(service, master_asset, today_iso_wib)
    except Exception as e:
        print(f"  ✗ SDA availability: {e}")
        sda_bu_status = None

    avail_extra = {}
    for site_key, tab in AVAIL_EXTRA_TABS.items():
        print(f"  Fetching availability tab {tab} (status harian per nopol)...")
        try:
            r_ = fetch_avail_tab_status(service, tab, today_iso_wib)
            if r_:
                avail_extra[site_key] = r_
        except Exception as e:
            print(f"  ✗ Availability tab {tab}: {e}")

    base = os.path.dirname(os.path.abspath(__file__))
    data_path     = os.path.join(base, '..', 'data.json')
    monthly_path  = os.path.join(base, '..', 'data_monthly.json')
    util_path     = os.path.join(base, '..', 'data_utilisasi.json')
    master_asset_path = os.path.join(base, '..', 'data_master_asset.json')
    tpl_path      = os.path.join(base, '..', 'ndc_rdc_template.html')
    out_path      = os.path.join(base, '..', 'dashboard_ndc_rdc.html')

    with open(master_asset_path, 'w', encoding='utf-8') as f:
        json.dump({"timestamp": timestamp, "months": master_asset, "windows": MASTER_ASSET_WINDOWS}, f, ensure_ascii=False, separators=(',',':'))
    print(f"data_master_asset.json: {os.path.getsize(master_asset_path)/1024:.1f} KB, {len(master_asset)} bulan")

    for site_key, site_data in pilot_data.items():
        pilot_path = os.path.join(base, '..', f'data_{site_key.lower()}_nopol_status.json')
        with open(pilot_path, 'w', encoding='utf-8') as f:
            json.dump(site_data, f, ensure_ascii=False, separators=(',',':'))
        print(f"data_{site_key.lower()}_nopol_status.json: {os.path.getsize(pilot_path)/1024:.1f} KB")

    for site_key, av in avail_extra.items():
        av_path = os.path.join(base, '..', f'data_{site_key.lower()}_avail.json')
        av['timestamp'] = timestamp
        with open(av_path, 'w', encoding='utf-8') as f:
            json.dump(av, f, ensure_ascii=False, separators=(',',':'))
        print(f"data_{site_key.lower()}_avail.json: {os.path.getsize(av_path)/1024:.1f} KB, {len(av['dates'])} tanggal")

    if sda_bu_status:
        sda_path = os.path.join(base, '..', 'data_sda_bu_status.json')
        sda_bu_status['timestamp'] = timestamp
        with open(sda_path, 'w', encoding='utf-8') as f:
            json.dump(sda_bu_status, f, ensure_ascii=False, separators=(',',':'))
        print(f"data_sda_bu_status.json: {os.path.getsize(sda_path)/1024:.1f} KB")

    # Encode string fields to integer codes to reduce file size
    ENCODE_FIELDS = ['sheet','site','td','kat','ta','sa','owner','nopol','jalur','ja','sat','od','drvId','crewId','sla']
    
    # Build encoding maps from all rows
    enc_maps = {}
    for f in ENCODE_FIELDS:
        vals = sorted(set(str(r.get(f,'') or '') for r in all_rows))
        enc_maps[f] = {v: i for i, v in enumerate(vals)}
    dec_maps = {f: list(m.keys()) for f, m in enc_maps.items()}

    def encode_row(r):
        er = {}
        for k, v in r.items():
            if k in enc_maps and v is not None:
                er[k] = enc_maps[k].get(str(v) if v is not None else '', 0)
            else:
                er[k] = v
        return er

    # Split per site + encode
    from collections import defaultdict
    by_site = defaultdict(list)
    for r in all_rows:
        by_site[r.get('site','')].append(encode_row(r))

    SITES_LIST = ['JABABEKA','CIKUPA','SDA','TALLO','TAMORA']
    total_kb = 0
    for site in SITES_LIST:
        site_rows = by_site.get(site, [])
        site_path = os.path.join(base, '..', f'data_{site}.json')
        with open(site_path, 'w', encoding='utf-8') as f:
            json.dump({'timestamp': timestamp, 'maps': dec_maps, 'rows': site_rows}, f, ensure_ascii=False, separators=(',',':'))
        kb = os.path.getsize(site_path)/1024
        total_kb += kb
        print(f"data_{site}.json: {kb:.0f} KB ({len(site_rows)} rows)")

    # Keep data.json as combined encoded (for backward compat / ALL site filter)
    all_encoded = []
    for site in SITES_LIST:
        all_encoded.extend(by_site.get(site, []))
    with open(data_path, 'w', encoding='utf-8') as f:
        json.dump({'timestamp': timestamp, 'maps': dec_maps, 'rows': all_encoded}, f, ensure_ascii=False, separators=(',',':'))
    print(f"data.json (combined): {os.path.getsize(data_path)/1024:.0f} KB")

    # data_utilisasi.json — fetch FIRST so debug_util is available for data_monthly.json below
    util_rows, debug_util = fetch_utilisasi(service, timestamp)
    # Inject ritase_armada & ritase_mpp per site per date from raw trip data
    ritase_map = compute_ritase_by_site_date(all_rows, master_asset)
    for row in util_rows:
        key = (row['site'], row['date'])
        r = ritase_map.get(key, {})
        row['ritase_armada'] = r.get('ritase_armada')
        row['ritase_mpp']    = r.get('ritase_mpp')

    # data_monthly.json
    monthly = aggregate_monthly(all_rows, timestamp)
    monthly["_debug_build"] = debug_info  # TEMP — remove after diagnosing HCI/KLS JABABEKA 0-row issue
    monthly["_debug_util"] = debug_util  # TEMP — verify Utilisasi sheet column indices (arm_avail>arm_assets check)
    with open(monthly_path, 'w', encoding='utf-8') as f:
        json.dump(monthly, f, ensure_ascii=False, separators=(',',':'))
    print(f"data_monthly.json: {os.path.getsize(monthly_path)/1024:.1f} KB")

    # Inject synthetic rows for JAB_FBI (assets=15) & JAB_KLS (assets=41)
    FBI_ASSETS = 15
    KLS_ASSETS = 41
    HCI_SDA_ASSETS = 28
    AHI_SDA_ASSETS = 17
    FBI_SDA_ASSETS = 3
    FBI_NOPOL = {
        'A8012ZV','A8607WX','A8386VX','A8976XA','B9015SCF','B9018SCF',
        'A8157ZC','A8232ZC','B9747SCE','A8710ZE','A8711ZE','A8709ZE',
        'A8541ZE','A8506ZD','A8088VC',
    }
    KLS_NOPOL = {
        'A8437ZH','A8481ZH','A8801XZ','A8537ZF','A8721VB','A8717VB',
        'A8757VB','A8759VB','A8912VB','A8910VB','A8020VC','A8542XB',
        'A8237VD','B9044BRO','B9068BEN','A8876ZX','A8002XW','A8503ZX',
        'A8048ZX','A8288YX','A8976XY','A8908XY','B9190SDB','B9642SCE',
        'A8098ZH','A8504ZX','A8339ZS','A8432ZS','A8159ZC','B9320SCE',
        'A8721ZV','A8553VB','A8961VB','A8983VB','A8017VC','A8373VC',
        'A8304VC','A8476VC','A8486VC','A8505VC','A8520VC',
    }
    HCI_SDA_NOPOL = {
        'B9059BEN','B9057BEN','W8528PC','W8890NU','W8894NU','W8551PV',
        'W8911PS','W8746PV','W8745PV','W8906PS','W8847QD','W8851QD',
        'W8478QD','W8581QD','W8582QD','W8518QE','W8520QE','A8064ZV',
        'W8150PC','A8524VB','W8194QA','W8195QA','W8910PS','W8081QB',
        'W8082QB','W8108QB','W8265QC','W8264QC',
    }
    AHI_SDA_NOPOL = {
        'B9056BEN','A8572ZE','W8819QB','W8850QD','W8656QE','W8907PS',
        'W8908PS','W8479QD','W8555QC','W8744PV','A8653ZF','W8519QE',
        'W8342QA','W8224QB','W8225QB','W8776NU','W8262QC',
    }
    FBI_SDA_NOPOL = {
        'W8909PS','W8773NU','W8263QC',
    }
    HCI_TAMORA_NOPOL = {
        'BK8136LM','BK8022LM','BK8031LM','BK8009MI','BK8815MG',
        'BK8805MH','BK8806MH','BK8807MH','BK8803MH','BK8804MH',
        'BK8047MQ','BK8073MQ','BK8075MQ','BK8696MS','BK8871MS',
    }
    AHI_TAMORA_NOPOL = {
        'BK8299MH','BK8172LM','BK8135LM','BK8146LM','BK8192MQ',
        'BK8074MQ','BK8309MS','BK8646MS','BK8141LM','BK8647MS',
    }
    FBI_TAMORA_NOPOL = {
        'A8330VX','BK8099LM',
    }
    KLS_TAMORA_NOPOL = {
        'BK8191MQ','BK8633MS',
    }
    HCI_TALLO_NOPOL = {
        'A8348VA','DD8283SY','A8997ZD','DD8634RG','DD8632RG',
        'DD8987RG','DD8986RG','DD8705RM','DD8199SJ','DD8195AK',
        'DD8328KJ','DD8194AK','DD8394KL','DD8389QW',
    }
    AHI_TALLO_NOPOL = {
        'DD8173RV','DD8165UE','DD8633RG','DD8797SZ','DD8772UF','DD8140AK',
    }
    FBI_TALLO_NOPOL = {
        'A8609ZF',
    }
    HCI_TAMORA_NOPOL2 = {
        'BK8136LM','BK8022LM','BK8031LM','BK8009MI','BK8815MG',
        'BK8805MH','BK8806MH','BK8807MH','BK8803MH','BK8804MH',
        'BK8047MQ','BK8073MQ','BK8075MQ','BK8696MS','BK8871MS',
    }
    AHI_TAMORA_NOPOL2 = {
        'BK8299MH','BK8172LM','BK8135LM','BK8146LM','BK8192MQ',
        'BK8074MQ','BK8309MS','BK8646MS','BK8141LM','BK8647MS',
    }
    FBI_TAMORA_NOPOL2 = {'A8330VX','BK8099LM'}
    KLS_TAMORA_NOPOL2 = {'BK8191MQ','BK8633MS'}
    HCI_TALLO_NOPOL2 = {
        'A8348VA','DD8283SY','A8997ZD','DD8634RG','DD8632RG',
        'DD8987RG','DD8986RG','DD8705RM','DD8199SJ','DD8195AK',
        'DD8328KJ','DD8194AK','DD8394KL','DD8389QW',
    }
    AHI_TALLO_NOPOL2 = {'DD8173RV','DD8165UE','DD8633RG','DD8797SZ','DD8772UF','DD8140AK'}
    FBI_TALLO_NOPOL2 = {'A8609ZF'}
    ALL_NOPOL_MAP = {
        'JAB_FBI': FBI_NOPOL, 'JAB_KLS': KLS_NOPOL,
        'SDA_HCI': HCI_SDA_NOPOL, 'SDA_AHI': AHI_SDA_NOPOL, 'SDA_FBI': FBI_SDA_NOPOL,
        'TAMORA_HCI': HCI_TAMORA_NOPOL2, 'TAMORA_AHI': AHI_TAMORA_NOPOL2,
        'TAMORA_FBI': FBI_TAMORA_NOPOL2, 'TAMORA_KLS': KLS_TAMORA_NOPOL2,
        'TALLO_HCI': HCI_TALLO_NOPOL2, 'TALLO_AHI': AHI_TALLO_NOPOL2,
        'TALLO_FBI': FBI_TALLO_NOPOL2,
    }
    ASSETS_MAP = {
        'JAB_FBI': FBI_ASSETS, 'JAB_KLS': KLS_ASSETS,
        'SDA_HCI': HCI_SDA_ASSETS, 'SDA_AHI': AHI_SDA_ASSETS, 'SDA_FBI': FBI_SDA_ASSETS,
        'TAMORA_HCI': 15, 'TAMORA_AHI': 10, 'TAMORA_FBI': 2, 'TAMORA_KLS': 2,
        'TALLO_HCI': 14, 'TALLO_AHI': 6, 'TALLO_FBI': 1,
    }
    fbi_kls_map = compute_fbi_kls_util_by_date(all_rows)
    # Build per-BU ritase
    HOLIDAYS_2026 = {
        '2026-01-01','2026-01-16','2026-02-17','2026-03-19',
        '2026-03-21','2026-03-22','2026-04-03','2026-04-05',
        '2026-05-01','2026-05-14','2026-05-27','2026-05-31',
        '2026-06-01','2026-06-16','2026-08-17','2026-08-25','2026-12-25',
    }
    KLS_CUTI = {
        '2026-03-20','2026-03-23','2026-03-24',
        '2026-06-02','2026-06-03','2026-06-04','2026-06-05','2026-06-08',
    }
    KLS_EXCLUDE = HOLIDAYS_2026 | KLS_CUTI
    fbi_buckets = defaultdict(lambda: {'lc': set(), 'nopol': set(), 'drvid': set(), 'crewid': set()})
    for r in all_rows:
        date  = r.get('date')
        if not date: continue
        if (r.get('td') or '').lower() == 'satelite': continue
        nopol = (r.get('nopol') or '').strip().upper()
        bu = None
        for _bu, _nopols in ALL_NOPOL_MAP.items():
            if nopol in _nopols:
                bu = _bu; break
        if not bu: continue
        try:
            dow = datetime.date.fromisoformat(date).weekday()
        except: continue
        if bu in ('JAB_FBI','SDA_FBI','SDA_HCI','SDA_AHI'):
            if dow == 6: continue
            if date in HOLIDAYS_2026: continue
        elif bu == 'JAB_KLS':
            if dow >= 5: continue
            if date in KLS_EXCLUDE: continue
        lc = r.get('lc',''); drvid = r.get('drvId',''); crewid = r.get('crewId','')
        if lc:     fbi_buckets[(bu,date)]['lc'].add(lc)
        if nopol:  fbi_buckets[(bu,date)]['nopol'].add(nopol)
        if drvid:  fbi_buckets[(bu,date)]['drvid'].add(drvid)
        if crewid: fbi_buckets[(bu,date)]['crewid'].add(crewid)

    fbi_ritase = {}
    for (bu, date), v in fbi_buckets.items():
        lc_cnt = len(v['lc']); np_cnt = len(v['nopol']); dr_cnt = len(v['drvid'])
        fbi_ritase[(bu,date)] = {
            'ritase_armada': round(lc_cnt/np_cnt,4) if np_cnt>0 else None,
            'ritase_mpp':    round(lc_cnt/dr_cnt,4) if dr_cnt>0 else None,
        }

    for (bu, date), v in fbi_kls_map.items():
        assets = ASSETS_MAP.get(bu, 0)
        nopol_cnt = v['nopol_aktual']
        crew      = v.get('crew_aktual', 0)
        # JAB_FBI/JAB_KLS: pakai hasil pooled asset-owner dari compute_ritase_by_site_date
        # (lebih akurat, udah termasuk cross-attribution HCI<->AHI<->FBI<->KLS).
        # BU lain (SDA_*, TAMORA_*, TALLO_*) tetap pakai fbi_ritase (hardcoded nopol list, belum direfactor).
        if bu in ('JAB_FBI', 'JAB_KLS'):
            rit = ritase_map.get((bu, date)) or fbi_ritase.get((bu, date), {})
        else:
            rit = fbi_ritase.get((bu, date), {})
        util_rows.append({
            'site':          bu,
            'date':          date,
            'drv_plan':      v['drv_plan'],
            'drv_aktual':    v['drv_aktual'],
            'ast_plan':      crew if bu == 'JAB_KLS' else None,  # plan = aktual
            'ast_aktual':    crew if bu == 'JAB_KLS' else None,
            'arm_assets':    assets,
            'arm_avail':     nopol_cnt,
            'arm_util':      nopol_cnt,
            'ritase_armada': rit.get('ritase_armada'),
            'ritase_mpp':    rit.get('ritase_mpp'),
        })
    bu_counts = {}
    for k in fbi_kls_map: bu_counts[k[0]] = bu_counts.get(k[0],0)+1
    print(f"  + synthetic util rows: {bu_counts}")

    with open(util_path, 'w', encoding='utf-8') as f:
        json.dump({"timestamp": timestamp, "rows": util_rows}, f, ensure_ascii=False, separators=(',',':'))
    print(f"data_utilisasi.json: {os.path.getsize(util_path)/1024:.1f} KB, {len(util_rows)} rows")

    # Build HTML
    with open(tpl_path, 'r', encoding='utf-8') as f:
        html = f.read()
    html = html.replace('{{BUILD_TIMESTAMP}}', timestamp)
    html = html.replace('{{BUILD_DATE}}', now_wib.strftime('%Y-%m-%d'))
    html = html.replace('// {{EMBEDDED_DATA}}', '')

    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"Dashboard built: {out_path}")


if __name__ == '__main__':
    build()
