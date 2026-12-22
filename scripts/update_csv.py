"""
Tarik data absensi Driver & Asst Driver dari Google Sheets -> CSV per site.

- Membaca SEMUA tab yang namanya ada di SHEETS (berdasarkan nama tab, bukan GID).
- Normalisasi supaya dashboard tidak perlu menebak format:
    * ABSEN_DATE -> YYYY-MM-DD (handle '2026-09-01', '9/19/2026', maupun serial number Sheets)
    * TIME ABSEN IN/OUT, FINGER_TIME -> HH:MM:SS
    * JOBDESK -> 'DRIVER' / 'ASST DRIVER'
    * Tambah kolom SITE (nama tab)
- Output: data/<FILE>.csv + data/meta.json (waktu update & jumlah baris)
"""
import datetime as dt
import json
import os
import re

import gspread
import pandas as pd
from google.oauth2.service_account import Credentials

SPREADSHEET_ID = "1YKyOA-J7HpnUVfUSmOyxcgFLAJqi-6TPXIWi8Q0-nG8"

# nama tab di Sheets -> nama file CSV
SHEETS = {
    "NDC Jababeka": "NDC_JABABEKA.csv",
    "NDC Cikupa": "NDC_CIKUPA.csv",
    "NDC Sidoarjo": "NDC_SIDOARJO.csv",
    "RDC Tallo": "RDC_TALLO.csv",
}

# Kode ROSTER -> DESCRIPTION, dipakai kalau kolom DESCRIPTION kosong (mis. tab RDC Tallo)
ROSTER_STATUS = {
    "O": "OFF", "OFF": "OFF", "SHOFF": "OFF",
    "AL": "Cuti Tahunan", "CT": "Cuti Tahunan", "CM": "Cuti Menikah", "CB": "Cuti Bersalin",
    "SD": "Sakit dengan Surat Dokter", "S": "Sakit tanpa Surat Dokter", "SK": "Sakit tanpa Surat Dokter",
    "I": "Ijin 1 Hari (Pribadi)", "IJ": "Ijin 1 Hari (Pribadi)", "IZ": "Ijin 1 Hari (Pribadi)",
    "M": "Mangkir", "MK": "Mangkir", "A": "Mangkir", "ALPA": "Mangkir",
    "LK": "Dinas/Tgs Luar Kota (Perdin)", "DL": "Dinas/Tgs Luar Kota (Perdin)", "DK": "Dinas/Tgs Dalam Kota",
    "PERDIN": "Dinas/Tgs Luar Kota (Perdin)", "DINAS": "Dinas/Tgs Luar Kota (Perdin)",
    "CUTI": "Cuti Tahunan", "SAKIT": "Sakit tanpa Surat Dokter", "IZIN": "Ijin 1 Hari (Pribadi)", "IJIN": "Ijin 1 Hari (Pribadi)",
    "MANGKIR": "Mangkir", "ALPHA": "Mangkir",
}
# judul kolom lain yang dipakai tab site tertentu -> judul standar
COL_ALIAS = {
    "ROSTER ACTUAL": "ROSTER", "ROSTER AKTUAL": "ROSTER", "KETERANGAN": "DESCRIPTION", "EMP ID": "NIK",
    "EMP NAME": "NAMA", "JOB TTL NAME": "JOBDESK", "BU": "FACILITY", "DATE": "ABSEN_DATE",
    "CHECK IN": "TIME ABSEN IN", "CHECK OUT": "TIME ABSEN OUT", "SCHEDULE": "ROSTER PEOPLEPRO",
}
# Tab yang datanya lebih lengkap di file sumber site sendiri: dibaca langsung dari sana
# (Keterangan + status radius). Kalau file sumber tidak bisa dibuka, pakai tab di sheet master.
SOURCES = {
    "RDC Tallo": {
        "id": "161VFS8gaLSB9Ja48fgHczxTkgFFqwGIEVls4yJVtLj8",
        "tab": "Data Kehadiran",          # dicocokkan sebagai awalan nama tab (mis. 'Data Kehadiran_RDC Makassar')
        "tab_prefer": "Makassar",
        "cols": {"Date": "ABSEN_DATE", "Emp ID": "NIK", "Emp Name": "NAMA", "Job Ttl Name": "JOBDESK",
                 "BU": "FACILITY", "Check In": "TIME ABSEN IN", "Check Out": "TIME ABSEN OUT",
                 "Schedule": "ROSTER", "Keterangan": "DESCRIPTION"},
        "radius_tab": "MSSCicoList",       # awalan (mis. 'MSSCicoList_Makassar')
        "leave_tab": "Pengajuan",          # pengajuan cuti/sakit/perdin yang APPROVED -> isi Keterangan yang kosong
    },
}
SRC_INFO = {}  # status pembacaan file sumber -> ditulis ke meta.json
SHIFT_RE = re.compile(r"^\s*(\S+)\s+(\d{1,2}:\d{2})\s*-\s*(\d{1,2}:\d{2})")

COLUMNS = [
    "NIK", "NAMA", "JOBDESK", "FACILITY", "ABSEN_DATE", "ROSTER", "FINGER_TIME",
    "ROSTER PEOPLEPRO", "TIME ABSEN IN", "TIME ABSEN OUT", "ABSEN IN", "ABSEN OUT",
    "DESCRIPTION",
]

SHEETS_EPOCH = dt.date(1899, 12, 30)


def norm_date(v):
    if v in (None, ""):
        return ""
    if isinstance(v, (int, float)):
        return (SHEETS_EPOCH + dt.timedelta(days=int(v))).isoformat()
    s = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        y, mo, d = map(int, m.groups())
        return dt.date(y, mo, d).isoformat()
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})", s)  # format sheet Cikupa: M/D/YYYY
    if m:
        mo, d, y = map(int, m.groups())
        if mo > 12:  # jaga-jaga kalau ternyata D/M/YYYY
            mo, d = d, mo
        return dt.date(y, mo, d).isoformat()
    for fmt in ("%d %b %Y", "%d %B %Y", "%d-%b-%Y"):  # format tab Tallo: '01 Oct 2026'
        try:
            return dt.datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            pass
    return s


def norm_time(v):
    if v in (None, ""):
        return ""
    if isinstance(v, (int, float)):
        secs = round((float(v) % 1) * 86400)
        return f"{secs // 3600:02d}:{secs % 3600 // 60:02d}:{secs % 60:02d}"
    s = str(v).strip()
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?", s)
    if m:
        h, mi, se, ap = int(m.group(1)), m.group(2), m.group(3) or "00", (m.group(4) or "").upper()
        if ap == "PM" and h < 12:
            h += 12
        elif ap == "AM" and h == 12:
            h = 0
        return f"{h:02d}:{mi}:{se}"
    return s


def alias_cols(df):
    up = [str(c).strip().upper() for c in df.columns]
    # tab yang punya ROSTER (rencana) + ROSTER ACTUAL (realisasi): realisasi dipakai, rencana jadi cadangan
    if "ROSTER ACTUAL" in up or "ROSTER AKTUAL" in up:
        df.columns = ["ROSTER_PLAN" if u == "ROSTER" else c for u, c in zip(up, df.columns)]
    df.columns = [COL_ALIAS.get(str(c).strip().upper(), str(c).strip()) for c in df.columns]
    if "ROSTER_PLAN" in df.columns and "ROSTER" in df.columns:
        r = df["ROSTER"].astype(str).str.strip()
        df["ROSTER"] = df["ROSTER"].where(~r.isin(["", "nan", "None"]), df["ROSTER_PLAN"])
    return df


def dedup_cols(df, title):
    """Kolom dengan nama sama (mis. admin menambah kolom ABSEN IN kedua) digabung:
    pakai kolom pertama, sel yang kosong diisi dari kolom berikutnya. Kolom tanpa judul dibuang.
    Kolom lain TIDAK disentuh (tipe aslinya dipertahankan supaya tanggal/jam serial tetap ternormalisasi)."""
    df = df.loc[:, [str(c).strip() != "" for c in df.columns]]
    cols = list(df.columns)
    dup = sorted({c for c in cols if cols.count(c) > 1})
    if not dup:
        return df
    print(f"  {title}: kolom dobel digabung -> {dup}")
    SRC_INFO.setdefault(title, {})["duplicate_columns"] = dup
    keep = []
    seen = set()
    merged = {}
    for k, c in enumerate(cols):
        if c in dup:
            if c in seen:
                continue
            seen.add(c)
            block = df.iloc[:, [i for i, x in enumerate(cols) if x == c]]
            col = block.iloc[:, 0]
            for t in range(1, block.shape[1]):
                nxt = block.iloc[:, t]
                empty = col.isna() | (col.astype(str).str.strip().isin(["", "nan", "None"]))
                col = col.where(~empty, nxt)
            merged[c] = col
        keep.append(k)
    out = df.iloc[:, keep].copy()
    out.columns = [cols[k] for k in keep]
    for c, v in merged.items():
        out[c] = v.values
    return out


def fix_drag_nik(df, title):
    """NIK yang ikut naik karena sel ditarik (drag-fill) di Google Sheets: nama sama, NIK berurutan
    (E02089, E02090, ...), tanggal tidak tumpang tindih -> semua disatukan ke NIK yang paling banyak barisnya."""
    import re as _re
    if "NIK" not in df.columns or "NAMA" not in df.columns:
        return df
    nm = df["NAMA"].astype(str).str.strip().str.upper()
    nik = df["NIK"].astype(str).str.strip()
    fixes = {}
    for name, idx in df.groupby(nm).groups.items():
        ks = nik.loc[idx]
        if ks.nunique() < 2 or not name or name == "NAN":
            continue
        cnt = ks.value_counts()
        parts = {k: _re.match(r"^(\D*)(\d+)$", k) for k in cnt.index}
        if not all(parts.values()) or len({m.group(1) for m in parts.values()}) != 1:
            continue
        nums = sorted(int(m.group(2)) for m in parts.values())
        main0 = cnt.index[0]
        small = all(cnt[k] <= 2 for k in cnt.index if k != main0)   # NIK "liar" cuma muncul 1-2 hari
        if nums[-1] - nums[0] != len(nums) - 1 and not (small and nums[-1] - nums[0] <= 50):
            continue                                       # harus berurutan, atau NIK lain hanya 1-2 hari & berdekatan
        dates = df.loc[idx, "ABSEN_DATE"].astype(str)
        if dates.duplicated().any():                      # tanggal dobel = kemungkinan dua orang berbeda
            continue
        main = sorted(cnt.index, key=lambda k: (-cnt[k], int(parts[k].group(2))))[0]
        for k in cnt.index:
            if k != main:
                fixes[k] = main
        df.loc[idx, "NIK"] = main
    if fixes:
        print(f"  {title}: {len(fixes)} NIK hasil drag-fill disatukan ({len(set(fixes.values()))} orang)")
        SRC_INFO.setdefault(title, {})["nik_dragfill"] = {"fixed_nik": len(fixes), "people": sorted(set(fixes.values()))}
    return df


def fix_layout(df, title):
    """Samakan tab yang formatnya beda (mis. RDC Tallo) dengan format NDC."""
    for c in COLUMNS:
        if c not in df.columns:
            df[c] = ""
    df[COLUMNS] = df[COLUMNS].fillna("").astype(str).replace({"nan": "", "None": ""})
    # ROSTER berisi 'M0047 08:50 - 16:30' & ROSTER PEOPLEPRO kosong -> pecah jadi kode + teks PeoplePro
    m = df["ROSTER"].str.extract(SHIFT_RE)
    split = m[0].notna() & (df["ROSTER PEOPLEPRO"].str.strip() == "")
    df.loc[split, "ROSTER PEOPLEPRO"] = df.loc[split, "ROSTER"].str.strip()
    df.loc[split, "ROSTER"] = m.loc[split, 0]
    # hari berstatus Mutasi = orang sudah pindah site -> bukan hari kerja di site ini
    mut = df["ROSTER"].str.strip().str.upper().eq("MUTASI") | df["DESCRIPTION"].str.strip().str.upper().str.startswith("MUTASI")
    if mut.any():
        print(f"  {title}: {int(mut.sum())} baris Mutasi dikeluarkan")
        df = df[~mut].copy()
    # FACILITY hanya BU ('HCI') -> tambah lokasi dari nama tab ('HCI TALLO')
    city = title.split()[-1].upper()
    one = df["FACILITY"].str.strip().str.match(r"^\S+$")
    df.loc[one, "FACILITY"] = df.loc[one, "FACILITY"].str.strip().str.upper() + " " + city
    # DESCRIPTION kosong -> dari kode roster, atau 'Hadir' kalau ada jam absen
    empty = df["DESCRIPTION"].str.strip() == ""
    code = df["ROSTER"].str.strip().str.upper()
    has_time = (df["TIME ABSEN IN"].str.strip() != "") | (df["TIME ABSEN OUT"].str.strip() != "")
    from_code = code.map(ROSTER_STATUS)
    desc = from_code.where(from_code.notna(), "")
    desc = desc.where(~((desc == "") & has_time), "Hadir")
    df.loc[empty, "DESCRIPTION"] = desc[empty]
    left = df.loc[empty & (df["DESCRIPTION"] == ""), "ROSTER"].value_counts().head(15)
    if len(left):
        print(f"  {title}: kode roster tanpa status & tanpa jam (jadi 'tanpa keterangan'): {left.to_dict()}")
    return df


def norm_jobdesk(v):
    s = str(v).strip().upper()
    if "ASS" in s or "KERNET" in s or "HELPER" in s:  # 'ASST TO DRIVER', 'ASS DRIVER', 'KERNET' (Tamora)
        return "ASST DRIVER"
    if "DRIVER" in s:
        return "DRIVER"
    return s


def read_source(gc, title):
    """Baca data site dari file sumbernya (lebih lengkap). None kalau gagal."""
    src = SOURCES[title]
    try:
        sh = gc.open_by_key(src["id"])
        titles = [w.title for w in sh.worksheets()]
        def pick(prefix, prefer=None):
            if prefix in titles: return prefix
            c = [t for t in titles if t.lower().startswith(prefix.lower())]
            if prefer: c = sorted(c, key=lambda t: prefer.lower() not in t.lower())
            if not c: raise ValueError(f"tab '{prefix}*' tidak ditemukan, tab yang ada: {titles}")
            return c[0]
        tab = pick(src["tab"], src.get("tab_prefer"))
        print(f"  {title}: tab sumber = '{tab}'")
        SRC_INFO[title] = {"status": "ok", "tab": tab}
        rows = sh.worksheet(tab).get_all_values(
            value_render_option="UNFORMATTED_VALUE", date_time_render_option="SERIAL_NUMBER")
        hi = next(i for i, r in enumerate(rows) if "Emp ID" in [str(x).strip() for x in r])
        header = [str(h).strip() for h in rows[hi]]
        df = pd.DataFrame(rows[hi + 1:], columns=header)
        df = df[[c for c in src["cols"] if c in df.columns]].rename(columns=src["cols"])
        df = df[df["NIK"].astype(str).str.strip() != ""].copy()
        df["ABSEN_DATE"] = df["ABSEN_DATE"].map(norm_date)
        df["NIK"] = df["NIK"].astype(str).str.strip()
        # status radius dari log absen (MSSCicoList): InRadius In / Out = T/F
        if src.get("radius_tab"):
            try:
                rr = sh.worksheet(pick(src["radius_tab"], src.get("tab_prefer"))).get_all_values(
                    value_render_option="UNFORMATTED_VALUE", date_time_render_option="SERIAL_NUMBER")
                rad = pd.DataFrame(rr[1:], columns=[str(h).strip() for h in rr[0]])
                rad = rad[["Emp ID", "Date", "InRadius In", "InRadius Out"]].copy()
                rad["NIK"] = rad["Emp ID"].astype(str).str.strip()
                rad["ABSEN_DATE"] = rad["Date"].map(norm_date)
                rad = rad.drop_duplicates(["NIK", "ABSEN_DATE"])
                lab = lambda v, kind: "" if str(v).strip() == "" else (
                    f"{kind} (In Radius)" if str(v).strip().upper() in ("T", "TRUE") else f"{kind} (Out Radius)")
                rad["ABSEN IN"] = rad["InRadius In"].map(lambda v: lab(v, "Hadir"))
                rad["ABSEN OUT"] = rad["InRadius Out"].map(lambda v: lab(v, "Out"))
                df = df.merge(rad[["NIK", "ABSEN_DATE", "ABSEN IN", "ABSEN OUT"]], on=["NIK", "ABSEN_DATE"], how="left")
            except Exception as e:  # noqa: BLE001
                print(f"  {title}: status radius tidak terbaca ({e})")
        # pengajuan approved (cuti/sakit/izin/perdin) -> isi Keterangan yang masih kosong
        if src.get("leave_tab") and src["leave_tab"] in titles:
            try:
                lv = sh.worksheet(src["leave_tab"]).get_all_values(
                    value_render_option="UNFORMATTED_VALUE", date_time_render_option="SERIAL_NUMBER")
                lv = pd.DataFrame(lv[1:], columns=[str(h).strip() for h in lv[0]])
                lv = lv[lv["Status"].astype(str).str.strip().str.upper() == "APPROVED"].copy()
                lv["NIK"] = lv["Employee Code"].astype(str).str.strip()
                lv["ABSEN_DATE"] = lv["Leave Date"].map(norm_date)
                lv = lv.drop_duplicates(["NIK", "ABSEN_DATE"], keep="last").set_index(["NIK", "ABSEN_DATE"])["Leave Type"]
                key = list(zip(df["NIK"], df["ABSEN_DATE"]))
                fill = pd.Series([lv.get(k, "") for k in key], index=df.index).astype(str)
                empty = df["DESCRIPTION"].astype(str).str.strip() == ""
                has_t = (df["TIME ABSEN IN"].astype(str).str.strip() != "") & (df["TIME ABSEN IN"].astype(str) != "nan")
                use = empty & (fill != "") & (~has_t | fill.str.contains("Dinas|Perdin", case=False))
                df.loc[use, "DESCRIPTION"] = fill[use]
                SRC_INFO[title].update(leave_approved=int(len(lv)), leave_filled=int(use.sum()))
                print(f"  {title}: {len(lv)} pengajuan approved, {int(use.sum())} hari diisi dari tab {src['leave_tab']}")
            except Exception as e:  # noqa: BLE001
                print(f"  {title}: tab pengajuan tidak terbaca ({e})")
        ket = (df["DESCRIPTION"].astype(str).str.strip() != "").sum()
        SRC_INFO[title].update(rows=int(len(df)), with_keterangan=int(ket))
        print(f"  {title}: dibaca dari file sumber ({len(df)} baris, {ket} dengan Keterangan)")
        return df
    except Exception as e:  # noqa: BLE001
        print(f"  {title}: file sumber tidak bisa dibuka ({e}) -> pakai tab di sheet master")
        SRC_INFO[title] = {"status": "fallback", "error": str(e)[:300]}
        return None


def main():
    creds = Credentials.from_service_account_info(
        json.loads(os.environ["GOOGLE_CREDENTIALS"]),
        scopes=[
            "https://www.googleapis.com/auth/spreadsheets.readonly",
            "https://www.googleapis.com/auth/drive.readonly",
        ],
    )
    book = gspread.authorize(creds).open_by_key(SPREADSHEET_ID)
    all_niks, min_date = set(), "9999"
    meta = {"updated_at": dt.datetime.now(dt.timezone(dt.timedelta(hours=7))).isoformat(timespec="minutes"), "files": {}}

    gc = gspread.authorize(creds)
    # tab baru site lain (mis. Tamora) ikut otomatis kalau namanya mengandung nama site yang dikenal
    titles = [w.title for w in book.worksheets()]
    meta["tabs"] = titles
    for t in titles:
        if "tamora" in t.lower() and t not in SHEETS:
            SHEETS[t] = "RDC_TAMORA.csv" if "RDC_TAMORA.csv" not in SHEETS.values() else f"RDC_TAMORA_{len(SHEETS)}.csv"
            print(f"  tab baru ditemukan: '{t}' -> {SHEETS[t]}")
    for title, fname in SHEETS.items():
        df = read_source(gc, title) if title in SOURCES else None
        ws = book.worksheet(title)
        rows = ws.get_all_values(
            value_render_option="UNFORMATTED_VALUE",
            date_time_render_option="SERIAL_NUMBER",
        )
        # baris judul = baris pertama (dari 10 teratas) yang punya kolom NIK / Emp ID
        hi = next((i for i, r in enumerate(rows[:10]) if any(str(x).strip().upper() in ("NIK", "EMP ID") for x in r)), 0)
        header = [str(h).strip() for h in rows[hi]]
        meta.setdefault("headers", {})[title] = header
        if "ROSTER ACTUAL" in [h.upper() for h in header]:   # cek isi kolom realisasi roster
            raw = pd.DataFrame(rows[hi + 1:], columns=header)
            ra = raw.loc[:, [h.upper() == "ROSTER ACTUAL" for h in header]].iloc[:, 0].astype(str).str.strip()
            rp = raw.loc[:, [h.upper() == "ROSTER" for h in header]].iloc[:, 0].astype(str).str.strip()
            meta.setdefault("roster_actual", {})[title] = {
                "actual_values": ra.value_counts().head(25).to_dict(),
                "actual_empty_plan_values": rp[ra.isin(["", "nan"])].value_counts().head(10).to_dict(),
                "n_rows": int(len(raw)), "n_actual_filled": int((~ra.isin(["", "nan"])).sum())}
            col = lambda n: raw.loc[:, [h.upper() == n for h in header]].iloc[:, 0].astype(str).str.strip() if n in [h.upper() for h in header] else pd.Series("", index=raw.index)
            nod = col("DESCRIPTION").isin(["", "nan"]) & col("TIME ABSEN IN").isin(["", "nan"]) & col("TIME ABSEN OUT").isin(["", "nan"])
            meta["roster_actual"][title]["no_desc_no_time"] = {
                "actual": (ra[nod].replace({"": "(kosong)", "nan": "(kosong)"})).value_counts().head(15).to_dict(),
                "sample": raw.loc[nod, [h for h in header if h.upper() in ("NAMA", "ABSEN_DATE", "ROSTER", "ROSTER ACTUAL")]].head(12).astype(str).values.tolist()}
        master = dedup_cols(alias_cols(pd.DataFrame(rows[hi + 1:], columns=header)), title)
        if df is None:
            df = master
        elif "DESCRIPTION" in master.columns:
            # Keterangan kosong di file sumber -> pakai DESCRIPTION dari tab master (diisi admin pusat)
            m = master[["NIK", "ABSEN_DATE", "DESCRIPTION"]].copy()
            m["NIK"] = m["NIK"].astype(str).str.strip()
            m["ABSEN_DATE"] = m["ABSEN_DATE"].map(norm_date)
            m["DESCRIPTION"] = m["DESCRIPTION"].astype(str).str.strip()
            m = m[m["DESCRIPTION"] != ""].drop_duplicates(["NIK", "ABSEN_DATE"], keep="last")
            mp = dict(zip(zip(m["NIK"], m["ABSEN_DATE"]), m["DESCRIPTION"]))
            fill = pd.Series([mp.get(k, "") for k in zip(df["NIK"], df["ABSEN_DATE"])], index=df.index)
            empty = df["DESCRIPTION"].astype(str).str.strip().isin(["", "nan"])
            use = empty & (fill != "")
            df.loc[use, "DESCRIPTION"] = fill[use]
            diff = (~empty) & (fill != "") & (df["DESCRIPTION"].astype(str).str.strip().str.lower() != fill.str.lower())
            SRC_INFO.setdefault(title, {}).update(master_desc=int(len(m)), master_filled=int(use.sum()), master_conflict=int(diff.sum()))
            print(f"  {title}: {int(use.sum())} Keterangan kosong diisi dari DESCRIPTION tab master ({int(diff.sum())} beda isi, dipakai versi file sumber)")
        df = dedup_cols(df, title)
        df = fix_drag_nik(df, title)
        for c in COLUMNS:
            if c not in df.columns:
                df[c] = ""
        df = df[COLUMNS].copy()
        df = df[df["NIK"].astype(str).str.strip() != ""]

        df["ABSEN_DATE"] = df["ABSEN_DATE"].map(norm_date)
        for c in ["FINGER_TIME", "TIME ABSEN IN", "TIME ABSEN OUT"]:
            df[c] = df[c].map(norm_time)
        df["JOBDESK"] = df["JOBDESK"].map(norm_jobdesk)
        df = fix_layout(df, title)
        df["NIK"] = df["NIK"].astype(str).str.strip()
        df.insert(0, "SITE", title)

        all_niks |= set(df["NIK"].map(norm_nik))
        min_date = min(min_date, df["ABSEN_DATE"].min())
        df.to_csv(f"data/{fname}", index=False)
        meta["files"][fname] = len(df)
        print(f"OK {fname}: {len(df)} baris")

    meta["variable_income"] = sync_variable_income(all_niks, min_date)
    meta["lc"] = sync_lc(gc, min_date)
    meta["sources"] = SRC_INFO

    with open("data/meta.json", "w") as f:
        json.dump(meta, f, indent=2)
    print("Selesai.")


# ── Data OT approved & insentif dari dashboard Variable Income (repo partner) ──
VI_URL = "https://raw.githubusercontent.com/rahmatpambudi-dot/variable-income/main/dashboard_variable_income.html"


def norm_nik(n):
    """Sama dengan normalize_nik() di repo Variable Income."""
    n = str(n).strip()
    try:
        return str(int(n))
    except ValueError:
        return n.upper()


def sync_variable_income(niks=None, min_date=""):
    """Ambil DRIVERS dari dashboard Variable Income -> data/VI_DAILY.csv.
    Hanya jam OT approved & tanda insentif (tanpa rupiah). Kalau gagal, file lama dipertahankan."""
    import urllib.request
    try:
        with urllib.request.urlopen(VI_URL, timeout=60) as r:
            html = r.read().decode("utf-8")
        drivers = json.loads(re.search(r"const DRIVERS=(\[.*?\]);", html, re.S).group(1))
        upd = re.search(r"Update: ([^<\"]+)", html)
    except Exception as e:  # noqa: BLE001
        print(f"WARN Variable Income tidak bisa diambil: {e}")
        return {"status": "gagal", "error": str(e)[:200]}

    rows = {}
    for d in drivers:
        nik = norm_nik(d.get("nik", ""))
        for date, v in (d.get("dates") or {}).items():
            k = (nik, date)
            rows.setdefault(k, [0.0, 0])[0] += float(v.get("hours") or 0)
        for date, v in (d.get("ins_dates") or {}).items():
            if (v or 0) > 0:
                rows.setdefault((nik, date), [0.0, 0])[1] = 1
    site = {norm_nik(d["nik"]): (d.get("site", ""), d.get("bu", "")) for d in drivers}
    out = pd.DataFrame(
        [(n, dt_, round(h, 2), i, *site.get(n, ("", ""))) for (n, dt_), (h, i) in rows.items()],
        columns=["NIK_N", "DATE", "OT_HOURS", "INSENTIF", "VI_SITE", "VI_BU"],
    ).sort_values(["DATE", "NIK_N"])
    if niks:  # cukup NIK & periode yang ada di data absensi
        out = out[out.NIK_N.isin(niks) & (out.DATE >= min_date)]
        site = {n: v for n, v in site.items() if n in niks}
    # daftar site per NIK (dipakai untuk override site, mis. JAKARTA (KLS))
    pd.DataFrame([(n, s, b) for n, (s, b) in site.items()], columns=["NIK_N", "VI_SITE", "VI_BU"]).to_csv(
        "data/VI_PERSONEL.csv", index=False)
    out.to_csv("data/VI_DAILY.csv", index=False)
    ot_dates = out.loc[out.OT_HOURS > 0, "DATE"]
    ins_dates = out.loc[out.INSENTIF > 0, "DATE"]
    info = {
        "status": "ok",
        "update_label": upd.group(1).strip() if upd else "",
        "ot_until": ot_dates.max() if len(ot_dates) else "",
        "insentif_until": ins_dates.max() if len(ins_dates) else "",
        "rows": len(out),
    }
    print(f"OK VI_DAILY.csv: {len(out)} baris, OT s/d {info['ot_until']}, insentif s/d {info['insentif_until']}")
    return info



# ── Data LC pengiriman (MASTER LC NDC-RDC 2026) -> data/LC.csv ──
LC_ID = "1wumoDA8SrXmaEXRkI_2lNlvof9JVtsXceeE2qhLtb7A"
# nama tab di MASTER LC -> site di dashboard
LC_TABS = {
    "HCI JABABEKA": "Jababeka", "AHI JABABEKA": "Jababeka", "KLS JABABEKA": "Jababeka",
    "HCI CIKUPA": "Cikupa", "CORP SIDOARJO": "Sidoarjo", "CORP TALLO": "Tallo", "CORP TAMORA": "Tamora",
}
# kolom output -> nama kolom yang mungkin dipakai di sheet
LC_COLS = {
    "TRANSNO": ["LC", "TRANSNO"], "DATE": ["Delivery Date", "PLANDELIVERYDATE"], "NOPOL": ["Nopol", "NOPOL"],
    "ARMADA": ["Type Armada", "JENISARMADA"], "TYPE": ["Type"], "PENGIRIMAN": ["Type Delivery", "TYPEPENGIRIMAN"],
    "AREA": ["Area", "AREA"], "JALUR": ["Jalur"], "KATEGORI": ["Kategori"], "DO": ["DO", "TOTAL DO"], "DP": ["DP"],
    "CBM": ["CBM"], "OLF": ["OLF"], "TAT": ["TAT"], "DRIVER_ID": ["DriverId"], "CREW1_ID": ["Crew1Id"],
    "SHIP_AREA": ["Shipment Area"], "KEY": ["Key"], "DESTINATION": ["Destination"], "PULAU": ["Pulau"], "JARAK": ["Jarak"],
    # jam aktual armada keluar DC & kembali ke DC (kolom baru, nama dicocokkan longgar lewat LC_FUZZY)
    "COUT": ["Check Out Armada"], "CIN": ["Check In Armada", "Check In Armada Balik DC"],
}
# pencocokan longgar untuk kolom jam armada: semua kata harus ada di header, header berisi "SLA" diabaikan
LC_FUZZY = {
    "COUT": [["check out"], ["checkout"], ["keluar", "armada"], ["berangkat", "armada"]],
    "CIN": [["check in", "armada"], ["checkin", "armada"], ["check in", "balik"], ["check in", "dc"], ["kembali", "armada"], ["masuk", "armada"]],
}


def norm_clock(v, base_date):
    """Jam armada -> 'YYYY-MM-DD HH:MM'. Terima serial tanggal-jam, pecahan hari (jam saja) atau teks."""
    if v in (None, "") or not base_date:
        return ""
    try:
        if isinstance(v, (int, float)):
            f = float(v)
            if f >= 1:   # tanggal + jam
                return (dt.datetime(1899, 12, 30) + dt.timedelta(days=f)).strftime("%Y-%m-%d %H:%M")
            t = dt.datetime.fromisoformat(base_date) + dt.timedelta(days=f)   # jam saja -> tanggal kirim
            return t.strftime("%Y-%m-%d %H:%M")
        txt = str(v).strip()
        m = re.match(r"^(?:(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})\s+)?(\d{1,2})[:.](\d{2})", txt)
        if not m:
            return ""
        d, mo, y, hh, mm = m.groups()
        if d:
            y = int(y); y = y + 2000 if y < 100 else y
            day = dt.date(y, int(mo), int(d))
        else:
            day = dt.date.fromisoformat(base_date)
        return dt.datetime(day.year, day.month, day.day, int(hh), int(mm)).strftime("%Y-%m-%d %H:%M")
    except Exception:  # noqa: BLE001
        return ""


def norm_dt(v):
    """Serial Sheets / teks tanggal-jam -> 'YYYY-MM-DD HH:MM'."""
    if v in (None, ""):
        return ""
    if isinstance(v, (int, float)):
        t = dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))
        return t.strftime("%Y-%m-%d %H:%M")
    return str(v).strip()


def norm_lc_date(v):
    if isinstance(v, (int, float)):
        return norm_date(v)
    s = str(v or "").strip()
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2})(?!\d)", s)  # 10/23/26
    if m:
        mo, d, y = map(int, m.groups())
        return dt.date(2000 + y, mo, d).isoformat()
    return norm_date(s)


def sync_lc(gc, min_date=""):
    info = {"status": "error", "tabs": {}, "errors": []}
    try:
        sh = gc.open_by_key(LC_ID)
    except Exception as e:  # noqa: BLE001
        info["errors"].append(f"file tidak bisa dibuka: {e}")
        print(f"LC: file tidak bisa dibuka ({e})")
        return info
    frames = []
    titles = {w.title.strip().upper(): w for w in sh.worksheets()}
    for tab, site in LC_TABS.items():
        ws = titles.get(tab)
        if ws is None:
            info["errors"].append(f"tab {tab} tidak ada"); continue
        try:
            head = ws.get_values("1:5")
            hi = next(i for i, r in enumerate(head) if "DriverId" in [str(x).strip() for x in r])
            header = [re.sub(r"\s+", " ", str(x)).strip() for x in head[hi]]
            pos = {}
            for out, names in LC_COLS.items():
                for n in names:
                    if n in header:
                        pos[out] = header.index(n) + 1; break
            low = [h.lower() for h in header]
            for out, pats in LC_FUZZY.items():
                if out in pos:
                    continue
                for words in pats:
                    hit = [i for i, h in enumerate(low) if "sla" not in h and all(w in h for w in words) and (i + 1) not in pos.values()]
                    if hit:
                        pos[out] = hit[0] + 1; break
            letter = lambda c: re.sub(r"\d", "", gspread.utils.rowcol_to_a1(1, c))
            ranges = [f"{letter(c)}{hi + 2}:{letter(c)}" for c in pos.values()]
            vals = ws.batch_get(ranges, value_render_option="UNFORMATTED_VALUE", date_time_render_option="SERIAL_NUMBER")
            n = max((len(v) for v in vals), default=0)
            data = {}
            for out, v in zip(pos.keys(), vals):
                col = [(r[0] if r else "") for r in v] + [""] * (n - len(v))
                data[out] = col
            df = pd.DataFrame(data)
            for c in LC_COLS:
                if c not in df.columns:
                    df[c] = ""
            df["DATE"] = df["DATE"].map(norm_lc_date)
            df["TAT"] = df["TAT"].map(lambda v: round(float(v) * 24, 2) if isinstance(v, (int, float)) and v else "")  # jam
            df["COUT"] = [norm_clock(v, d) for v, d in zip(df["COUT"], df["DATE"])]
            df["CIN"] = [norm_clock(v, d) for v, d in zip(df["CIN"], df["DATE"])]
            # jam kembali (jam saja) lebih awal dari jam keluar -> kembali keesokan harinya
            def _fix_cin(o, i):
                if o and i and i < o:
                    t = dt.datetime.fromisoformat(i) + dt.timedelta(days=1)
                    return t.strftime("%Y-%m-%d %H:%M") if (t - dt.datetime.fromisoformat(o)).total_seconds() < 86400 else i
                return i
            df["CIN"] = [_fix_cin(o, i) for o, i in zip(df["COUT"], df["CIN"])]
            for c in ["DRIVER_ID", "CREW1_ID", "TRANSNO", "NOPOL"]:
                df[c] = df[c].astype(str).str.strip().replace({"nan": "", "None": "", "-": "", "0": ""})
            total = len(df)
            df = df[(df["TRANSNO"] != "") & (df["DATE"] >= (min_date or "0")) & ((df["DRIVER_ID"] != "") | (df["CREW1_ID"] != ""))]
            df.insert(0, "SITE", site); df.insert(1, "TAB", tab)
            frames.append(df[["SITE", "TAB"] + list(LC_COLS)])
            info["tabs"][tab] = {"rows": total, "kept": len(df), "missing_cols": [c for c in LC_COLS if c not in pos],
                                 "armada_cols": {k: header[pos[k] - 1] for k in ("COUT", "CIN") if k in pos},
                                 "armada_filled": int(((df["COUT"] != "") & (df["CIN"] != "")).sum()), "header_row": hi + 1, "header": header[:80],
                                 "date_min": df["DATE"].min() if len(df) else "", "date_max": df["DATE"].max() if len(df) else ""}
            print(f"LC {tab}: {len(df)} dari {total} baris")
        except Exception as e:  # noqa: BLE001
            info["errors"].append(f"{tab}: {e}")
            print(f"LC {tab}: gagal ({e})")
    if frames:
        out = pd.concat(frames, ignore_index=True).drop_duplicates(["TRANSNO"])
        info["rows_all"] = len(out)
        # semua LC (dalam & luar kota) untuk analisa root cause kerja > 12 jam -> data/LC_ALL.csv
        full = out[["SITE", "TRANSNO", "DATE", "ARMADA", "PENGIRIMAN", "JALUR", "KATEGORI", "DO", "DP", "CBM", "TAT",
                    "DRIVER_ID", "CREW1_ID", "SHIP_AREA", "DESTINATION", "JARAK", "COUT", "CIN"]].copy()
        for c in ["DO", "DP", "CBM", "JARAK", "TAT"]:
            full[c] = pd.to_numeric(full[c], errors="coerce").round(1)
        full.loc[~full["TAT"].between(0.1, 48), "TAT"] = None        # TAT (jam) tidak wajar -> kosong
        full.loc[~full["JARAK"].between(1, 3000), "JARAK"] = None    # jarak (km) tidak wajar -> kosong
        full["SHIP_AREA"] = full["SHIP_AREA"].astype(str).str.upper().str.replace("DALAM KOTA", "D").str.replace("LUAR KOTA", "L")
        full.to_csv("data/LC_ALL.csv", index=False)
        info["rows_full"] = len(full)
        print(f"OK LC_ALL.csv: {len(full)} baris")
        # dashboard hanya memakai LC luar kota -> simpan yang luar kota & kolom yang dipakai saja (file kecil, dashboard cepat)
        out = out[out["SHIP_AREA"].astype(str).str.contains("luar kota", case=False, na=False)]
        out = out[["SITE", "TRANSNO", "DATE", "NOPOL", "ARMADA", "DESTINATION", "SHIP_AREA", "DRIVER_ID", "CREW1_ID"]]
        out.to_csv("data/LC.csv", index=False)
        info["status"] = "ok"; info["rows"] = len(out)
        print(f"OK LC.csv: {len(out)} baris")
    return info

if __name__ == "__main__":
    main()
