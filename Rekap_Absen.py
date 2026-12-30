import os
import re
import io
import pandas as pd
import streamlit as st
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import calendar
import datetime as dt
import gspread
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="Sistem Rekap & Database Absensi", layout="wide")
st.title("📊 Sistem Rekap & Database Absensi Online")

# ==============================================================================
# KONFIGURASI GOOGLE SHEETS MASTER DATABASE
# ==============================================================================
CREDENTIALS_FILE = "credentials.json"
DEFAULT_GSHEET_URL = "https://docs.google.com/spreadsheets/d/1zgvGZjd5hfV3fUqH9Ns9HQLLtttDzVJVvF8GTNWIwvI/edit?usp=sharing"

BULAN_ID = {
    1: "Januari", 2: "Februari", 3: "Maret", 4: "April",
    5: "Mei", 6: "Juni", 7: "Juli", 8: "Agustus",
    9: "September", 10: "Oktober", 11: "November", 12: "Desember"
}

BULAN_MAP_STR = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "mei": 5, "may": 5,
    "jun": 6, "jul": 7, "agu": 8, "agust": 8, "aug": 8,
    "sep": 9, "sept": 9, "okt": 10, "oct": 10, "nov": 11, "des": 12, "dec": 12
}

# Header kolom Google Sheets (A..M). Kolom H & I tetap di posisi lama agar tab lama tetap kompatibel;
# kolom keterangan (SPPD, Cuti, Izin) ditambahkan di J..L.
HEADER_GSHEET = [
    "No", "NIP", "Nama", "Total Masuk", "Efeketif Kerja",
    "Terlambat (Menit)", "Total Tidak Absen Pulang",
    "Presentase Kehadiran", "Presentase Jam Kerja",
    "SPPD", "Cuti", "Izin",
]
KOLOM_KET = ["SPPD", "Cuti", "Izin"]
MENIT_PER_HARI = 480.0


# ==============================================================================
# KONEKSI GOOGLE SHEETS (GSPREAD)
# ==============================================================================
def get_gsheet_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    if "gcp_service_account" in st.secrets:
        creds = Credentials.from_service_account_info(
            st.secrets["gcp_service_account"], scopes=scopes
        )
    else:
        creds = Credentials.from_service_account_file(
            CREDENTIALS_FILE, scopes=scopes
        )
    return gspread.authorize(creds)


@st.cache_data(ttl=60, show_spinner=False)
def ambil_daftar_tab_gsheet(gsheet_url):
    if not gsheet_url.strip():
        return []
    try:
        gc = get_gsheet_client()
        sh = gc.open_by_url(gsheet_url.strip())
        return [ws.title for ws in sh.worksheets()]
    except Exception:
        return []


# ==============================================================================
# HELPER ANGKA, PERSENTASE & PEMBACAAN TAB GOOGLE SHEETS
# ==============================================================================
def _ke_int(val):
    s = str(val).strip()
    if not s or s == "-":
        return 0
    if "%" in s:
        try:
            return int(round(float(s.replace("%", "").replace(",", ".").strip()) / 100.0))
        except ValueError:
            return 0
    try:
        return int(round(float(s.replace(",", "."))))
    except ValueError:
        return 0


def hitung_persen(masuk, efektif, telat):
    """Mengembalikan (presentase kehadiran, presentase jam kerja) dalam pecahan 0..1 (maks 100%)."""
    pct_hadir = min(masuk / efektif, 1.0) if efektif > 0 else 0.0
    total_menit = efektif * MENIT_PER_HARI
    pct_jam = max(0.0, (total_menit - telat) / total_menit) if total_menit > 0 else 0.0
    return pct_hadir, pct_jam


def ekstrak_periode_sort(nama_tab):
    nama_lower = nama_tab.lower()
    bulan_ditemukan = ""
    angka_bulan = 0
    for k, no_b in BULAN_MAP_STR.items():
        if k in nama_lower:
            bulan_ditemukan = BULAN_ID[no_b]
            angka_bulan = no_b
            break

    match_tahun = re.search(r"(\d{2,4})\b", nama_tab)
    tahun_ditemukan = ""
    angka_tahun = 0
    if match_tahun:
        thn = match_tahun.group(1)
        if len(thn) == 2:
            tahun_ditemukan = f"20{thn}"
            angka_tahun = int(f"20{thn}")
        elif len(thn) == 4:
            tahun_ditemukan = thn
            angka_tahun = int(thn)

    tampilan_bulan = f"{bulan_ditemukan} {tahun_ditemukan}".strip() if bulan_ditemukan else nama_tab
    return tampilan_bulan, angka_tahun, angka_bulan


KOLOM_DB = [
    "NIP", "Nama", "Total Masuk", "Efektif Hari Kerja", "Terlambat (Menit)",
    "Total Tidak Absen Pulang", "SPPD", "Cuti", "Izin",
]


def tab_ke_df(values):
    """
    Membaca isi 1 tab Google Sheets menjadi DataFrame standar (KOLOM_DB).
    - Tab format baru/menengah dibaca berdasarkan NAMA header (tidak bergantung posisi kolom).
    - Tab format lama tanpa header yang dikenali dibaca berdasarkan posisi kolom.
    - Total Masuk otomatis dibatasi maksimal sama dengan Efektif Hari Kerja (maks 100%).
    """
    if len(values) < 2:
        return pd.DataFrame(columns=KOLOM_DB)

    hdr = [str(h).strip().lower() for h in values[0]]

    def cari(match):
        for i, h in enumerate(hdr):
            if match(h):
                return i
        return None

    idx = {
        "NIP": cari(lambda h: h in ("nip", "no induk")),
        "Nama": cari(lambda h: h == "nama"),
        "Total Masuk": cari(lambda h: h.startswith("total masuk") or h == "hadir"),
        "Efektif Hari Kerja": cari(lambda h: "efeketif" in h or "efektif" in h or h == "total hari"),
        "Terlambat (Menit)": cari(lambda h: "terlambat" in h),
        "Total Tidak Absen Pulang": cari(lambda h: "tidak absen pulang" in h),
        "SPPD": cari(lambda h: h == "sppd"),
        "Cuti": cari(lambda h: h == "cuti"),
        "Izin": cari(lambda h: h in ("izin", "ijin")),
    }
    by_name = all(idx[k] is not None for k in ("NIP", "Nama", "Total Masuk", "Efektif Hari Kerja"))

    def ambil(row, i):
        return row[i] if i is not None and i < len(row) else "0"

    records = []
    for row in values[1:]:
        if len(row) < 4:
            continue
        if by_name:
            nip, nama = str(ambil(row, idx["NIP"])).strip(), str(ambil(row, idx["Nama"])).strip()
            rec = {k: _ke_int(ambil(row, idx[k])) for k in KOLOM_DB[2:]}
        else:  # format lama berbasis posisi kolom
            col0, col1 = str(row[0]).strip(), str(row[1]).strip()
            if col0.isdigit() and len(row) >= 6:
                nip, nama = col1, str(row[2]).strip()
                rec = {
                    "Total Masuk": _ke_int(row[3]), "Efektif Hari Kerja": _ke_int(row[4]),
                    "Terlambat (Menit)": _ke_int(row[5]) if len(row) > 5 else 0,
                    "Total Tidak Absen Pulang": _ke_int(row[6]) if len(row) > 6 else 0,
                }
            else:
                nip, nama = col0, col1
                rec = {"Total Masuk": _ke_int(row[2]), "Efektif Hari Kerja": _ke_int(row[3]),
                       "Terlambat (Menit)": 0, "Total Tidak Absen Pulang": 0}
            for k in KOLOM_KET:
                rec[k] = 0
        if not nip or nip.lower() in ("nip", "no induk"):
            continue
        if rec["Efektif Hari Kerja"] > 0:  # batas maksimal 100%
            rec["Total Masuk"] = min(rec["Total Masuk"], rec["Efektif Hari Kerja"])
        records.append({"NIP": nip, "Nama": nama, **rec})

    return pd.DataFrame(records, columns=KOLOM_DB)


@st.cache_data(ttl=600, show_spinner=False)
def muat_database(gsheet_url):
    """
    Membaca SELURUH tab di Google Sheets Master (di-cache 10 menit).
    Semua tab diambil dalam 1 permintaan API (batch) agar tidak kena limit 60 request/menit Google.
    """
    gc = get_gsheet_client()
    sh = gc.open_by_url(gsheet_url.strip())
    worksheets = sh.worksheets()
    ranges = ["'" + ws.title.replace("'", "''") + "'" for ws in worksheets]
    try:
        resp = sh.values_batch_get(ranges=ranges)
        value_ranges = resp.get("valueRanges", [])
    except gspread.exceptions.APIError as e:
        if "429" in str(e):
            raise RuntimeError("Kuota baca Google Sheets sedang penuh. Tunggu ±1 menit lalu coba lagi.")
        raise
    hasil = []
    for ws, vr in zip(worksheets, value_ranges):
        df = tab_ke_df(vr.get("values", []))
        label, thn, bln = ekstrak_periode_sort(ws.title)
        hasil.append({"tab": ws.title, "label": label, "tahun": thn, "bulan": bln, "df": df})
    hasil.sort(key=lambda x: (x["tahun"], x["bulan"]))
    return hasil


def tambah_kolom_persen(df):
    df = df.copy()
    pers = [hitung_persen(m, e, t) for m, e, t in
            zip(df["Total Masuk"], df["Efektif Hari Kerja"], df["Terlambat (Menit)"])]
    df["Presentase Kehadiran"] = [p[0] for p in pers]
    df["Presentase Jam Kerja"] = [p[1] for p in pers]
    return df


MODE_LENGKAPI = "Lengkapi Keterangan Saja (SPPD/Cuti/Izin)"


def lengkapi_keterangan_gsheet(gsheet_url, nama_tab, df_rekap):
    """
    Hanya mengisi kolom SPPD, Cuti, Izin pada tab yang SUDAH ada, untuk NIP yang cocok.
    Semua data lain (nama manual, total masuk, dll) dan baris pegawai yang tidak ada di file upload TIDAK diubah.
    Return: (jumlah_terisi, daftar NIP di upload yang tidak ada di tab)
    """
    gc = get_gsheet_client()
    sh = gc.open_by_url(gsheet_url)
    if nama_tab not in [w.title for w in sh.worksheets()]:
        raise ValueError(f"Tab '{nama_tab}' belum ada di Google Sheets. Mode ini hanya untuk tab yang sudah ada.")
    ws = sh.worksheet(nama_tab)
    vals = ws.get_all_values()
    if not vals:
        raise ValueError(f"Tab '{nama_tab}' kosong.")

    hdr = [str(h).strip() for h in vals[0]]
    hdr_l = [h.lower() for h in hdr]
    try:
        i_nip = next(i for i, h in enumerate(hdr_l) if h in ("nip", "no induk"))
    except StopIteration:
        raise ValueError("Kolom 'NIP' tidak ditemukan pada header tab ini.")

    # cari/siapkan kolom SPPD, Cuti, Izin (ditambah di sebelah kanan jika belum ada)
    kolom_idx = {}
    n_kol = len(hdr)
    for nm in KOLOM_KET:
        cocok = [i for i, h in enumerate(hdr_l) if h in (nm.lower(), "ijin" if nm == "Izin" else nm.lower())]
        if cocok:
            kolom_idx[nm] = cocok[0]
        else:
            kolom_idx[nm] = n_kol
            n_kol += 1
    if ws.col_count < n_kol:
        ws.resize(cols=n_kol)

    peta = df_rekap.assign(_nip=df_rekap["NIP"].astype(str).str.strip()).drop_duplicates("_nip").set_index("_nip")
    baris_data = vals[1:]
    terisi, nip_di_tab = 0, set()
    out = {nm: [] for nm in KOLOM_KET}
    for row in baris_data:
        nip = str(row[i_nip]).strip() if i_nip < len(row) else ""
        nip_di_tab.add(nip)
        cocok_baris = nip in peta.index
        terisi += int(cocok_baris)
        for nm in KOLOM_KET:
            ci = kolom_idx[nm]
            lama = row[ci] if ci < len(row) else ""
            if cocok_baris:
                out[nm].append([int(peta.at[nip, nm])])
            else:
                out[nm].append([_ke_int(lama) if str(lama).strip() != "" else ""])
    tidak_ada = [n for n in peta.index if n not in nip_di_tab]

    for nm in KOLOM_KET:
        ci = kolom_idx[nm] + 1
        kol = gspread.utils.rowcol_to_a1(1, ci)[:-1]
        ws.update(range_name=f"{kol}1", values=[[nm]], value_input_option="USER_ENTERED")
        if baris_data:
            ws.update(range_name=f"{kol}2:{kol}{len(baris_data) + 1}", values=out[nm], value_input_option="USER_ENTERED")
            ws.format(f"{kol}2:{kol}{len(baris_data) + 1}", {"numberFormat": {"type": "NUMBER", "pattern": "0"}})
        ws.format(f"{kol}1", {"textFormat": {"bold": True}, "horizontalAlignment": "CENTER"})
    return terisi, tidak_ada


def simpan_ke_gsheet(gsheet_url, nama_tab, df_rekap, mode_simpan="Timpa Semua (Gelondongan)"):
    """Menyimpan data ke Google Sheets: bisa timpa seluruh tab atau tambah/update per pegawai"""
    gc = get_gsheet_client()
    sh = gc.open_by_url(gsheet_url)

    kolom_simpan = [
        "NIP", "Nama", "Total Masuk", "Efektif Hari Kerja", "Terlambat (Menit)",
        "Total Tidak Absen Pulang", *KOLOM_KET,
    ]
    df_baru = df_rekap.rename(columns={"Efeketif Kerja": "Efektif Hari Kerja"})[kolom_simpan].copy()
    df_baru["NIP"] = df_baru["NIP"].astype(str).str.strip()

    existing_titles = [ws.title for ws in sh.worksheets()]
    if nama_tab in existing_titles:
        ws = sh.worksheet(nama_tab)
        df_final = df_baru
        if mode_simpan == "Tambah / Update Per Nama (Sisipan)":
            df_old = tab_ke_df(ws.get_all_values())
            if not df_old.empty:
                df_old["NIP"] = df_old["NIP"].astype(str).str.strip()
                df_old_keep = df_old[~df_old["NIP"].isin(set(df_baru["NIP"]))][kolom_simpan]
                df_final = pd.concat([df_old_keep, df_baru], ignore_index=True)
        ws.clear()
    else:
        ws = sh.add_worksheet(title=nama_tab, rows=str(len(df_baru) + 20), cols=str(len(HEADER_GSHEET) + 1))
        df_final = df_baru

    rows_to_write = [HEADER_GSHEET]
    for idx, r in df_final.reset_index(drop=True).iterrows():
        masuk, efektif, telat = int(r["Total Masuk"]), int(r["Efektif Hari Kerja"]), int(r["Terlambat (Menit)"])
        if efektif > 0:
            masuk = min(masuk, efektif)
        pct_hadir, pct_jam = hitung_persen(masuk, efektif, telat)
        rows_to_write.append([
            int(idx + 1), str(r["NIP"]).strip(), str(r["Nama"]).strip(),
            masuk, efektif, telat, int(r["Total Tidak Absen Pulang"]),
            round(pct_hadir, 6), round(pct_jam, 6),
            int(r["SPPD"]), int(r["Cuti"]), int(r["Izin"]),
        ])

    if ws.row_count < len(rows_to_write) + 5 or ws.col_count < len(HEADER_GSHEET):
        ws.resize(rows=max(ws.row_count, len(rows_to_write) + 5), cols=max(ws.col_count, len(HEADER_GSHEET)))

    ws.update(range_name="A1", values=rows_to_write, value_input_option="USER_ENTERED")

    akhir = len(rows_to_write)
    ws.format(f"D2:G{akhir}", {"numberFormat": {"type": "NUMBER", "pattern": "0"}})
    ws.format(f"H2:I{akhir}", {"numberFormat": {"type": "PERCENT", "pattern": "0.00%"}})
    ws.format(f"J2:L{akhir}", {"numberFormat": {"type": "NUMBER", "pattern": "0"}})
    ws.format("A1:L1", {"textFormat": {"bold": True}, "horizontalAlignment": "CENTER"})
    return sh.title, len(rows_to_write) - 1


# ==============================================================================
# PENGOLAHAN DATA MENTAH (GABUNG MULTI-FILE & MULTI-TAB -> FORMAT SHEET 1)
# ==============================================================================
def deteksi_periode_otomatis(df_gabungan, fallback_name=""):
    """Mendeteksi Bulan & Tahun otomatis dari kolom Tanggal Masuk"""
    if "Tanggal Masuk" in df_gabungan.columns:
        tgl_series = pd.to_datetime(df_gabungan["Tanggal Masuk"], errors="coerce").dropna()
        if not tgl_series.empty:
            mode_periode = tgl_series.dt.to_period("M").mode()[0]
            return f"{BULAN_ID[mode_periode.month]} {mode_periode.year}"
    return fallback_name


def hitung_hari_efektif(tahun, bulan):
    """
    Hari efektif = jumlah hari Senin-Jumat dalam bulan tsb dikurangi libur nasional (library `holidays`).
    Return: (jumlah_efektif, jumlah_weekday, daftar_libur[list str], libur_tersedia[bool]).
    Cuti bersama tidak selalu ada di library, jadi angka ini tetap bisa diubah manual.
    """
    hari_bulan = calendar.monthrange(tahun, bulan)[1]
    weekday = [dt.date(tahun, bulan, d) for d in range(1, hari_bulan + 1) if dt.date(tahun, bulan, d).weekday() < 5]
    libur_map, tersedia = {}, True
    try:
        import holidays
        libur_map = holidays.country_holidays("ID", years=[tahun], language="id")
    except Exception:
        tersedia = False
    libur = [(d, libur_map[d]) for d in weekday if d in libur_map]
    daftar = [f"{d.day} {BULAN_ID[bulan][:3]} ({n})" for d, n in libur]
    return max(len(weekday) - len(libur), 1), len(weekday), daftar, tersedia


def buka_excel(f):
    """Membuka file Excel upload. Jika gaya (styles.xml) file rusak/tidak standar, otomatis diperbaiki."""
    try:
        return pd.ExcelFile(f)
    except ValueError:
        import zipfile
        data = f.getvalue() if hasattr(f, "getvalue") else open(f, "rb").read()
        zin = zipfile.ZipFile(io.BytesIO(data))
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
            for item in zin.infolist():
                isi = zin.read(item.filename)
                if item.filename == "xl/styles.xml":
                    isi = isi.decode("utf-8", "ignore").replace('vertical="middle"', 'vertical="center"').encode("utf-8")
                zo.writestr(item, isi)
        out.seek(0)
        return pd.ExcelFile(out)


def _telat_ke_menit(v):
    """'2 Jam 14 Menit' -> 134 ; '-' / kosong -> 0 ; angka biasa tetap."""
    s = str(v).strip().lower()
    if s in ("", "-", "nan", "none"):
        return 0
    m = re.search(r"(\d+)\s*jam", s)
    n = re.search(r"(\d+)\s*menit", s)
    if m or n:
        return int(m.group(1) if m else 0) * 60 + int(n.group(1) if n else 0)
    try:
        return float(s.replace(",", "."))
    except ValueError:
        return 0


def normalisasi_format_absen(df):
    """
    Mengubah format export alternatif (kolom 'Tanggal & Jam Masuk', 'Tanggal & Jam Pulang',
    'Keterlambatan Kerja' berbentuk teks '1 Jam 5 Menit') menjadi format standar mesin absen
    (Tanggal Masuk, Scan Masuk, Scan Keluar, Keterlambatan (Menit), Keterangan).
    Format standar dibiarkan apa adanya.
    """
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    if "Tanggal & Jam Masuk" not in df.columns or "Tanggal Masuk" in df.columns:
        return df
    masuk = pd.to_datetime(df["Tanggal & Jam Masuk"], errors="coerce")
    pulang = pd.to_datetime(df.get("Tanggal & Jam Pulang"), errors="coerce") if "Tanggal & Jam Pulang" in df.columns \
        else pd.Series(pd.NaT, index=df.index)
    baru = pd.DataFrame(index=df.index)
    baru["No Induk"] = df["No Induk"]
    baru["Nama"] = df["Nama"]
    baru["Tanggal Masuk"] = masuk.dt.normalize()
    baru["Scan Masuk"] = masuk.dt.strftime("%H:%M:%S").where(masuk.notna(), "-")
    baru["Tanggal Keluar"] = pulang.dt.normalize()
    baru["Scan Keluar"] = pulang.dt.strftime("%H:%M:%S").where(pulang.notna(), "-")
    kol_telat = "Keterlambatan Kerja" if "Keterlambatan Kerja" in df.columns else "Keterlambatan (Menit)"
    baru["Keterlambatan (Menit)"] = df[kol_telat].map(_telat_ke_menit) if kol_telat in df.columns else 0
    baru["Keterangan"] = df["Keterangan"] if "Keterangan" in df.columns else ""
    return baru


def proses_data_mentah(df_raw, efektif_kerja=22, filter_periode=None):
    """
    Mengolah gabungan log mentah absensi menjadi rekap per NIP:
    - Total Masuk dihitung per tanggal unik (SPPD di Sabtu/Minggu/tanggal merah ikut terhitung),
      TETAPI dibatasi maksimal = Hari Efektif Kerja (maks 100%).
    - Cuti / Izin TIDAK ditambahkan ke Total Masuk (sudah tercatat otomatis di mesin/web absen).
      Ketiganya (beserta SPPD) hanya dihitung jumlah harinya sebagai keterangan.
    - Presentase Jam Kerja: ((HK*480) - Telat) / (HK*480).
    """
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]

    kolom_wajib = ["No Induk", "Nama", "Tanggal Masuk", "Scan Masuk", "Scan Keluar"]
    kurang = [k for k in kolom_wajib if k not in df.columns]
    if kurang:
        raise ValueError(f"Kolom wajib tidak ditemukan: {', '.join(kurang)}")

    df["NIP"] = df["No Induk"].astype(str).str.strip()
    df["Nama"] = df["Nama"].astype(str).str.strip()
    dt_series = pd.to_datetime(df["Tanggal Masuk"], errors="coerce")
    df["Tgl"] = dt_series.dt.strftime("%Y-%m-%d")
    df["Periode_Str"] = dt_series.apply(
        lambda d: f"{BULAN_ID[d.month]} {d.year}" if pd.notna(d) else ""
    )

    df = df[
        df["NIP"].notna()
        & (df["NIP"] != "")
        & (df["NIP"].str.lower() != "nan")
        & (df["NIP"].str.lower() != "no induk")
        & df["Tgl"].notna()
    ].copy()

    # Jika file per-nama berisi banyak bulan (seperti export riwayat 1 orang), filter sesuai periode target
    if filter_periode and filter_periode.strip() in df["Periode_Str"].unique():
        df = df[df["Periode_Str"] == filter_periode.strip()].copy()

    sm_str = df["Scan Masuk"].astype(str).str.strip()
    sk_str = df["Scan Keluar"].astype(str).str.strip()

    df["sm_ok"] = (sm_str != "-") & (sm_str != "") & (sm_str.str.lower() != "nan")
    df["sk_ok"] = (sk_str != "-") & (sk_str != "") & (sk_str.str.lower() != "nan")

    tgl_count = df.groupby(["NIP", "Tgl"])["sm_ok"].transform("count")
    lengkap = df["sm_ok"] & df["sk_ok"]
    first_lengkap = lengkap & (~df[lengkap].duplicated(subset=["NIP", "Tgl"])).reindex(df.index, fill_value=False)
    lupa_tunggal = df["sm_ok"] & (~df["sk_ok"]) & (tgl_count == 1)

    df["Hitung_Hadir"] = (first_lengkap | lupa_tunggal).astype(int)

    # --- Aturan khusus berdasarkan Keterangan (berlaku per tanggal per pegawai) ---
    if "Keterangan" in df.columns:
        ket_all = df["Keterangan"].astype(str).str.lower()
    else:
        ket_all = pd.Series("", index=df.index)

    def _flag_tanggal(mask):
        return mask.groupby([df["NIP"], df["Tgl"]]).transform("max").astype(bool)

    tugas_full = _flag_tanggal(ket_all.str.contains("tugas keluar full day", na=False))
    tugas_pagi = _flag_tanggal(ket_all.str.contains("tugas keluar pada pagi", na=False))
    izin_pulang_cepat = _flag_tanggal(ket_all.str.contains("izin pulang cepat", na=False))
    izin_datang_telat = _flag_tanggal(ket_all.str.contains("izin datang telat", na=False))

    # Tugas keluar Full Day / Pagi hari: selalu dihitung 1 hari walau tidak ada scan sama sekali
    tugas_hari = tugas_full | tugas_pagi
    belum_hitung = df.groupby(["NIP", "Tgl"])["Hitung_Hadir"].transform("sum") == 0
    baris_pertama = ~df.duplicated(subset=["NIP", "Tgl"])
    df.loc[tugas_hari & belum_hitung & baris_pertama, "Hitung_Hadir"] = 1

    # Tidak absen pulang tidak dihitung jika: tugas full day/pagi hari atau izin pulang cepat
    abaikan_pulang = tugas_hari | izin_pulang_cepat
    df["Tidak_Pulang"] = ((df["Hitung_Hadir"] == 1) & (~df["sk_ok"]) & (~abaikan_pulang)).astype(int)

    # Keterlambatan diabaikan jika: tugas full day/pagi hari atau izin datang telat
    abaikan_telat = tugas_hari | izin_datang_telat
    if "Keterlambatan (Menit)" in df.columns:
        telat_num = pd.to_numeric(df["Keterlambatan (Menit)"], errors="coerce").fillna(0)
        df["Telat_Valid"] = telat_num.where((df["Hitung_Hadir"] == 1) & (~abaikan_telat), 0)
    else:
        df["Telat_Valid"] = 0

    # --- Klasifikasi keterangan (jumlah hari unik per NIP) ---
    if "Keterangan" in df.columns:
        ket = df["Keterangan"].astype(str).str.lower()
    else:
        ket = pd.Series("", index=df.index)
    flags = {
        "SPPD": ket.str.contains("sppd", na=False),
        "Cuti": ket.str.contains("cuti", na=False),
        # Izin = izin tidak masuk/izin lainnya; izin datang telat & pulang cepat bukan hari absen
        "Izin": ket.str.contains("izin|ijin", na=False) & ~ket.str.contains("telat|pulang cepat", na=False),
    }

    rekap = (
        df.groupby("NIP", as_index=False, sort=False)
        .agg(
            Nama=("Nama", "first"),
            Total_Masuk=("Hitung_Hadir", "sum"),
            Telat_Menit=("Telat_Valid", "sum"),
            Tidak_Pulang=("Tidak_Pulang", "sum"),
        )
        .rename(columns={
            "Total_Masuk": "Masuk Mentah",
            "Telat_Menit": "Terlambat (Menit)",
            "Tidak_Pulang": "Total Tidak Absen Pulang",
        })
    )
    for nama_kol, flag in flags.items():
        hari = df[flag].drop_duplicates(subset=["NIP", "Tgl"]).groupby("NIP").size()
        rekap[nama_kol] = rekap["NIP"].map(hari).fillna(0).astype(int)

    rekap.insert(0, "No", range(1, len(rekap) + 1))
    efektif_kerja = int(efektif_kerja)
    rekap["Efeketif Kerja"] = efektif_kerja
    rekap["Masuk Mentah"] = rekap["Masuk Mentah"].astype(int)
    # Batas maksimal 100%: kelebihan (mis. SPPD di Sabtu/Minggu/tanggal merah) tidak dihitung
    rekap["Total Masuk"] = rekap["Masuk Mentah"].clip(upper=efektif_kerja)
    rekap["Kelebihan Dipangkas"] = rekap["Masuk Mentah"] - rekap["Total Masuk"]
    rekap["Terlambat (Menit)"] = rekap["Terlambat (Menit)"].round(0).astype(int)
    rekap["Total Tidak Absen Pulang"] = rekap["Total Tidak Absen Pulang"].astype(int)

    pers = [hitung_persen(m, efektif_kerja, t) for m, t in zip(rekap["Total Masuk"], rekap["Terlambat (Menit)"])]
    rekap["Presentase Kehadiran"] = [p[0] for p in pers]
    rekap["Presentase Jam Kerja"] = [p[1] for p in pers]
    return rekap


# ==============================================================================
# EXPORT EXCEL
# ==============================================================================
WARNA_NAVY = "1F3864"
WARNA_BAND = "EEF3FA"
WARNA_TOTAL = "D9E2F3"
_gris = Side(style="thin", color="BFBFBF")
BORDER_TIPIS = Border(left=_gris, right=_gris, top=_gris, bottom=_gris)


def export_format_sheet1(df_rekap):
    """Ekspor hasil rekap bulan berjalan ke Excel (format sama dengan tab Google Sheets) + rumus persentase"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    font_default = Font(name="Calibri", size=11, bold=False)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    for col_idx, h in enumerate(HEADER_GSHEET, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = font_default
        cell.alignment = align_center

    for r_idx, row in df_rekap.reset_index(drop=True).iterrows():
        er = r_idx + 2
        vals = [
            int(r_idx + 1), str(row["NIP"]), str(row["Nama"]),
            int(row["Total Masuk"]), int(row["Efeketif Kerja"]),
            int(row["Terlambat (Menit)"]), int(row["Total Tidak Absen Pulang"]),
            f"=D{er}/E{er}",
            f"=((E{er}*480)-F{er})/(E{er}*480)",
            int(row["SPPD"]), int(row["Cuti"]), int(row["Izin"]),
        ]
        for c_idx, val in enumerate(vals, 1):
            cell = ws.cell(row=er, column=c_idx, value=val)
            cell.font = font_default
            if c_idx == 3:
                cell.alignment = align_left
            elif c_idx in (8, 9):
                cell.number_format = "0.00%"

    lebar = {1: 6, 2: 16, 3: 36, 4: 14, 5: 15, 6: 18, 7: 24, 8: 21, 9: 22, 10: 9, 11: 9, 12: 9, 13: 9}
    for col_idx, width in lebar.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def _tulis_sheet_rekap(ws, df, judul, subjudul, dengan_bulan, dengan_total):
    """Menulis 1 tabel rekap berformat profesional ke worksheet."""
    kolom = [("NO", 6, None), ("NIP", 17, "NIP"), ("Nama", 36, "Nama")]
    if dengan_bulan:
        kolom.append(("Bulan", 18, "Bulan"))
    kolom += [
        ("Total Masuk", 12, "Total Masuk"),
        ("Efektif Hari Kerja", 13, "Efektif Hari Kerja"),
        ("Terlambat (Menit)", 13, "Terlambat (Menit)"),
        ("Tidak Absen Pulang", 13, "Total Tidak Absen Pulang"),
        ("SPPD", 9, "SPPD"),
        ("Cuti", 9, "Cuti"),
        ("Izin", 9, "Izin"),
        ("Presentase Kehadiran", 15, None),
        ("Presentase Jam Kerja", 15, None),
    ]
    nama_kol = [k[0] for k in kolom]
    L = {n: get_column_letter(i + 1) for i, n in enumerate(nama_kol)}
    n_kol = len(kolom)
    last = get_column_letter(n_kol)

    ws.sheet_view.showGridLines = False
    ws.merge_cells(f"A1:{last}1")
    ws["A1"] = judul
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color=WARNA_NAVY)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28
    ws.merge_cells(f"A2:{last}2")
    ws["A2"] = subjudul
    ws["A2"].font = Font(name="Calibri", size=11, italic=True, color="595959")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")

    hdr_row = 4
    fill_hdr = PatternFill(start_color=WARNA_NAVY, end_color=WARNA_NAVY, fill_type="solid")
    for i, (nm, lebar, _) in enumerate(kolom, 1):
        c = ws.cell(row=hdr_row, column=i, value=nm)
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = fill_hdr
        c.border = BORDER_TIPIS
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = lebar
    ws.row_dimensions[hdr_row].height = 34

    fill_band = PatternFill(start_color=WARNA_BAND, end_color=WARNA_BAND, fill_type="solid")
    font_body = Font(name="Calibri", size=11)
    df = df.reset_index(drop=True)
    for r_idx, row in df.iterrows():
        r = hdr_row + 1 + r_idx
        for i, (nm, _, sumber) in enumerate(kolom, 1):
            if nm == "NO":
                val = r_idx + 1
            elif nm == "Presentase Kehadiran":
                val = f"=IF({L['Efektif Hari Kerja']}{r}=0,0,MIN({L['Total Masuk']}{r}/{L['Efektif Hari Kerja']}{r},1))"
            elif nm == "Presentase Jam Kerja":
                e, t = f"{L['Efektif Hari Kerja']}{r}", f"{L['Terlambat (Menit)']}{r}"
                val = f"=IF({e}=0,0,MAX(0,(({e}*480)-{t})/({e}*480)))"
            elif sumber in ("NIP", "Nama", "Bulan"):
                val = str(row[sumber])
            else:
                val = int(row[sumber])
            c = ws.cell(row=r, column=i, value=val)
            c.font = font_body
            c.border = BORDER_TIPIS
            if r_idx % 2 == 1:
                c.fill = fill_band
            if nm == "Nama":
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif nm in ("Presentase Kehadiran", "Presentase Jam Kerja"):
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "0.00%"
            else:
                c.alignment = Alignment(horizontal="center", vertical="center")
                if nm not in ("NO", "NIP", "Bulan"):
                    c.number_format = "#,##0"

    akhir_data = hdr_row + len(df)
    if len(df) > 0:
        ws.auto_filter.ref = f"A{hdr_row}:{last}{akhir_data}"
    ws.freeze_panes = ws.cell(row=hdr_row + 1, column=4)

    if dengan_total and len(df) > 0:
        tr = akhir_data + 1
        fill_t = PatternFill(start_color=WARNA_TOTAL, end_color=WARNA_TOTAL, fill_type="solid")
        akhir_label = "Bulan" if dengan_bulan else "Nama"
        ws.merge_cells(f"A{tr}:{L[akhir_label]}{tr}")
        ws.cell(row=tr, column=1, value="TOTAL / AKUMULASI")
        for i in range(1, n_kol + 1):
            c = ws.cell(row=tr, column=i)
            c.font = Font(name="Calibri", size=11, bold=True, color=WARNA_NAVY)
            c.fill = fill_t
            c.border = Border(left=_gris, right=_gris, top=Side(style="medium", color=WARNA_NAVY), bottom=_gris)
            c.alignment = Alignment(horizontal="center", vertical="center")
        for nm in ["Total Masuk", "Efektif Hari Kerja", "Terlambat (Menit)", "Tidak Absen Pulang",
                   "SPPD", "Cuti", "Izin"]:
            c = ws[f"{L[nm]}{tr}"]
            c.value = f"=SUM({L[nm]}{hdr_row + 1}:{L[nm]}{akhir_data})"
            c.number_format = "#,##0"
        e, t = f"{L['Efektif Hari Kerja']}{tr}", f"{L['Terlambat (Menit)']}{tr}"
        ws[f"{L['Presentase Kehadiran']}{tr}"] = f"=IF({e}=0,0,{L['Total Masuk']}{tr}/{e})"
        ws[f"{L['Presentase Jam Kerja']}{tr}"] = f"=IF({e}=0,0,(({e}*480)-{t})/({e}*480))"
        for nm in ("Presentase Kehadiran", "Presentase Jam Kerja"):
            ws[f"{L[nm]}{tr}"].number_format = "0.00%"
            ws[f"{L[nm]}{tr}"].alignment = Alignment(horizontal="right", vertical="center")

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.print_title_rows = f"{hdr_row}:{hdr_row}"
    return hdr_row


def format_excel_custom(df, nama_pegawai="", nip="", label_periode=""):
    """Excel riwayat 1 pegawai lintas bulan (lengkap SPPD/Cuti/Izin per bulan + total)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rekap Absen"
    info = " | ".join(x for x in [
        f"{nama_pegawai} ({nip})" if nama_pegawai else "",
        f"Periode: {label_periode}" if label_periode else "",
    ] if x)
    _tulis_sheet_rekap(ws, df, "REKAP ABSENSI PEGAWAI", info, dengan_bulan=True, dengan_total=True)
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def export_rekap_bulanan(daftar_periode):
    """
    Excel rekap SELURUH pegawai untuk beberapa bulan: sheet 'Ringkasan' + 1 sheet per bulan.
    daftar_periode: list dict {'label', 'df'} (df berkolom KOLOM_DB).
    """
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "Ringkasan"

    ringkasan = []
    for p in daftar_periode:
        d = tambah_kolom_persen(p["df"])
        ringkasan.append([
            p["label"], len(d),
            d["Presentase Kehadiran"].mean() if len(d) else 0.0,
            d["Presentase Jam Kerja"].mean() if len(d) else 0.0,
            int(d["Terlambat (Menit)"].sum()), int(d["Total Tidak Absen Pulang"].sum()),
            int(d["SPPD"].sum()), int(d["Cuti"].sum()), int(d["Izin"].sum()),
        ])

    hdrs = ["Periode", "Jumlah Pegawai", "Rata-rata Kehadiran", "Rata-rata Jam Kerja",
            "Total Terlambat (Menit)", "Total Tidak Absen Pulang",
            "Total Hari SPPD", "Total Hari Cuti", "Total Hari Izin"]
    ws0.sheet_view.showGridLines = False
    ws0.merge_cells("A1:I1")
    ws0["A1"] = "RINGKASAN REKAP ABSENSI PEGAWAI"
    ws0["A1"].font = Font(name="Calibri", size=16, bold=True, color=WARNA_NAVY)
    ws0["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws0.row_dimensions[1].height = 28
    ws0.merge_cells("A2:I2")
    ws0["A2"] = f"{daftar_periode[0]['label']} s/d {daftar_periode[-1]['label']}" if daftar_periode else ""
    ws0["A2"].font = Font(name="Calibri", size=11, italic=True, color="595959")
    ws0["A2"].alignment = Alignment(horizontal="center")
    fill_hdr = PatternFill(start_color=WARNA_NAVY, end_color=WARNA_NAVY, fill_type="solid")
    fill_band = PatternFill(start_color=WARNA_BAND, end_color=WARNA_BAND, fill_type="solid")
    for i, h in enumerate(hdrs, 1):
        c = ws0.cell(row=4, column=i, value=h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = fill_hdr
        c.border = BORDER_TIPIS
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws0.column_dimensions[get_column_letter(i)].width = 20 if i == 1 else 16
    ws0.row_dimensions[4].height = 34
    for r_i, row in enumerate(ringkasan):
        for c_i, v in enumerate(row, 1):
            c = ws0.cell(row=5 + r_i, column=c_i, value=v)
            c.font = Font(name="Calibri", size=11)
            c.border = BORDER_TIPIS
            c.alignment = Alignment(horizontal="left" if c_i == 1 else "center", vertical="center")
            if c_i in (3, 4):
                c.number_format = "0.00%"
            elif c_i > 1:
                c.number_format = "#,##0"
            if r_i % 2 == 1:
                c.fill = fill_band
    ws0.freeze_panes = "B5"
    ws0.page_setup.orientation = "landscape"
    ws0.page_setup.fitToWidth = 1
    ws0.page_setup.fitToHeight = 0
    ws0.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)

    for p in daftar_periode:
        d = tambah_kolom_persen(p["df"])
        ws = wb.create_sheet(title=re.sub(r"[\\/*?:\[\]]", "-", p["label"])[:31])
        _tulis_sheet_rekap(ws, d, f"REKAP ABSENSI PEGAWAI - {p['label'].upper()}",
                           f"Jumlah pegawai: {len(d)}", dengan_bulan=False, dengan_total=False)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ==============================================================================
# SIDEBAR: KONFIGURASI LINK GOOGLE SHEETS MASTER (DIPAKAI OLEH TAB 1 & TAB 2)
# ==============================================================================
with st.sidebar:
    st.header("⚙️ Pengaturan Database")
    gsheet_url = st.text_input(
        "Link Google Sheets Master:",
        value=DEFAULT_GSHEET_URL,
        placeholder="https://docs.google.com/spreadsheets/d/xxxx/edit",
        help="Satu file Google Sheets ini akan menyimpan seluruh rekap bulanan (tiap bulan = 1 tab)."
    )
    if st.button("🔄 Muat Ulang Data Database", use_container_width=True):
        st.cache_data.clear()
    if "gcp_service_account" in st.secrets:
        st.success("✅ Streamlit Secrets Aktif")
    elif os.path.exists(CREDENTIALS_FILE):
        st.success("✅ credentials.json terdeteksi")
    else:
        st.warning("⚠️ Secrets / credentials.json belum terkonfigurasi")

# ==============================================================================
# ANTARMUKA UTAMA (2 TAB)
# ==============================================================================
tab1, tab2 = st.tabs([
    "📤 Upload Data Mentah -> Auto Google Sheets & Excel",
    "🔍 Cari Rekap Per NIP / Nama (Database Online)"
])

# ------------------------------------------------------------------------------
# TAB 1: UPLOAD MULTI-FILE & MULTI-TAB -> SIMPAN KE GSHEET & DOWNLOAD SHEET1
# ------------------------------------------------------------------------------
with tab1:
    st.subheader("Olah & Gabung Data Mentah Mesin Absen (.xls / .xlsx)")
    st.caption("Mendukung penggabungan otomatis dari beberapa file sekaligus maupun beberapa tab (seperti tab Organik & PKWT).")

    uploaded_files = st.file_uploader(
        "Pilih 1 atau beberapa file mentah absensi:",
        type=["xls", "xlsx"],
        accept_multiple_files=True
    )

    if uploaded_files:
        semua_opsi_sheet = []
        peta_excel = {}

        for f in uploaded_files:
            xls_obj = buka_excel(f)
            peta_excel[f.name] = xls_obj
            for s_name in xls_obj.sheet_names:
                label_opsi = f"{f.name}  |  Tab: {s_name}"
                semua_opsi_sheet.append((label_opsi, f.name, s_name))

        default_pilihan = [
            item[0] for item in semua_opsi_sheet
            if item[2].strip().lower() != "sheet1"
        ]
        if not default_pilihan:
            default_pilihan = [item[0] for item in semua_opsi_sheet]

        pilihan_user = st.multiselect(
            "Tab yang akan digabung & dihitung:",
            options=[item[0] for item in semua_opsi_sheet],
            default=default_pilihan
        )

        if pilihan_user:
            try:
                kumpulan_df = []
                for label_pil in pilihan_user:
                    _, nama_f, nama_s = next(x for x in semua_opsi_sheet if x[0] == label_pil)
                    df_part = normalisasi_format_absen(pd.read_excel(peta_excel[nama_f], sheet_name=nama_s))
                    kumpulan_df.append(df_part)

                df_gabungan = pd.concat(kumpulan_df, ignore_index=True)
                periode_terdeteksi = deteksi_periode_otomatis(df_gabungan, fallback_name="Rekap_Baru")

                # Jika file berisi lebih dari 1 bulan (mis. riwayat 1 pegawai setahun), pilih bulan yang diproses
                _tgl = pd.to_datetime(df_gabungan["Tanggal Masuk"], errors="coerce").dropna()
                _per = sorted(_tgl.dt.to_period("M").unique())
                if len(_per) > 1:
                    _opsi_per = [f"{BULAN_ID[x.month]} {x.year}" for x in _per]
                    periode_terdeteksi = st.selectbox(
                        f"File ini berisi {len(_per)} bulan data. Bulan yang diproses:",
                        _opsi_per,
                        index=_opsi_per.index(periode_terdeteksi) if periode_terdeteksi in _opsi_per else len(_opsi_per) - 1,
                        key="pilih_periode_file",
                    )

                # Hari efektif kerja otomatis (Senin-Jumat dikurangi libur nasional), tetap bisa diubah manual
                _, _thn_p, _bln_p = ekstrak_periode_sort(periode_terdeteksi)
                if _thn_p and _bln_p:
                    ef_auto, n_weekday, daftar_libur, libur_ok = hitung_hari_efektif(_thn_p, _bln_p)
                else:
                    ef_auto, n_weekday, daftar_libur, libur_ok = 22, None, [], True
                efektif_kerja = st.number_input(
                    "Hari Efektif Kerja (otomatis, bisa diubah)", min_value=1, max_value=31,
                    value=int(ef_auto), step=1, key=f"ef_{periode_terdeteksi}"
                )
                if n_weekday is not None:
                    ket_libur = ("; libur nasional: " + ", ".join(daftar_libur)) if daftar_libur else "; tidak ada libur nasional di hari kerja"
                    peringatan = "" if libur_ok else " (library libur nasional belum terpasang, libur tidak dikurangi)"
                    st.caption(f"{n_weekday} hari Senin-Jumat{ket_libur}{peringatan}. "
                               f"Cuti bersama tidak otomatis terhitung, sesuaikan angkanya jika ada.")

                # 1. Pilih mode simpan terlebih dahulu (Gelondongan vs Sisipan Per-Nama)
                mode_simpan_gsheet = st.radio(
                    "Mode Simpan ke Google Sheets:",
                    ["Timpa Semua (Gelondongan)", "Tambah / Update Per Nama (Sisipan)", MODE_LENGKAPI],
                    index=0,
                    horizontal=True,
                    help="Sisipan: tambah/update pegawai di tab yang ada. Lengkapi Keterangan: hanya isi kolom SPPD/Cuti/Izin pada tab lama; data lain & nama yang ditambah manual tidak disentuh."
                )

                col_per, col_fil = st.columns([1, 2])
                with col_per:
                    if mode_simpan_gsheet != "Timpa Semua (Gelondongan)":
                        daftar_tab_db = ambil_daftar_tab_gsheet(gsheet_url)
                        if daftar_tab_db:
                            default_idx = (
                                daftar_tab_db.index(periode_terdeteksi)
                                if periode_terdeteksi in daftar_tab_db
                                else 0
                            )
                            nama_tab_tujuan = st.selectbox(
                                "Pilih Tab Periode Tujuan (Database):",
                                options=daftar_tab_db,
                                index=default_idx,
                                help="Daftar tab otomatis diambil dari Google Sheets Master agar tidak salah ketik."
                            )
                        else:
                            st.warning("Belum ada tab di Google Sheets atau link belum terhubung.")
                            nama_tab_tujuan = st.text_input("Nama Tab Periode:", value=periode_terdeteksi)
                    else:
                        nama_tab_tujuan = st.text_input(
                            "Nama Tab Periode di Google Sheets:",
                            value=periode_terdeteksi,
                            help="Otomatis terdeteksi dari Tanggal Masuk. Bisa Anda ubah sebelum disimpan ke Google Sheets."
                        )

                with col_fil:
                    filter_mentah = st.text_input(
                        "Filter Cepat NIP / Nama (Opsional):",
                        placeholder="Kosongkan untuk memproses seluruh pegawai...",
                        key="filter_tab1"
                    )

                df_rekap_full = proses_data_mentah(
                    df_gabungan,
                    efektif_kerja=efektif_kerja,
                    filter_periode=nama_tab_tujuan
                )

                if filter_mentah.strip():
                    kw = filter_mentah.strip().upper()
                    df_tampil = df_rekap_full[
                        df_rekap_full["NIP"].str.upper().str.contains(kw, na=False)
                        | df_rekap_full["Nama"].str.upper().str.contains(kw, na=False)
                    ].copy()
                    df_tampil["No"] = range(1, len(df_tampil) + 1)
                else:
                    df_tampil = df_rekap_full

                st.success(
                    f"Berhasil menggabungkan **{len(pilihan_user)} tab** ({len(df_gabungan):,} baris log) "
                    f"menjadi **{len(df_tampil)} pegawai** untuk periode **{nama_tab_tujuan}**."
                )
                n_dipangkas = int((df_tampil["Kelebihan Dipangkas"] > 0).sum())
                if n_dipangkas:
                    st.warning(
                        f"⚠️ **{n_dipangkas} pegawai** total masuknya melebihi {int(efektif_kerja)} hari efektif "
                        f"(umumnya SPPD di akhir pekan/tanggal merah) dan sudah dibatasi ke 100%. "
                        f"Lihat kolom 'Kelebihan Dipangkas'."
                    )

                # Tampilkan preview di layar
                df_preview = df_tampil.drop(columns=["Efeketif Kerja"]).copy()
                df_preview.insert(4, "Efeketif Kerja", df_tampil["Efeketif Kerja"])
                df_preview["Presentase Kehadiran"] = (df_preview["Presentase Kehadiran"] * 100).round(2).astype(str) + "%"
                df_preview["Presentase Jam Kerja"] = (df_preview["Presentase Jam Kerja"] * 100).round(2).astype(str) + "%"
                st.dataframe(df_preview, use_container_width=True, hide_index=True)

                col_btn1, col_btn2 = st.columns(2)
                with col_btn1:
                    if st.button(f"☁️ Simpan ke Google Sheets (Tab: {nama_tab_tujuan})", type="primary", use_container_width=True):
                        if not gsheet_url.strip():
                            st.error("Tempelkan Link Google Sheets Master di panel sebelah kiri terlebih dahulu.")
                        else:
                            if mode_simpan_gsheet == MODE_LENGKAPI:
                                with st.spinner(f"Melengkapi keterangan di tab '{nama_tab_tujuan}'..."):
                                    terisi, tdk_ada = lengkapi_keterangan_gsheet(
                                        gsheet_url.strip(), nama_tab_tujuan.strip(), df_tampil
                                    )
                                    st.cache_data.clear()
                                    st.success(f"SPPD/Cuti/Izin terisi untuk **{terisi} pegawai** di tab **{nama_tab_tujuan}**. Data lain tidak diubah.")
                                    if tdk_ada:
                                        st.info(f"{len(tdk_ada)} NIP di file upload tidak ada di tab ini dan dilewati: {', '.join(tdk_ada[:15])}{' ...' if len(tdk_ada) > 15 else ''}")
                            else:
                              with st.spinner(f"Menyimpan data ke tab '{nama_tab_tujuan}' di Google Sheets..."):
                                judul_gsheet, total_baris = simpan_ke_gsheet(
                                    gsheet_url.strip(),
                                    nama_tab_tujuan.strip(),
                                    df_tampil,
                                    mode_simpan=mode_simpan_gsheet
                                )
                                st.cache_data.clear()
                                st.success(f"Mantap! Data masuk ke tab **{nama_tab_tujuan}** di **{judul_gsheet}** (Total sekarang: **{total_baris} pegawai**).")

                with col_btn2:
                    file_sheet1_bytes = export_format_sheet1(df_tampil)
                    nama_unduh = f"Rekap_{nama_tab_tujuan.strip().replace(' ', '_')}.xlsx"
                    st.download_button(
                        label="📥 Unduh Hasil Format Sheet1 (.xlsx)",
                        data=file_sheet1_bytes,
                        file_name=nama_unduh,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

            except Exception as e:
                st.error(f"Terjadi kesalahan saat mengolah data: {e}")

    # --------------------------------------------------------------------------
    # UNDUH REKAP DARI DATABASE (PILIH TAHUN & BULAN)
    # --------------------------------------------------------------------------
    st.divider()
    st.subheader("📥 Unduh Rekap Seluruh Pegawai dari Database")
    st.caption("Pilih tahun dan bulan yang sudah tersimpan di Google Sheets. Hasil: 1 file Excel berisi sheet Ringkasan + 1 sheet per bulan.")

    if not gsheet_url.strip():
        st.info("Isi Link Google Sheets Master di panel kiri untuk menggunakan fitur ini.")
    else:
        try:
            db_semua = [p for p in muat_database(gsheet_url.strip()) if p["tahun"] > 0 and p["bulan"] > 0]
            if not db_semua:
                st.info("Belum ada tab periode (mis. 'November 2026') di database.")
            else:
                tahun_tersedia = sorted({p["tahun"] for p in db_semua})
                c1, c2 = st.columns([1, 3])
                with c1:
                    tahun_dl = st.multiselect("Tahun", tahun_tersedia, default=[tahun_tersedia[-1]], key="tahun_dl_tab1")
                opsi_bulan = [p["label"] for p in db_semua if p["tahun"] in tahun_dl]
                with c2:
                    bulan_dl = st.multiselect("Bulan yang diunduh", opsi_bulan, default=opsi_bulan, key="bulan_dl_tab1")
                terpilih = [p for p in db_semua if p["tahun"] in tahun_dl and p["label"] in bulan_dl and not p["df"].empty]
                if terpilih:
                    file_db = export_rekap_bulanan(terpilih)
                    nama_file = (f"Rekap_Absensi_{terpilih[0]['label'].replace(' ', '_')}.xlsx" if len(terpilih) == 1
                                 else f"Rekap_Absensi_{terpilih[0]['label'].replace(' ', '_')}_sd_{terpilih[-1]['label'].replace(' ', '_')}.xlsx")
                    st.download_button(
                        f"📥 Unduh Rekap Database ({len(terpilih)} bulan)",
                        data=file_db, file_name=nama_file,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary", key="dl_db_tab1",
                    )
                else:
                    st.info("Pilih minimal satu bulan.")
        except Exception as e:
            st.error(f"Gagal membaca database Google Sheets: {e}")

# ------------------------------------------------------------------------------
# TAB 2: PENCARIAN PER NIP / NAMA DARI SELURUH TAB DI GOOGLE SHEETS MASTER
# ------------------------------------------------------------------------------
with tab2:
    st.subheader("Cari Riwayat Absensi Pegawai Lintas Bulan (Google Sheets)")

    keyword_online = st.text_input(
        "Masukkan NIP atau Nama Pegawai:",
        placeholder="Contoh: 9422011HPL atau ABDULLOH",
        key="keyword_tab2"
    )

    if st.button("🔍 Cari Data di Google Sheets", type="primary"):
        st.session_state.pop("hasil_cari", None)
        if not gsheet_url.strip():
            st.warning("Tempelkan Link Google Sheets Master di panel sebelah kiri terlebih dahulu.")
        elif not keyword_online.strip():
            st.warning("Masukkan NIP atau Nama pegawai yang ingin dicari.")
        else:
            try:
                keyword_clean = keyword_online.strip().upper()
                with st.spinner("Memindai seluruh tab bulan di database..."):
                    db = muat_database(gsheet_url.strip())
                    baris = []
                    for p in db:
                        d = p["df"]
                        if d.empty:
                            continue
                        cocok = d[d["NIP"].str.upper().str.contains(keyword_clean, regex=False)
                                  | d["Nama"].str.upper().str.contains(keyword_clean, regex=False)].copy()
                        if cocok.empty:
                            continue
                        cocok["Bulan"] = p["label"]
                        cocok["_tahun"] = p["tahun"]
                        cocok["_bulan"] = p["bulan"]
                        baris.append(cocok)
                if baris:
                    st.session_state["hasil_cari"] = {
                        "kw": keyword_online.strip(),
                        "df": pd.concat(baris, ignore_index=True),
                    }
                else:
                    st.warning(f"Data '{keyword_online}' tidak ditemukan di tab mana pun pada Google Sheets.")
            except Exception as e:
                st.error(f"Gagal mengakses Google Sheets: {e}")

    hasil = st.session_state.get("hasil_cari")
    if hasil is not None:
        df_all = hasil["df"]

        # Jika kata kunci cocok dengan >1 pegawai, pilih salah satu
        pegawai = df_all[["NIP", "Nama"]].drop_duplicates()
        if len(pegawai) > 1:
            opsi_peg = [f"{r.NIP} — {r.Nama}" for r in pegawai.itertuples()]
            pilih_peg = st.selectbox(f"Ditemukan {len(pegawai)} pegawai, pilih salah satu:", opsi_peg)
            nip_pilih = pilih_peg.split(" — ")[0]
            df_p = df_all[df_all["NIP"] == nip_pilih]
        else:
            df_p = df_all
        nip_aktif, nama_aktif = df_p["NIP"].iloc[0], df_p["Nama"].iloc[0]

        # --- Slicer Tahun ---
        tahun_opsi = sorted(df_p["_tahun"].unique())
        col_th, col_rg = st.columns([1, 3])
        with col_th:
            tahun_pilih = st.multiselect(
                "Slicer Tahun", tahun_opsi, default=tahun_opsi,
                format_func=lambda t: str(t) if t else "Lainnya", key="slicer_tahun_tab2"
            )
        df_t = df_p[df_p["_tahun"].isin(tahun_pilih)].sort_values(["_tahun", "_bulan"]).drop_duplicates(["Bulan"])

        # --- Rentang periode untuk tampilan & unduhan ---
        periode_list = df_t["Bulan"].tolist()
        with col_rg:
            if len(periode_list) >= 2:
                awal, akhir = st.select_slider(
                    "Rentang Periode (tampilan & unduhan)", options=periode_list,
                    value=(periode_list[0], periode_list[-1]), key="rentang_tab2"
                )
                i0, i1 = periode_list.index(awal), periode_list.index(akhir)
                periode_aktif = periode_list[i0:i1 + 1]
            else:
                periode_aktif = periode_list
        df_f = df_t[df_t["Bulan"].isin(periode_aktif)].copy()

        if df_f.empty:
            st.info("Tidak ada data pada tahun/periode yang dipilih.")
        else:
            df_f = tambah_kolom_persen(df_f)
            st.success(f"**{nama_aktif}** ({nip_aktif}) — **{len(df_f)} bulan** riwayat presensi.")

            tot_masuk, tot_efektif = int(df_f["Total Masuk"].sum()), int(df_f["Efektif Hari Kerja"].sum())
            m1, m2, m3, m4, m5 = st.columns(5)
            m1.metric("Total Masuk", f"{tot_masuk} / {tot_efektif} hari")
            m2.metric("Kehadiran", f"{(tot_masuk / tot_efektif * 100 if tot_efektif else 0):.2f}%")
            m3.metric("Total SPPD", f"{int(df_f['SPPD'].sum())} hari")
            m4.metric("Total Cuti", f"{int(df_f['Cuti'].sum())} hari")
            m5.metric("Total Izin", f"{int(df_f['Izin'].sum())} hari")

            df_display = df_f[[
                "NIP", "Nama", "Bulan", "Total Masuk", "Efektif Hari Kerja", "Terlambat (Menit)",
                "Total Tidak Absen Pulang", "SPPD", "Cuti", "Izin",
                "Presentase Kehadiran", "Presentase Jam Kerja",
            ]].copy()
            df_tampil2 = df_display.copy()
            df_tampil2["Presentase Kehadiran"] = (df_tampil2["Presentase Kehadiran"] * 100).map("{:.2f}%".format)
            df_tampil2["Presentase Jam Kerja"] = (df_tampil2["Presentase Jam Kerja"] * 100).map("{:.2f}%".format)
            st.dataframe(df_tampil2, use_container_width=True, hide_index=True)

            label_periode = periode_aktif[0] if len(periode_aktif) == 1 else f"{periode_aktif[0]} - {periode_aktif[-1]}"
            excel_data = format_excel_custom(df_display, nama_pegawai=nama_aktif, nip=nip_aktif, label_periode=label_periode)
            output_name = f"Rekap_Absensi_{str(nama_aktif).strip().replace(' ', '_')}_{label_periode.replace(' - ', '_sd_').replace(' ', '_')}.xlsx"
            st.download_button(
                label=f"📥 Unduh Excel ({label_periode})",
                data=excel_data,
                file_name=output_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
