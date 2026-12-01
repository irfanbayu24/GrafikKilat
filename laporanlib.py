"""Laporan hasil compare DUK vs Zoom (tanpa Streamlit).

Tabel keluaran:
Nama | Unit Kerja | Waktu Bergabung | Waktu Keluar Terakhir | Durasi | Keterangan | Catatan

Aturan keterangan (sesuai legenda warna):
  MERAH  -> Tidak Hadir Zoom                      (ada di DUK, tidak ada di Zoom)
  KUNING -> Durasi Zoom Dibawah 45 Menit
  BIRU   -> Join Zoom diatas Jam 10 (Masuk Waiting Room)

Satu orang bisa kena KUNING dan BIRU sekaligus: keterangan memuat keduanya,
warna baris mengikuti prioritas MERAH > KUNING > BIRU.
"""
from __future__ import annotations

import io
from dataclasses import dataclass, field
from datetime import time

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

KOLOM_LAPORAN = [
    "Nama", "Unit Kerja", "Waktu Bergabung", "Waktu Keluar Terakhir",
    "Durasi", "Keterangan", "Catatan",
]

KET_TIDAK_HADIR = "Tidak Hadir Zoom"
KET_DURASI = "Durasi Zoom Dibawah 45 Menit"
KET_TERLAMBAT = "Join Zoom diatas Jam 10 (Masuk Waiting Room)"

WARNA = {"merah": "FF0000", "kuning": "FFFF00", "biru": "00FFFF"}
WARNA_HEADER = "FF9900"


@dataclass
class Aturan:
    min_durasi_menit: int = 45
    batas_jam_join: time = field(default_factory=lambda: time(10, 0))


def _ke_datetime(seri: pd.Series) -> pd.Series:
    return pd.to_datetime(seri, errors="coerce", dayfirst=True)


def _ke_menit(seri: pd.Series) -> pd.Series:
    """Durasi -> menit. Terima angka (menit), 'HH:MM:SS', atau Timedelta."""
    def satu(v):
        if pd.isna(v):
            return float("nan")
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, pd.Timedelta):
            return v.total_seconds() / 60
        if isinstance(v, time):
            return v.hour * 60 + v.minute + v.second / 60
        td = pd.to_timedelta(str(v).strip(), errors="coerce")
        if pd.isna(td):
            try:
                return float(str(v).replace(",", "."))
            except ValueError:
                return float("nan")
        return td.total_seconds() / 60
    return seri.map(satu)


def _fmt_durasi(menit: float) -> str:
    if pd.isna(menit):
        return ""
    total = int(round(menit))
    return f"{total // 60} jam {total % 60} menit" if total >= 60 else f"{total} menit"


def buat_laporan(
    duk: pd.DataFrame,
    zoom: pd.DataFrame,
    kunci_duk: str,
    kunci_zoom: str,
    kol_nama: str = "Nama",
    kol_unit: str = "Unit Kerja",
    kol_join: str = "Waktu Bergabung",
    kol_keluar: str = "Waktu Keluar Terakhir",
    kol_durasi: str = "Durasi",
    aturan: Aturan | None = None,
) -> pd.DataFrame:
    """Cocokkan DUK (acuan) dengan Zoom lewat kolom kunci, lalu beri keterangan.

    Kolom nama/unit diambil dari DUK. Waktu & durasi diambil dari Zoom.
    Bila satu kunci muncul berkali-kali di Zoom (masuk-keluar), diambil join
    paling awal, keluar paling akhir, dan durasi dijumlahkan.
    """
    aturan = aturan or Aturan()

    z = zoom.copy()
    z["_k"] = z[kunci_zoom].astype(str).str.strip().str.lower()
    z = z[z["_k"].ne("") & z["_k"].ne("nan")]
    z["_join"] = _ke_datetime(z[kol_join])
    z["_keluar"] = _ke_datetime(z[kol_keluar])
    z["_menit"] = _ke_menit(z[kol_durasi])
    agg = z.groupby("_k").agg(
        join=("_join", "min"), keluar=("_keluar", "max"),
        menit=("_menit", lambda s: s.sum(min_count=1)),
    )

    baris = []
    for _, r in duk.iterrows():
        k = str(r[kunci_duk]).strip().lower()
        nama = r.get(kol_nama, "")
        unit = r.get(kol_unit, "")
        if k in agg.index:
            a = agg.loc[k]
            ket = []
            if pd.notna(a["menit"]) and a["menit"] < aturan.min_durasi_menit:
                ket.append(KET_DURASI)
            if pd.notna(a["join"]) and a["join"].time() > aturan.batas_jam_join:
                ket.append(KET_TERLAMBAT)
            baris.append({
                "Nama": nama, "Unit Kerja": unit,
                "Waktu Bergabung": a["join"], "Waktu Keluar Terakhir": a["keluar"],
                "Durasi": _fmt_durasi(a["menit"]),
                "Keterangan": "; ".join(ket), "Catatan": "",
            })
        else:
            baris.append({
                "Nama": nama, "Unit Kerja": unit, "Waktu Bergabung": pd.NaT,
                "Waktu Keluar Terakhir": pd.NaT, "Durasi": "",
                "Keterangan": KET_TIDAK_HADIR, "Catatan": "",
            })
    return pd.DataFrame(baris, columns=KOLOM_LAPORAN)


def _warna_baris(ket: str) -> str | None:
    if KET_TIDAK_HADIR in ket:
        return WARNA["merah"]
    if KET_DURASI in ket:
        return WARNA["kuning"]
    if KET_TERLAMBAT in ket:
        return WARNA["biru"]
    return None


def ke_excel(laporan: pd.DataFrame) -> bytes:
    """Excel dengan header oranye, filter, dan pewarnaan baris + legenda."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Laporan"
    tipis = Side(style="thin", color="999999")
    garis = Border(left=tipis, right=tipis, top=tipis, bottom=tipis)

    for c, judul in enumerate(KOLOM_LAPORAN, 1):
        sel = ws.cell(row=1, column=c, value=judul)
        sel.font = Font(bold=True)
        sel.fill = PatternFill("solid", fgColor=WARNA_HEADER)
        sel.alignment = Alignment(horizontal="center", vertical="center")
        sel.border = garis

    for i, row in enumerate(laporan.itertuples(index=False), 2):
        warna = _warna_baris(str(row[5]))
        for c, v in enumerate(row, 1):
            if pd.isna(v):
                v = None
            elif isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            sel = ws.cell(row=i, column=c, value=v)
            sel.border = garis
            if isinstance(v, __import__("datetime").datetime):
                sel.number_format = "dd/mm/yyyy hh:mm:ss"
            if warna:
                sel.fill = PatternFill("solid", fgColor=warna)

    ws.auto_filter.ref = f"A1:{get_column_letter(len(KOLOM_LAPORAN))}{len(laporan) + 1}"
    ws.freeze_panes = "A2"
    for c, lebar in enumerate([32, 22, 22, 22, 16, 46, 24], 1):
        ws.column_dimensions[get_column_letter(c)].width = lebar

    # Legenda di bawah tabel
    r = len(laporan) + 3
    for warna, teks in [(WARNA["merah"], KET_TIDAK_HADIR), (WARNA["kuning"], KET_DURASI),
                        (WARNA["biru"], KET_TERLAMBAT)]:
        ws.cell(row=r, column=1).fill = PatternFill("solid", fgColor=warna)
        ws.cell(row=r, column=2, value=teks)
        r += 1

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def gaya_dataframe(laporan: pd.DataFrame):
    """Pandas Styler untuk st.dataframe: baris diwarnai sesuai keterangan."""
    def f(row):
        w = _warna_baris(str(row["Keterangan"]))
        css = f"background-color: #{w}; color: black" if w else ""
        return [css] * len(row)
    return laporan.style.apply(f, axis=1)
