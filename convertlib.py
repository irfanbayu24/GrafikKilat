"""
convertlib.py — merapikan data sebelum dibandingkan (tanpa Streamlit, sehingga mudah diuji).

  * clean_nip  : NIP/NIK -> angka saja (buang tanda petik, spasi, titik, strip). Hasilnya TEKS agar digit tidak terpotong.
  * clean_name : nama -> tanpa gelar depan/belakang, huruf awal kapital.

Perbaikan dari fungsi lama di aplikasi Absensi:
  * Gelar hanya dihapus bila berdiri sendiri sebagai satu kata. Dulu pola `Dr|Ir|H\\.` tanpa batas kata merusak nama biasa:
    "Irfan" -> "fan", "Irma" -> "ma", "Drajat" -> "ajat".
  * NIP yang tersimpan sebagai ANGKA di Excel dibaca sebagai bilangan bulat, bukan "1.98e+17" (yang dulu menghasilkan "19817").
  * Hasil kosong dikembalikan sebagai kosong (NaN), bukan teks "" yang bisa terbaca sebagai kunci.
  * Huruf awal kapital per kata, aman untuk nama berapostrof/berstrip ("Ma'ruf", "Siti-Aminah"; str.title() -> "Ma'Ruf").
"""
from __future__ import annotations

import re

import numpy as np
import pandas as pd

from checklib import key_text

# Gelar depan: dihapus bila muncul di awal nama (boleh berderet: "Prof. Dr. Ir. H. Budi").
PREFIX_TITLES = frozenset({"dr", "drs", "dra", "drg", "ir", "prof", "h", "hj", "hjh", "kh", "ust", "ustadz", "ustadzah"})
# Gelar belakang (akademik): dihapus di mana pun, asal tertulis dengan titik (S.Kom) atau huruf kapital semua (ST).
SUFFIX_TITLES = frozenset({
    "skom", "mkom", "se", "sh", "st", "mt", "spd", "mpd", "mm", "msi", "ssos", "msc", "phd", "skm", "mkes", "apt",
    "amd", "mh", "sik", "ssi", "spsi", "mpsi",
})

_CUT = re.compile(r"[,;/].*", re.S)
_NON_DIGIT = re.compile(r"[^0-9]")


def _norm(token: str) -> str:
    """'S.Kom.' -> 'skom', 'Ph.D' -> 'phd', 'Hj.' -> 'hj'."""
    return re.sub(r"[^a-z]", "", token.lower())


# ---------------------------------------------------------------------------
# NIP / NIK
# ---------------------------------------------------------------------------
def clean_nip(v):
    """'1980 0101-2005 01 1 001' -> '198001012005011001'. Kosong / tanpa angka -> NaN."""
    digits = _NON_DIGIT.sub("", key_text(v))
    return digits if digits else np.nan


# ---------------------------------------------------------------------------
# Nama
# ---------------------------------------------------------------------------
def _cap(token: str) -> str:
    return "-".join(p[:1].upper() + p[1:].lower() for p in token.split("-"))


def clean_name(v, cut_after_separator: bool = True, proper_case: bool = True):
    """'Prof. Dr. Ir. Drajat Wijaya, M.T.' -> 'Drajat Wijaya'. Kosong / hanya gelar -> NaN.

    cut_after_separator: buang semua teks setelah koma / titik koma / garis miring (biasanya gelar belakang).
    proper_case: huruf awal kapital tiap kata.
    """
    text = key_text(v).replace(" ", " ")
    if not text.strip():
        return np.nan
    if cut_after_separator:
        text = _CUT.sub("", text)
    tokens = text.split()
    i = 0
    while i < len(tokens) and _norm(tokens[i]) in PREFIX_TITLES:
        i += 1
    kept = [t for t in tokens[i:] if not (_norm(t) in SUFFIX_TITLES and ("." in t or t.isupper()))]
    out = " ".join(kept).strip(" .,;:")
    if not out:
        return np.nan
    return " ".join(_cap(t) for t in out.split()) if proper_case else out


# ---------------------------------------------------------------------------
# Seluruh tabel
# ---------------------------------------------------------------------------
def convert(df: pd.DataFrame, nip_cols=(), name_cols=(), *, cut_after_separator: bool = True,
            proper_case: bool = True) -> pd.DataFrame:
    """Salinan `df` dengan kolom NIP dirapikan dan kolom nama dihapus gelarnya. Kolom lain tidak berubah."""
    out = df.copy()
    for c in nip_cols:
        out[c] = out[c].map(clean_nip).astype(object)
    for c in name_cols:
        out[c] = out[c].map(lambda v: clean_name(v, cut_after_separator, proper_case)).astype(object)
    return out


def changed_samples(before: pd.Series, after: pd.Series, n: int = 8) -> pd.DataFrame:
    """Contoh nilai yang berubah (Sebelum, Sesudah) untuk diperiksa pengguna."""
    b = before.map(key_text)
    a = after.map(key_text)
    diff = b != a
    return pd.DataFrame({"Sebelum": b[diff].head(n).to_numpy(), "Sesudah": a[diff].head(n).to_numpy()})


def summarize(before: pd.Series, after: pd.Series) -> dict:
    """Jumlah nilai terisi, yang berubah, dan yang menjadi kosong setelah dirapikan."""
    b = before.map(key_text)
    a = after.map(key_text)
    filled = b != ""
    return {"terisi": int(filled.sum()), "berubah": int(((b != a) & filled).sum()),
            "jadi_kosong": int((filled & (a == "")).sum())}
