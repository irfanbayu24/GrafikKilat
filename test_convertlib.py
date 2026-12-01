"""Tes Convert Data (rapikan NIP, hapus gelar):  python tests/test_convertlib.py"""
import io, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import numpy as np, pandas as pd
import convertlib as cv, sheetlib as sl

fails = 0
def check(name, cond, extra=""):
    global fails
    print(("  ✔ " if cond else "  ✘ GAGAL ") + name, "" if cond else extra)
    fails += (not cond)

N = cv.clean_name

print("== 1. Nama: gelar dihapus, nama biasa tidak rusak")
check("regresi fungsi lama: 'Irfan' tidak jadi 'fan'", N("Irfan Bayu Seno") == "Irfan Bayu Seno", N("Irfan Bayu Seno"))
check("regresi: 'Irma' & 'Drajat' & 'Hendra' utuh", [N("Irma Suryani"), N("Drajat Wijaya"), N("Hendra Gunawan")] == ["Irma Suryani", "Drajat Wijaya", "Hendra Gunawan"],
      [N("Irma Suryani"), N("Drajat Wijaya"), N("Hendra Gunawan")])
check("gelar belakang setelah koma", N("Budi Santoso, S.Kom., M.M.") == "Budi Santoso", N("Budi Santoso, S.Kom., M.M."))
check("gelar depan deret: Prof. Dr. Ir. H.", N("Prof. Dr. Ir. H. Budi Santoso") == "Budi Santoso", N("Prof. Dr. Ir. H. Budi Santoso"))
check("gelar depan + belakang", N("Dr. Drajat Wijaya, M.T.") == "Drajat Wijaya", N("Dr. Drajat Wijaya, M.T."))
check("Hj. / drs. huruf kecil", [N("Hj. Siti Aminah"), N("drs. ahmad fauzi")] == ["Siti Aminah", "Ahmad Fauzi"], [N("Hj. Siti Aminah"), N("drs. ahmad fauzi")])
check("gelar belakang tanpa koma (S.Kom, ST kapital)", [N("Budi Santoso S.Kom"), N("BUDI SANTOSO ST")] == ["Budi Santoso", "Budi Santoso"], [N("Budi Santoso S.Kom"), N("BUDI SANTOSO ST")])
check("inisial di tengah nama tidak dianggap gelar ('H.' di tengah)", N("Budi H. Santoso") == "Budi H. Santoso", N("Budi H. Santoso"))
check("'St' tanpa titik & bukan kapital semua tetap (bagian nama)", N("Mohammad St Pratama") == "Mohammad St Pratama", N("Mohammad St Pratama"))
check("huruf awal kapital aman untuk apostrof & strip", N("ma'ruf hidayat") == "Ma'ruf Hidayat" and N("SITI-AMINAH") == "Siti-Aminah", (N("ma'ruf hidayat"), N("SITI-AMINAH")))
check("spasi ganda & titik di akhir dirapikan", N("  Budi   Santoso. ") == "Budi Santoso", N("  Budi   Santoso. "))
check("kosong / NaN / hanya gelar -> NaN", all(pd.isna(N(x)) for x in [None, np.nan, "", "   ", "Dr.", "Prof. Dr."]))
check("tanpa potong setelah koma: teks dipertahankan", N("Santoso, Budi", cut_after_separator=False) == "Santoso, Budi", N("Santoso, Budi", cut_after_separator=False))
check("tanpa huruf kapital: huruf asli dipertahankan", N("dr. budi SANTOSO", proper_case=False) == "budi SANTOSO", N("dr. budi SANTOSO", proper_case=False))
check("nama bukan teks (angka) tidak error", N(123) == "123")

print("== 2. NIP: angka saja, teks")
P = cv.clean_nip
check("tanda petik, spasi, titik, strip dibuang", P("'1980 0101-2005.01 1 001") == "198001012005011001", P("'1980 0101-2005.01 1 001"))
check("kutip dua / kutip pintar Excel", P("“198001012005011001”") == "198001012005011001", P("“198001012005011001”"))
check("angka bulat Excel (int) -> teks penuh", P(198001012005011001) == "198001012005011001", P(198001012005011001))
check("float bulat (dari kolom bercampur kosong) tidak jadi '1.98e+17'", P(123456789012345.0) == "123456789012345", P(123456789012345.0))
check("nol di depan dipertahankan", P("'0012345") == "0012345", P("'0012345"))
check("kosong / tanpa angka -> NaN", all(pd.isna(P(x)) for x in [None, np.nan, "", "-", "n/a"]))

print("== 3. Seluruh tabel")
df = pd.DataFrame({"NIP": ["'1980 0101 2005 01 1 001", "199002022010012002", None],
                   "Nama": ["Dr. Irfan Bayu, S.Kom", "Siti Aminah, M.M.", "Hj. Dewi"],
                   "Unit": ["A", "B", "C"], "Telepon": ["0812", "0813", "0814"]})
out = cv.convert(df, ["NIP"], ["Nama"])
check("NIP & Nama dikonversi, kolom lain utuh", out["NIP"].tolist()[:2] == ["198001012005011001", "199002022010012002"] and pd.isna(out["NIP"].iloc[2])
      and out["Nama"].tolist() == ["Irfan Bayu", "Siti Aminah", "Dewi"] and out["Unit"].tolist() == ["A", "B", "C"], out.to_dict("list"))
check("data asli tidak berubah", df["NIP"].iloc[0] == "'1980 0101 2005 01 1 001" and df["Nama"].iloc[0] == "Dr. Irfan Bayu, S.Kom")
check("tanpa pilihan kolom = tidak ada perubahan", cv.convert(df).equals(df))
sm = cv.summarize(df["NIP"], out["NIP"])
check("ringkasan NIP: 2 terisi, 1 berubah (yang bertanda petik)", sm == {"terisi": 2, "berubah": 1, "jadi_kosong": 0}, sm)
smn = cv.summarize(df["Nama"], out["Nama"])
check("ringkasan nama: 3 terisi, 3 berubah", smn == {"terisi": 3, "berubah": 3, "jadi_kosong": 0}, smn)
smk = cv.summarize(pd.Series(["-", "198001012005011001"]), pd.Series([np.nan, "198001012005011001"]))
check("ringkasan: nilai yang jadi kosong terhitung", smk == {"terisi": 2, "berubah": 1, "jadi_kosong": 1}, smk)
smp = cv.changed_samples(df["Nama"], out["Nama"], n=2)
check("contoh perubahan (Sebelum/Sesudah) dibatasi n", smp.shape == (2, 2) and smp["Sebelum"].iloc[0] == "Dr. Irfan Bayu, S.Kom" and smp["Sesudah"].iloc[0] == "Irfan Bayu", smp)

print("== 4. Ujung ke ujung lewat Excel (NIP tetap utuh sebagai teks)")
raw = pd.DataFrame([["NIP", "Nama"], ["'198001012005011001", "Dr. Budi, S.T."], [199002022010012002, "Ani"]], dtype=object)
d, _ = sl.build_dataframe(raw, 0, False, False, infer=False)
res = cv.convert(d, ["NIP"], ["Nama"])
back = pd.read_excel(io.BytesIO(sl.to_excel_sheets({"Export_Data": res})), sheet_name="Export_Data", dtype=object)
check("file Excel hasil: NIP 18 digit utuh (teks), nama tanpa gelar", back["NIP"].tolist() == ["198001012005011001", "199002022010012002"] and back["Nama"].tolist() == ["Budi", "Ani"], back.to_dict("list"))
inj = cv.convert(pd.DataFrame({"Nama": ["=HYPERLINK(\"http://x\")"]}), [], ["Nama"])
back = pd.read_excel(io.BytesIO(sl.to_excel_sheets({"E": inj})), dtype=object)
check("teks berawalan '=' tetap berupa teks (bukan rumus) setelah ditulis ke Excel", str(back["Nama"].iloc[0]).startswith("="), back.to_dict("list"))

print("== 5. Kinerja (100.000 baris)")
import time as _t
big = pd.DataFrame({"NIP": ["'1980 0101 2005 01 1 %03d" % (i % 1000) for i in range(100000)],
                    "Nama": ["Dr. Budi Santoso %d, S.Kom" % i for i in range(100000)]})
t0 = _t.time(); cv.convert(big, ["NIP"], ["Nama"]); el = _t.time() - t0; print(f"    {el:.1f} dtk")
check("selesai dalam waktu wajar (< 20 dtk)", el < 20, el)

print("\nHASIL:", "SEMUA PENGUJIAN LULUS" if fails == 0 else f"{fails} GAGAL")
sys.exit(1 if fails else 0)
