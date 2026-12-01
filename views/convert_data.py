"""
views/convert_data.py — menu "Convert Data": rapikan NIP (angka saja), hapus gelar pada nama, pilih kolom, unduh Excel.

Cocok dipakai sebelum Cek Absensi: NIP/NIK dibuat seragam dan nama dibersihkan dari gelar.
"""
import hashlib

import pandas as pd
import streamlit as st

import checklib
import convertlib
import durlib
import sheetlib as sl
from views.common import DF_KW, esc_md, remembered_upload

PREVIEW_ROWS = 10


@st.cache_data(show_spinner="Membaca berkas…", max_entries=4, ttl=1800)
def cached_load(filename: str, data: bytes):
    return sl.load_workbook(sl.validate_upload(filename, data), data)


@st.cache_data(show_spinner=False, max_entries=8, ttl=1800)
def cached_frame(file_key, header_row, _raw):
    """Tabel apa adanya (tanpa tebak tipe) agar NIP/kode tidak berubah; baris Total/Jumlah tidak dibuang."""
    return sl.build_dataframe(_raw, header_row, False, False, infer=False)


def show_df(data: pd.DataFrame) -> None:
    st.dataframe(data, hide_index=True, **DF_KW)


def render_howto() -> None:
    with st.expander("📘 Cara pakai", expanded=True):
        st.markdown(
            "1. Unggah file Excel/CSV yang ingin dirapikan.\n"
            "2. (Opsional) pilih kolom **NIP/NIK** untuk dijadikan angka saja — tanda petik, spasi, titik, dan strip dibuang.\n"
            "3. (Opsional) pilih kolom **Nama** untuk dihapus gelarnya (Dr., Ir., H., S.Kom, M.M., dst.) dan dirapikan huruf kapitalnya.\n"
            "4. Pilih kolom yang ingin diekspor, tekan **Proses Data**, lalu unduh hasilnya dalam format Excel.\n\n"
            "Tanpa memilih kolom konversi, menu ini hanya memilih kolom untuk diekspor.\n\n"
            "**Tips:** hasil rapi bisa langsung dipakai di menu **Cek Absensi**. NIP hasilnya berupa *teks* sehingga 16–18 digit "
            "tidak terpotong oleh Excel."
        )
    st.caption("🔒 Berkas hanya diproses di memori server selama sesi ini dan tidak disimpan permanen.")


def render() -> None:
    st.title("🔄 Convert Data")
    st.caption("Rapikan NIP, hapus gelar pada nama, dan pilih kolom yang ingin diekspor.")

    mem = remembered_upload("cv", "Unggah file yang ingin dikonversi", list(sl.ALLOWED_EXTENSIONS),
                            help="Format: " + ", ".join("." + e for e in sl.ALLOWED_EXTENSIONS))
    if not mem:
        render_howto()
        return
    name, data = mem
    try:
        sheets, notes = cached_load(name, data)
    except sl.SpreadsheetError as e:
        st.error(f"❌ {esc_md(e)}")
        return
    except Exception:
        st.error("❌ Berkas tidak dapat dibaca. Pastikan berkas tidak rusak.")
        return
    for note in notes:
        st.warning(esc_md(note))
    usable = [n for n, d in sheets.items() if not d.dropna(how="all").empty]
    if not usable:
        st.warning("Berkas ini tidak memiliki sheet yang berisi data.")
        return

    file_id = hashlib.md5(data).hexdigest()[:8]
    sheet = st.selectbox("Sheet", usable, key=f"cv_sheet_{file_id}") if len(usable) > 1 else usable[0]
    fk = f"{file_id}_{sheet}"
    raw = sheets[sheet]
    session_hdr = durlib.find_session_header(raw)
    guess = session_hdr if session_hdr is not None else sl.guess_header_row(raw)
    header_row = guess
    if st.checkbox("Atur baris header manual", key=f"cv_man_{fk}"):
        header_row = int(st.number_input("Baris header (1 = baris pertama)", 1, len(raw), guess + 1, key=f"cv_hdr_{fk}")) - 1
    else:
        st.caption(f"Header terdeteksi di baris {guess + 1}.")
    df, _ = cached_frame(fk, header_row, raw)
    if df.empty:
        st.warning("Tidak ada data setelah header. Coba atur baris header secara manual.")
        return
    cols = list(df.columns)
    st.caption(f"📄 {esc_md(name)} · {len(df):,} baris · {len(cols)} kolom")

    st.markdown("#### 👀 Pratinjau data asli")
    show_df(df.head(PREVIEW_ROWS))

    st.markdown("#### 🔧 Konversi (opsional)")
    c1, c2 = st.columns(2)
    nip_cols = c1.multiselect("Kolom NIP/NIK yang dirapikan (jadi angka saja)", cols, key=f"cv_nip_{fk}",
                              help="Membuang tanda petik, spasi, titik, strip, dan huruf. Hasilnya teks agar digit tidak terpotong.")
    name_cols = c2.multiselect("Kolom nama yang dihapus gelarnya", cols, key=f"cv_name_{fk}",
                               help="Menghapus gelar depan (Dr., Ir., H., Hj., Prof.) dan belakang (S.Kom, M.M., S.T., dst.).")
    both = [c for c in nip_cols if c in name_cols]
    if both:
        st.warning("Kolom yang sama dipilih sebagai NIP dan nama: " + ", ".join(esc_md(c) for c in both)
                   + ". Pilih salah satu saja.")
    cut = proper = True
    if name_cols:
        o1, o2 = st.columns(2)
        cut = o1.checkbox("Buang teks setelah koma / titik koma / garis miring (biasanya gelar belakang)", True,
                          key=f"cv_cut_{fk}")
        proper = o2.checkbox("Rapikan huruf: awal kata kapital", True, key=f"cv_case_{fk}")
    for c in nip_cols:
        n_bad = checklib.precision_warning_count(df[c])
        if n_bad:
            st.warning(f"⚠️ Kolom **{esc_md(c)}** memuat {n_bad:,} nilai berupa **angka ≥ 16 digit**. Excel hanya menyimpan 15 digit "
                       "signifikan, jadi digit belakangnya mungkin sudah berubah menjadi nol sebelum file ini diunggah. "
                       "Isi ulang kolom itu dari sumber aslinya (format *Teks*).")

    st.markdown("#### 📋 Kolom yang diekspor")
    picked = st.multiselect("Daftar kolom", cols, default=cols, key=f"cv_cols_{fk}")

    sig = hashlib.md5(repr((fk, header_row, tuple(nip_cols), tuple(name_cols), cut, proper, tuple(picked))).encode()).hexdigest()
    if st.button("Proses Data", key="cv_run"):
        if not picked:
            st.warning("⚠️ Pilih minimal 1 kolom untuk diekspor.")
        elif both:
            st.warning("⚠️ Perbaiki pilihan kolom di atas lebih dulu.")
        else:
            try:
                result = convertlib.convert(df, nip_cols, name_cols, cut_after_separator=cut, proper_case=proper)
            except Exception:
                st.error("❌ Terjadi kesalahan saat mengonversi. Periksa pilihan kolom lalu coba lagi.")
                return
            stats = {c: convertlib.summarize(df[c], result[c]) for c in [*nip_cols, *name_cols]}
            samples = {c: convertlib.changed_samples(df[c], result[c]) for c in [*nip_cols, *name_cols]}
            st.session_state["cv_result"] = (sig, result[picked], stats, samples,
                                             sl.to_excel_sheets({"Export_Data": result[picked]}))

    ready = st.session_state.get("cv_result")
    if not ready:
        return
    if ready[0] != sig:
        st.info("Pengaturan berubah. Tekan **Proses Data** lagi untuk memperbarui hasil.")
        return
    _, out, stats, samples, xlsx = ready
    st.success("✅ Proses konversi dan pemilihan kolom berhasil!")
    for c, s in stats.items():
        kind = "NIP" if c in nip_cols else "Nama"
        msg = f"**{esc_md(c)}** ({kind}): {s['terisi']:,} terisi · {s['berubah']:,} dirapikan"
        if s["jadi_kosong"]:
            msg += f" · ⚠️ {s['jadi_kosong']:,} menjadi kosong (tidak ada angka/nama yang tersisa)"
        st.caption(msg)
    shown = {c: s for c, s in samples.items() if not s.empty}
    if shown:
        with st.expander("🔍 Contoh perubahan (periksa sebelum diunduh)"):
            for c, s in shown.items():
                st.markdown(f"**{esc_md(c)}**")
                show_df(s)
    st.markdown("#### 📋 Pratinjau hasil akhir")
    show_df(out.head(PREVIEW_ROWS))
    st.download_button("📥 Unduh hasil (.xlsx)", xlsx, file_name="data_hasil_export.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="cv_dl")
