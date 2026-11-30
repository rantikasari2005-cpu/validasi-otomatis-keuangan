import streamlit as st
import pandas as pd

# --- KONFIGURASI HALAMAN & HILANGKAN SIDEBAR ---
st.set_page_config(
    page_title="Auto-Check Laporan Keuangan",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Injeksi CSS untuk menghilangkan sidebar dan menu default Streamlit
hide_streamlit_style = """
    <style>
        [data-testid="collapsedControl"] {display: none;}
        section[data-testid="stSidebar"] {display: none;}
        #MainMenu {display: none;}
        footer {display: none;}
    </style>
"""
st.markdown(hide_streamlit_style, unsafe_allow_html=True)


# --- FUNGSI BANTU ---
def rupiah(angka):
    """Format angka menjadi teks rupiah, contoh: Rp -2,500,000"""
    return f"Rp {angka:,.0f}"


def buat_excel_uji_coba():
    """Membuat file Excel contoh yang sengaja berisi kesalahan."""
    import io
    neraca = pd.DataFrame({
        "Akun": ["Kas di Tangan", "Piutang Usaha", "Hutang Bank",
                 "Modal Awal", "Total Aset", "Total Pasiva"],
        "Kategori": ["Aset", "Aset", "Aset", "Pasiva",
                     "Total Aset", "Total Pasiva"],
        "Saldo": [-2500000, 15000000, 20000000, 25000000,
                  32500000, 25000000],
    })
    trial = pd.DataFrame({
        "Akun": ["Kas di Tangan", "Piutang Usaha", "Hutang Bank", "Modal Awal"],
        "Saldo": [5000000, 15000000, 20000000, 25000000],
    })
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        neraca.to_excel(writer, sheet_name="Neraca", index=False)
        trial.to_excel(writer, sheet_name="Trial_Balance", index=False)
    return buffer.getvalue()


# Kata kunci untuk mengenali jenis akun
KATA_PASIVA = r"\b(hutang|utang|modal|laba ditahan)\b"
KATA_ASET = r"\b(kas|piutang|persediaan|peralatan|kendaraan|gedung|tanah)\b"


def validasi(neraca, trial):
    """Memeriksa laporan. Mengembalikan (daftar_error, daftar_warning)."""
    errors, warnings = [], []

    # 1. Cek kolom yang wajib ada
    if not {"Akun", "Kategori", "Saldo"}.issubset(neraca.columns):
        errors.append("Sheet 'Neraca' harus memiliki kolom: Akun, Kategori, Saldo.")
    if not {"Akun", "Saldo"}.issubset(trial.columns):
        errors.append("Sheet 'Trial_Balance' harus memiliki kolom: Akun, Saldo.")
    if errors:
        return errors, warnings

    neraca = neraca.copy()
    trial = trial.copy()
    neraca["Saldo"] = pd.to_numeric(neraca["Saldo"], errors="coerce")
    trial["Saldo"] = pd.to_numeric(trial["Saldo"], errors="coerce")
    neraca["Kategori"] = neraca["Kategori"].astype(str).str.strip()
    detail = neraca[neraca["Kategori"].isin(["Aset", "Pasiva"])]

    # 2. Saldo kas tidak boleh minus
    for _, baris in detail.iterrows():
        if "kas" in str(baris["Akun"]).lower() and baris["Saldo"] < 0:
            errors.append(f"Saldo {baris['Akun']} bernilai minus ({rupiah(baris['Saldo'])}).")

    # 3. Neraca harus balance: Total Aset = Total Pasiva
    def ambil_total(nama_total, nama_kategori):
        baris = neraca[neraca["Kategori"] == nama_total]
        if len(baris) > 0:
            return baris["Saldo"].iloc[0]
        return detail[detail["Kategori"] == nama_kategori]["Saldo"].sum()

    total_aset = ambil_total("Total Aset", "Aset")
    total_pasiva = ambil_total("Total Pasiva", "Pasiva")
    selisih = total_aset - total_pasiva
    akun_dugaan = None

    if abs(selisih) > 0:
        pesan = f"Neraca selisih {rupiah(abs(selisih))}"
        # Cari akun yang angkanya berbeda antara neraca dan trial balance
        gabung = detail.merge(trial, on="Akun", suffixes=("_neraca", "_tb"))
        gabung["beda"] = gabung["Saldo_tb"] - gabung["Saldo_neraca"]
        beda = gabung[gabung["beda"].abs() > 0]
        if len(beda) > 0:
            terdekat = (beda["beda"].abs() - abs(selisih)).abs().idxmin()
            akun_dugaan = beda.loc[terdekat]
            pesan += (f" — kemungkinan dari akun {akun_dugaan['Akun']} "
                      f"(total di neraca {rupiah(akun_dugaan['Saldo_neraca'])}, "
                      f"tapi detail di trial balance {rupiah(akun_dugaan['Saldo_tb'])}).")
        else:
            pesan += ". Periksa kembali nominal dan klasifikasi akun."
        errors.append(pesan)

    # 4. Salah klasifikasi akun
    for _, baris in detail.iterrows():
        nama = str(baris["Akun"]).lower()
        if baris["Kategori"] == "Aset" and pd.Series([nama]).str.contains(KATA_PASIVA).iloc[0]:
            errors.append(f"Akun salah klasifikasi: '{baris['Akun']}' masuk ke 'Aset', seharusnya masuk ke 'Pasiva'.")
        if baris["Kategori"] == "Pasiva" and pd.Series([nama]).str.contains(KATA_ASET).iloc[0]:
            errors.append(f"Akun salah klasifikasi: '{baris['Akun']}' masuk ke 'Pasiva', seharusnya masuk ke 'Aset'.")

    # 5. Peringatan: akun tidak cocok antara neraca dan trial balance
    for akun in set(detail["Akun"]) - set(trial["Akun"]):
        warnings.append(f"Akun '{akun}' ada di Neraca tetapi tidak ada di Trial Balance.")
    for akun in set(trial["Akun"]) - set(detail["Akun"]):
        warnings.append(f"Akun '{akun}' ada di Trial Balance tetapi tidak ada di Neraca.")
    gabung = detail.merge(trial, on="Akun", suffixes=("_neraca", "_tb"))
    for _, baris in gabung[gabung["Saldo_neraca"] != gabung["Saldo_tb"]].iterrows():
        if akun_dugaan is None or baris["Akun"] != akun_dugaan["Akun"]:
            warnings.append(f"Saldo '{baris['Akun']}' berbeda: neraca {rupiah(baris['Saldo_neraca'])}, "
                            f"trial balance {rupiah(baris['Saldo_tb'])}.")
    return errors, warnings


# --- UI APLIKASI UTAMA ---
st.title("📊 Validasi Otomatis Laporan Keuangan")
st.markdown("""
Aplikasi web untuk memeriksa laporan keuangan dari kesalahan umum secara otomatis.
**Alur:** Upload Excel ➡️ Cek Otomatis ➡️ Lihat Hasil (Error/Warning/Lolos) ➡️ Perbaiki & Upload Ulang.
""")
st.divider()

kolom_info, kolom_unduh = st.columns([1.2, 1])
with kolom_info:
    st.info("💡 **Ingin mencoba aplikasi ini?** Unduh file Excel template di bawah ini yang sudah "
            "sengaja disisipkan beberapa kesalahan (Kas minus, salah klasifikasi, dan selisih), "
            "lalu coba upload ke dalam sistem.")
with kolom_unduh:
    st.download_button(
        label="📥 Unduh Excel Uji Coba",
        data=buat_excel_uji_coba(),
        file_name="Laporan_Keuangan_Uji_Coba.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

st.divider()
file = st.file_uploader("Upload File Laporan Keuangan (Excel: .xlsx)", type=["xlsx"])

if file is not None:
    try:
        sheets = pd.read_excel(file, sheet_name=None)
    except Exception:
        st.error("File tidak dapat dibaca. Pastikan formatnya .xlsx.")
        st.stop()

    if "Neraca" not in sheets or "Trial_Balance" not in sheets:
        st.error("File harus memiliki dua sheet bernama 'Neraca' dan 'Trial_Balance'.")
        st.stop()

    neraca = sheets["Neraca"]
    trial = sheets["Trial_Balance"]
    st.success("File berhasil diunggah. Memulai pemeriksaan otomatis...")

    st.subheader("Hasil Pemeriksaan")
    errors, warnings = validasi(neraca, trial)

    if errors:
        st.error("🚨 **DITEMUKAN KESALAHAN (ERROR):**")
        st.markdown("\n".join(f"- {e}" for e in errors))
    if warnings:
        st.warning("⚠️ **PERHATIAN (WARNING):**")
        st.markdown("\n".join(f"- {w}" for w in warnings))
    if not errors and not warnings:
        st.success("✅ **LOLOS:** Tidak ditemukan kesalahan pada laporan keuangan.")
    if errors or warnings:
        st.info("💡 Silakan perbaiki file Excel Anda berdasarkan catatan di atas, lalu upload ulang.")

    st.divider()
    st.subheader("📈 Ringkasan Data yang Diupload")
    tab1, tab2, tab3 = st.tabs(["Tabel Neraca", "Tabel Trial Balance", "Grafik Saldo Akun"])
    with tab1:
        st.dataframe(neraca, use_container_width=True)
    with tab2:
        st.dataframe(trial, use_container_width=True)
    with tab3:
        data_grafik = neraca[neraca["Kategori"].isin(["Aset", "Pasiva"])].set_index("Akun")["Saldo"]
        st.bar_chart(data_grafik)
