import streamlit as st
import pandas as pd
from datetime import datetime
from dateutil.relativedelta import relativedelta
import io

# Konfigurasi Halaman Web
st.set_page_config(page_title="Rekap Balita Posyandu", page_icon="👶", layout="wide")

st.title("👶 Aplikasi Rekap Data Balita Posyandu")
st.markdown("Unggah file sistem (e-PPGBM / Sigizi / Excel), atur kriteria umur, dan unduh hasil rekapnya dalam bentuk Excel yang sudah rapi.")

st.info("💡 **Cara Pakai:** Sesuaikan pengaturan di panel sebelah kiri terlebih dahulu, lalu unggah file Posyandu Anda di kotak bagian tengah.")

# Fungsi Bantuan untuk menerjemahkan bulan ke teks "X Tahun Y Bulan"
def format_umur(bulan_total):
    tahun = bulan_total // 12
    bulan = bulan_total % 12
    if tahun == 0:
        return f"{bulan} bulan"
    elif bulan == 0:
        return f"{tahun} tahun"
    else:
        return f"{tahun} tahun {bulan} bulan"

# Fungsi Parser Robust Multi-Format (HTML Table, Excel asli, CSV)
def parse_file_robust(file_bytes):
    # 1. Coba baca sebagai HTML table menggunakan BytesIO
    try:
        dfs = pd.read_html(io.BytesIO(file_bytes))
        if dfs and len(dfs) > 0:
            return dfs[0]
    except Exception:
        pass

    # 2. Coba baca sebagai HTML table menggunakan StringIO (berbagai encoding)
    for enc in ["utf-8", "latin-1", "cp1252"]:
        try:
            text = file_bytes.decode(enc, errors="ignore")
            dfs = pd.read_html(io.StringIO(text))
            if dfs and len(dfs) > 0:
                return dfs[0]
        except Exception:
            pass

    # 3. Coba baca sebagai file Excel asli (.xlsx / .xls binary)
    try:
        return pd.read_excel(io.BytesIO(file_bytes))
    except Exception:
        pass

    # 4. Coba baca sebagai CSV
    for enc in ["utf-8", "latin-1", "cp1252"]:
        try:
            return pd.read_csv(io.BytesIO(file_bytes), encoding=enc)
        except Exception:
            pass

    raise ValueError("Format file tidak dikenali atau tidak berisi tabel data.")

# --- BAGIAN PENGATURAN UI (SIDEBAR) ---
with st.sidebar:
    st.header("⚙️ Pengaturan Data")
    st.markdown("---")
    
    # 1. Input Tanggal Patokan
    st.subheader("1. Tanggal Patokan")
    target_date = st.date_input(
        "Hitung umur anak per tanggal berapa?", 
        value=datetime.today(),
        format="DD/MM/YYYY",
        help="Umur setiap anak akan dihitung secara akurat berdasarkan tanggal yang Anda pilih di sini. Biasanya diisi dengan tanggal kegiatan Posyandu dilakukan."
    )
    st.caption("ℹ️ *Secara bawaan (default), ini adalah tanggal hari ini.*")
    
    st.markdown("---")
    
    # 2. Input Filter Umur
    st.subheader("2. Pembatasan Umur")
    use_filter = st.checkbox(
        "Batasi anak yang dimasukkan ke Excel?", 
        value=True,
        help="Jika DICENTANG: Anda bisa memilih rentang usia balita yang ingin direkap.\nJika KOSONG (Tidak Dicentang): SEMUA anak di dalam file akan dimasukkan tanpa peduli umurnya."
    )
    
    if use_filter:
        st.warning("Peringatan: Anak yang usianya berada di luar batas bawah dan atas ini **TIDAK AKAN** dimasukkan ke dalam file Excel hasil akhir.")
        col1, col2 = st.columns(2)
        with col1:
            min_months = st.number_input("Batas Paling Muda (Bulan)", min_value=0, value=17, step=1, help="Ketik angka minimal dalam hitungan bulan.")
            st.markdown(f"<span style='color: #2e86c1;'>✨ <b>{format_umur(min_months)}</b></span>", unsafe_allow_html=True)
            
        with col2:
            max_months = st.number_input("Batas Paling Tua (Bulan)", min_value=0, value=59, step=1, help="Ketik angka maksimal dalam hitungan bulan.")
            st.markdown(f"<span style='color: #c0392b;'>✨ <b>{format_umur(max_months)}</b></span>", unsafe_allow_html=True)
            
        if min_months > max_months:
            st.error("Batas usia muda tidak boleh lebih besar dari batas usia tua!")
    else:
        st.success("✅ Semua umur balita akan dimasukkan ke dalam rekap.")
        min_months = 0
        max_months = 9999

# --- BAGIAN UPLOAD FILE ---
st.markdown("### 📂 Masukkan File Posyandu")
uploaded_files = st.file_uploader(
    "Klik untuk memilih file, atau tarik dan lepas file di sini (.txt, .xls, .html, .xlsx)", 
    accept_multiple_files=True,
    help="Anda bisa memasukkan banyak file sekaligus. Tahan tombol CTRL di keyboard untuk memilih banyak file."
)

if uploaded_files:
    jumlah_file = len(uploaded_files)
    st.info(f"✅ Sukses membaca **{jumlah_file} file**. Data siap untuk digabungkan!")

if uploaded_files and st.button("🚀 Proses Semua Data Sekarang", type="primary", use_container_width=True):
    # Validasi error jika input umur ngaco
    if use_filter and min_months > max_months:
        st.error("Mohon perbaiki pengaturan umur di panel sebelah kiri sebelum memproses data.")
        st.stop()

    with st.spinner('Sedang merapikan dan menghitung data... Mohon tunggu sebentar...'):
        all_data = []
        
        for file in uploaded_files:
            try:
                df = parse_file_robust(file.getvalue())
                df.columns = df.columns.astype(str).str.strip()
                
                cols_to_keep = ['Nama', 'JK', 'Tgl Lahir', 'Nama Ortu', 'Desa/Kel', 'Posyandu']
                missing_cols = [c for c in cols_to_keep if c not in df.columns]
                if missing_cols:
                    st.error(f"File '{file.name}' tidak memiliki kolom wajib: {', '.join(missing_cols)}")
                    continue
                    
                all_data.append(df[cols_to_keep].copy())
            except Exception as e:
                st.error(f"Gagal membaca file {file.name}: {str(e)}")
        
        if not all_data:
            st.error("Tidak ada data yang bisa dibaca dari file yang dimasukkan.")
            st.stop()

        df_master = pd.concat(all_data, ignore_index=True)
        df_master['JK'] = df_master['JK'].astype(str).str.upper().str.strip()
        df_master['Desa/Kel'] = df_master['Desa/Kel'].astype(str).str.strip().str.upper()
        df_master['Posyandu'] = df_master['Posyandu'].astype(str).str.strip()

        # Parsing tanggal lahir secara fleksibel (mendukung DD-MM-YYYY, YYYY-MM-DD, dsb.)
        df_master['Tgl Lahir Datetime'] = pd.to_datetime(
            df_master['Tgl Lahir'].astype(str).str.strip(), 
            format='mixed', 
            dayfirst=True, 
            errors='coerce'
        )
        umur_teks = []
        umur_bulan_total = []
        
        target_datetime = datetime.combine(target_date, datetime.min.time())

        for index, row in df_master.iterrows():
            if pd.notna(row['Tgl Lahir Datetime']):
                selisih = relativedelta(target_datetime, row['Tgl Lahir Datetime'])
                total_bulan = (selisih.years * 12) + selisih.months
                umur_bulan_total.append(total_bulan)
                umur_teks.append(f"{selisih.years} tahun - {selisih.months} bulan")
            else:
                umur_bulan_total.append(-1)
                umur_teks.append("Error Tanggal")

        df_master['Total Bulan'] = umur_bulan_total
        df_master['Umur'] = umur_teks

        if use_filter:
            df_filtered = df_master[(df_master['Total Bulan'] >= min_months) & (df_master['Total Bulan'] <= max_months)].copy()
        else:
            df_filtered = df_master.copy()

        df_filtered['Tgl Lahir'] = df_filtered['Tgl Lahir Datetime'].dt.strftime('%d/%m/%Y')

        is_duplicate = df_filtered.duplicated(subset=['Desa/Kel', 'Posyandu', 'Tgl Lahir'], keep=False)
        df_filtered['Keterangan'] = ""
        df_filtered.loc[is_duplicate, 'Keterangan'] = "⚠️ Cek Kembar/Duplikat"

        df_filtered = df_filtered.sort_values(by=['Desa/Kel', 'Posyandu', 'Tgl Lahir Datetime'], ascending=[True, True, True])

        rekap_rows = []
        grand_L = grand_P = grand_Total = 0

        for desa, desa_group in df_filtered.groupby('Desa/Kel', sort=False):
            sub_L = sub_P = sub_Total = 0
            for posyandu, posyandu_group in desa_group.groupby('Posyandu', sort=False):
                jml_L = len(posyandu_group[posyandu_group['JK'] == 'L'])
                jml_P = len(posyandu_group[posyandu_group['JK'] == 'P'])
                total_posyandu = jml_L + jml_P
                rekap_rows.append({'Desa/Kel': desa, 'Posyandu': posyandu, 'Laki-laki (L)': jml_L, 'Perempuan (P)': jml_P, 'Total': total_posyandu})
                sub_L += jml_L; sub_P += jml_P; sub_Total += total_posyandu
            
            rekap_rows.append({'Desa/Kel': f"--- TOTAL {desa} ---", 'Posyandu': '', 'Laki-laki (L)': sub_L, 'Perempuan (P)': sub_P, 'Total': sub_Total})
            grand_L += sub_L; grand_P += sub_P; grand_Total += sub_Total

        rekap_rows.append({'Desa/Kel': 'GRAND TOTAL KESELURUHAN', 'Posyandu': '', 'Laki-laki (L)': grand_L, 'Perempuan (P)': grand_P, 'Total': grand_Total})
        df_rekap = pd.DataFrame(rekap_rows)

        warna_palette = ['#FF9999', '#66B2FF', '#99FF99', '#FFCC99', '#CC99FF', '#FFFF66', '#FF99CC', '#99FFFF', '#FFD700', '#D3D3D3']
        unique_desas = df_filtered['Desa/Kel'].unique()
        warna_kelurahan = {desa: warna_palette[i % len(warna_palette)] for i, desa in enumerate(unique_desas)}

        output = io.BytesIO()
        writer = pd.ExcelWriter(output, engine='xlsxwriter')
        workbook = writer.book

        format_border = workbook.add_format({'border': 1})
        format_duplikat = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006', 'border': 1})

        df_rekap.to_excel(writer, sheet_name="REKAP TOTAL", index=False)
        worksheet_rekap = writer.sheets["REKAP TOTAL"]
        worksheet_rekap.set_column('A:A', 25); worksheet_rekap.set_column('B:B', 30); worksheet_rekap.set_column('C:E', 15)
        worksheet_rekap.set_tab_color('#000000') 
        worksheet_rekap.conditional_format(0, 0, len(df_rekap), len(df_rekap.columns)-1, {'type': 'no_blanks', 'format': format_border})
        worksheet_rekap.conditional_format(0, 0, len(df_rekap), len(df_rekap.columns)-1, {'type': 'blanks', 'format': format_border})

        grouped = df_filtered.groupby(['Desa/Kel', 'Posyandu'], sort=False) 
        sheet_names_used = set()

        for (desa, posyandu), group_df in grouped:
            safe_posyandu = str(posyandu).replace('/', '_').replace('\\', '_').replace('?', '').replace('*', '').replace('[', '').replace(']', '')[:31]
            sheet_name = safe_posyandu
            counter = 1
            while sheet_name in sheet_names_used:
                sheet_name = f"{safe_posyandu[:27]}_{counter}"
                counter += 1
            sheet_names_used.add(sheet_name)
            
            final_cols = ['Nama', 'JK', 'Tgl Lahir', 'Umur', 'Nama Ortu', 'Keterangan']
            df_to_save = group_df[final_cols]
            
            df_to_save.to_excel(writer, sheet_name=sheet_name, index=False)
            worksheet_detail = writer.sheets[sheet_name]
            worksheet_detail.set_tab_color(warna_kelurahan[desa])
            
            worksheet_detail.set_column('A:A', 25); worksheet_detail.set_column('B:B', 5); worksheet_detail.set_column('C:C', 15)
            worksheet_detail.set_column('D:D', 20); worksheet_detail.set_column('E:E', 25); worksheet_detail.set_column('F:F', 25)
            
            row_count = len(df_to_save)
            if row_count > 0:
                worksheet_detail.conditional_format(0, 0, row_count, len(final_cols)-1, {'type': 'no_blanks', 'format': format_border})
                worksheet_detail.conditional_format(0, 0, row_count, len(final_cols)-1, {'type': 'blanks', 'format': format_border})
                worksheet_detail.conditional_format(f'C2:C{row_count+1}', {'type': 'duplicate', 'format': format_duplikat})

        writer.close()
        processed_data = output.getvalue()

        # Tampilan Sukses yang sangat jelas
        st.success("🎉 Berhasil! Data telah selesai diproses.")
        
        col_res1, col_res2, col_res3 = st.columns(3)
        col_res1.metric("Total Anak Dimasukkan", f"{grand_Total} Anak")
        col_res2.metric("Laki-laki (L)", f"{grand_L} Anak")
        col_res3.metric("Perempuan (P)", f"{grand_P} Anak")
        
        st.download_button(
            label="📥 UNDUH FILE EXCEL HASIL REKAP",
            data=processed_data,
            file_name=f"Rekap_Balita_{datetime.now().strftime('%d%m%Y_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )
