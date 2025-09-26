import streamlit as st
import pandas as pd
from sklearn.model_selection import train_test_split
from sklearn.naive_bayes import GaussianNB
from sklearn.metrics import classification_report, confusion_matrix, accuracy_score, precision_score, recall_score, f1_score
import matplotlib.pyplot as plt
import seaborn as sns
import plotly.express as px
import numpy as np
import time
from joblib import dump
from sklearn.preprocessing import LabelEncoder
from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

st.set_page_config(layout="centered")
# Fungsi untuk login
def login_page():
    st.markdown("<h1 style='text-align: center;'>Aplikasi Prediksi Penjualan Toko Snack</h1>", unsafe_allow_html=True)
   
    col1, col2, col3 = st.columns([1, 1, 1])

# Menampilkan gambar di tengah dengan menggunakan kolom kedua
    with col2:
        st.image("logo.png", width=200)
        
        st.markdown("<h3 style='text-align: center;'>Login</h3>", unsafe_allow_html=True)

    username = st.text_input("Username", placeholder="Username")
    password = st.text_input("Password", type="password", placeholder="Password")
    
    if st.button("Login"):
        if username == "admin" and password == "admin123":
            st.session_state["authenticated"] = True
            st.success("Login berhasil!")
        else:
            st.error("Username atau password salah!")

# Fungsi untuk halaman dashboard
def dashboard_page():
    # Menambahkan CSS untuk merapikan paragraf (justify)
    st.markdown(
        """
        <style>
        .justified-text {
            text-align: justify;
        }
        </style>
        """, 
        unsafe_allow_html=True
    )

    # Konten dashboard
    st.title("Dashboard")
    st.write("Selamat datang di aplikasi prediksi penjualan toko snack ibu Ida.")
    st.markdown(
        """
        <div class="justified-text">
        Aplikasi prediksi penjualan toko snack menggunakan algoritma Naive Bayes untuk memprediksi 
        kategori penjualan produk (Laris dan Kurang Laris) berdasarkan berbagai fitur. Tampilan web ini 
        dirancang untuk interaktif dan mudah digunakan, sehingga memungkinkan analisis cepat dan pengambilan 
        keputusan yang lebih tepat.

        Informasi terkait prediksi penjualan dan laporan penjualan memberikan analisis mengenai perkiraan 
        penjualan produk berdasarkan data penjualan, serta laporan yang menunjukkan penjualan setiap produk 
        berdasarkan tahun.
        </div>
        """, 
        unsafe_allow_html=True
    )


# Fungsi untuk membuat laporan dalam format Word
def generate_word_report(data, tahun):
    # Membuat dokumen Word
    doc = Document()

    # Mengatur ukuran halaman ke Tabloid (11 x 17 inci)
    sections = doc.sections
    for section in sections:
        section.page_width = Pt(1224)  # 11 inci dalam poin
        section.page_height = Pt(1584)  # 17 inci dalam poin

    # Menambahkan judul
    title = doc.add_paragraph("Laporan Penjualan Toko Snack Ibu Ida")
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    title.runs[0].font.size = Pt(16)
    title.runs[0].font.name = "Times New Roman"
    title.runs[0].bold = True

    # Menambahkan subjudul
    sub_title = doc.add_paragraph(f"Laporan penjualan berdasarkan tahun {tahun}:")
    sub_title.runs[0].font.size = Pt(12)
    sub_title.runs[0].font.name = "Times New Roman"

    # Menambahkan tabel ke dokumen Word
    table = doc.add_table(rows=1, cols=len(data.columns))
    table.style = 'Table Grid'

    # Menambahkan header tabel
    header_cells = table.rows[0].cells
    for i, col_name in enumerate(data.columns):
        header_cells[i].text = col_name

    # Menambahkan data ke tabel
    unique_rows = data.drop_duplicates(subset=data.columns)
    for row in unique_rows.itertuples(index=False):
        row_cells = table.add_row().cells
        for i, value in enumerate(row):
            row_cells[i].text = str(value)

    # Menyimpan dokumen ke file
    file_name = f"Laporan_Penjualan_{tahun}.docx"
    doc.save(file_name)

    return file_name


def laporan_page():
    st.title("Laporan Penjualan Toko Snack")
    uploaded_file = st.file_uploader("Upload file Excel", type=["xls", "xlsx"])

    if uploaded_file is not None:
        data = pd.read_excel(uploaded_file)
        # Memanipulasi kolom Tahun dan nomor
        data['Tahun'] = data['Tahun'].astype(str)
        data['No'] = data['No'].astype(str)

        # Menampilkan data yang telah diunggah
        st.write("Data yang diunggah:")
        data = data.reset_index(drop=True)
        st.dataframe(data, hide_index=True)

        # Memeriksa keberadaan kolom "Tahun"
        if "Tahun" in data.columns:
            try:
                data["Tahun"] = (
                    data["Tahun"]
                    .astype(str)  # Mengubah tipe data menjadi string
                )
            except ValueError:
                st.error("Kolom 'Tahun' memiliki nilai yang tidak valid! Pastikan semua nilai berupa angka tahun.")
                return

            # Filter tahun dari kolom "Tahun"
            tahun_options = sorted(data["Tahun"].unique())

            # Pilihan tahun
            tahun = st.selectbox("Pilih Tahun", options=tahun_options)

            if tahun:
                # Filter data berdasarkan tahun
                filtered_data = data[data["Tahun"] == tahun]

                st.write(f"Laporan penjualan untuk tahun {tahun}:")
                st.dataframe(filtered_data, hide_index=True)

                # Tombol untuk download laporan Word
                if st.button("Buat Laporan Penjualan Berdasarkan Tahun"):
                    file_name = generate_word_report(filtered_data, tahun)
                    with open(file_name, "rb") as file:
                        st.download_button(
                            label="Download Laporan",
                            data=file,
                            file_name=file_name,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        )
        else:
            st.error("Kolom 'Tahun' tidak ditemukan pada dataset!")



#Fungsi untuk Prediksi Penjualan           
def prediksi_page():
    st.title("Prediksi Penjualan Toko Snack")
    data = None

    # 1. Input data penjualan

    uploaded_file = st.file_uploader("Upload data untuk prediksi", type=[ "xlsx"])
    if uploaded_file is not None:
        try:
            data = pd.read_excel(uploaded_file)
            # Memanipulasi kolom Tahun
            data['Tahun'] = data['Tahun'].astype(str)
            data['No'] = data['No'].astype(str)

            # Menampilkan data yang telah diunggah
            st.write("Data yang diunggah:")
            st.dataframe(data, hide_index=True)

            #Membersihkan data kolom "Tahun"
            if "Tahun" in data.columns:
                try:
                    data["Tahun"]=(
                        data["Tahun"]
                        .astype(str) #ubah tipe data menjadi string
                    )
                except ValueError:
                    st.error("Kolom 'Tahun' memiliki nilai yang tidak valid! pastikan semua nilai berupa angka tahun")
                    return

            # Membersihkan nama kolom dari spasi tambahan
            data.columns = data.columns.str.strip()

            
            # 2. Pilihan untuk menampilkan grafik data penjualan
            st.write("Grafik Data Penjualan:")
            grafik_kolom = st.selectbox(
                "Pilih kolom untuk menampilkan grafik:",
                options=['Nama Produk', 'Rasa', 'Jenis', 'Kemasan', 'Bulan', 'Tahun']
            )

            if grafik_kolom in data.columns:
                # Menggabungkan kategori dengan nama yang sama (case insensitive)
                if grafik_kolom == 'Nama Produk':
                    data[grafik_kolom] = data[grafik_kolom].str.strip().str.title()

                # Hitung jumlah data berdasarkan kolom yang dipilih
                data_grouped = data[grafik_kolom].value_counts().reset_index()
                data_grouped.columns = [grafik_kolom, 'count']

                # Buat grafik batang menggunakan Plotly
                fig = px.bar(
                    data_grouped,
                    x=grafik_kolom,
                    y='count',
                    title=f"Data Penjualan Berdasarkan {grafik_kolom}",
                    labels={grafik_kolom: grafik_kolom, 'count': 'Jumlah'},
                    template="plotly_dark"
                )
                st.plotly_chart(fig)
            else:
                st.warning(f"Kolom {grafik_kolom} tidak ditemukan dalam data.")

            # 3. Menampilkan atribut dari data
            if st.checkbox("Tampilkan Atribut Data"):
                st.write("Atribut data:")
                st.dataframe(data.columns.to_numpy(), hide_index=True)

            
            # 4. Menampilkan Hapus kolom yang tidak diperlukan
            st.write("Hapus Kolom tidak diperlukan:")
            filtered_data = data[['Nama Produk', 'Rasa', 'Jenis', 'Kemasan', 'Bulan', 'Tahun', 'Jumlah Penjualan']]
            st.dataframe(filtered_data, hide_index=True)

            # 5. Cleaning data kategori
            if st.button("Lakukan Cleaning Data"):
                # Hapus kolom yang tidak diperlukan
                data.drop(columns=['No', 'Isi', 'Jumlah Produk', 'Harga Produk'], errors='ignore', inplace=True)

                mapping = {}
                for col in ['Nama Produk', 'Rasa', 'Jenis', 'Kemasan', 'Bulan', 'Tahun']:
                    unique_vals = data[col].drop_duplicates().tolist()
                    mapping[col] = {val: idx + 1 for idx, val in enumerate(unique_vals)}
                    data[col] = data[col].map(mapping[col])

                data['Jumlah Penjualan'] = data['Jumlah Penjualan'].replace({'Laris': 1, 'Kurang Laris': 2})
                st.write("Data setelah dilakukan cleaning:")
                st.dataframe(data, hide_index=True)

            # 6. Tahapan Klasifikasi Algoritma Naive bayes
            # 7. Membagi data menjadi X dan y
            X = data[['Nama Produk', 'Rasa', 'Jenis', 'Kemasan', 'Bulan', 'Tahun']]
            y = data['Jumlah Penjualan']

            # Menampilkan jumlah data pada X dan y
            st.subheader("Tahapan Klasifikasi Algoritma Naive Bayes")
            st.write(f"Jumlah data pada variabel X: {X.shape[0]} (6 kolom)")
            st.dataframe(X, hide_index=True)
            st.write(f"Jumlah data pada variabel y: {y.shape[0]} (1 kolom)")
            st.dataframe(y, hide_index=True)

            # Validasi ukuran X dan y
            if X.shape[0] != y.shape[0]:
                st.error("Jumlah baris pada X dan y tidak sama. Periksa kembali data Anda.")
                return

            # 3. Split data untuk training dan testing
            X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.2, random_state=123)

            # Menampilkan jumlah data pada training dan testing
            st.subheader("Pembagian Data Training dan Testing")
            st.write(f"Jumlah data untuk training: {X_train.shape[0]} (80%)")
            st.write(f"Jumlah data untuk testing: {X_test.shape[0]} (20%)")

            # Menampilkan data training (1296 data dengan 6 kolom untuk X_train)
            st.write("Data Training Variabel x (1296 data, 6 kolom):")
            st.dataframe(X_train, hide_index=True)
            st.write(f"Data Training Variabel y : {y_train.shape[0]}")
            st.dataframe(y_train, hide_index=True)

            # Menampilkan data testing (324 data dengan 6 kolom)
            st.write("Data Testing (324 data, 6 kolom):")
            st.dataframe(X_test, hide_index=True)

            # 4. Pelatihan model Naive Bayes
            model = GaussianNB()
            model.fit(X_train, y_train)

            # 5. Prediksi data testing
            y_pred = model.predict(X_test)

            # Menampilkan hasil prediksi
            st.subheader("Hasil Prediksi Penjualan Tahun 2025")
            prediksi_df = X_test.copy()
            prediksi_df['Prediksi Jumlah Penjualan'] = y_pred
            st.write("Data Penjualan (324 data, 8 kolom):")

            # Memperbaiki kategori prediksi (Stabil menjadi Kurang Laris)
            prediksi_df['Kategori Prediksi'] = prediksi_df['Prediksi Jumlah Penjualan'].replace({1: 'Laris', 2: 'Kurang Laris', 3: 'Kurang Laris'})
            st.dataframe(prediksi_df, hide_index=True)

            # 6. Menambahkan Probabilitas pada hasil prediksi
            st.subheader("Probabilitas Prediksi")
            probas = model.predict_proba(X_test)
            st.write("Data Testing (324 data, 2 kolom):")

            # Mengecek jumlah kelas yang ada dalam model
            num_classes = probas.shape[1]

            # Menyesuaikan nama kolom probabilitas sesuai dengan jumlah kelas
            if num_classes == 3:
                probas_df = pd.DataFrame(probas, columns=['Probabilitas Laris', 'Probabilitas Kurang Laris', 'Probabilitas Kurang'])
            elif num_classes == 2:
                probas_df = pd.DataFrame(probas, columns=['Probabilitas Laris', 'Probabilitas Kurang Laris'])
            else:
                st.error("Jumlah kelas pada model tidak sesuai.")
                return

            st.dataframe(probas_df, hide_index=True)


            # Evaluasi model
            st.subheader("Hasil Evaluasi Model")
            accuracy = accuracy_score(y_test, y_pred)
            precision = precision_score(y_test, y_pred, average='weighted', zero_division=0)
            recall = recall_score(y_test, y_pred, average='weighted', zero_division=0)
            f1 = f1_score(y_test, y_pred, average='weighted', zero_division=0)

            st.write(f"Akurasi: {accuracy:.2f}")
            st.write(f"Precision: {precision:.2f}")
            st.write(f"Recall: {recall:.2f}")
            st.write(f"F1-Score: {f1:.2f}")

            # Menampilkan confusion matrix
            cm = confusion_matrix(y_test, y_pred)
            st.write("Confusion Matrix:")
            fig, ax = plt.subplots()
            sns.heatmap(cm, annot=True, fmt='d', cmap='Blues', xticklabels=['Laris', 'Kurang Laris'], yticklabels=['Laris', 'Kurang Laris'])
            plt.xlabel('Predicted Label')
            plt.ylabel('True Label')
            st.pyplot(fig)

        except Exception as e:
            st.error(f"Terjadi kesalahan saat memproses data: {e}")

# --- Fungsi Sistem Penjualan (Kasir) ---
def sistem_penjualan_page():
    st.title("🛒 Selamat Berbelanja di Toko Snack Ibu Ida")

    # Input data produk
    produk = st.text_input("Nama Produk")
    rasa = st.text_input("Rasa")
    jenis = st.text_input("Jenis")
    kemasan = st.text_input("Kemasan")
    isi = st.number_input("Isi", min_value=1, step=1)
    harga = st.number_input("Harga Produk (Rp)", min_value=0, step=1000)
    jumlah_beli = st.number_input("Jumlah Produk Dibeli", min_value=1, step=1)

    # Tombol untuk menambahkan produk ke keranjang
    col1, col2 = st.columns(2)
    with col1:
        if st.button("Tambahkan ke Keranjang"):
            if "keranjang" not in st.session_state:
                st.session_state.keranjang = []
            st.session_state.keranjang.append({
                "Produk": produk,
                "Rasa": rasa,
                "Jenis": jenis,
                "Kemasan": kemasan,
                "Isi": isi,
                "Harga": harga,
                "Jumlah Beli": jumlah_beli,
                "Total Isi": isi * jumlah_beli,
                "Total Harga": harga * jumlah_beli
            })
            st.success(f"{produk} berhasil ditambahkan ke keranjang!")

    with col2:
        if st.button("Reset Keranjang"):
            st.session_state.keranjang = []
            st.warning("Keranjang sudah dikosongkan.")

    # Tampilkan isi keranjang
    if "keranjang" in st.session_state and len(st.session_state.keranjang) > 0:
        st.write("🛒 Keranjang Belanja")
        df_keranjang = pd.DataFrame(st.session_state.keranjang)
        st.dataframe(df_keranjang, hide_index=True)

        st.write("🧾 Bukti Pembayaran")
        total_isi = df_keranjang["Total Isi"].sum()
        total_harga = df_keranjang["Total Harga"].sum()

        st.write(f"**Total Isi:** {total_isi} pcs")
        st.write(f"**Total Harga:** Rp {total_harga:,.0f}")

        # Tambahkan ucapan terima kasih
        st.success("🎉 Terima kasih telah berbelanja di Toko Snack Ibu Ida! Silakan datang kembali 🙏")

    else:
        st.info("Keranjang masih kosong. Tambahkan produk terlebih dahulu.")

# Fungsi untuk logout langsung tanpa tombol
def logout_page():
    st.session_state["authenticated"] = False
    st.title("Logout")
    st.success("Anda telah berhasil keluar.")
    st.stop()  # Menghentikan eksekusi kode setelah logout

# Logika navigasi aplikasi
if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False

if not st.session_state["authenticated"]:
    login_page()
else:
    menu = st.sidebar.selectbox("Menu", ["Dashboard", "Laporan Penjualan", "Prediksi Penjualan", "Sistem Penjualan", "Logout"])
    if menu == "Dashboard":
        dashboard_page()
    elif menu == "Laporan Penjualan":
        laporan_page()
    elif menu == "Prediksi Penjualan":
        prediksi_page()
    elif menu == "Sistem Penjualan":
        sistem_penjualan_page()
    elif menu == "Logout":
        logout_page()  # Panggil fungsi logout langsung

