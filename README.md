# Aplikasi SIG Kependudukan, Kematian & Aset Gampong Mesjid Yaman (v2)

Aplikasi berbasis **Python (Streamlit + SQLite + Folium + OpenPyXL)** yang mengintegrasikan data kependudukan dari Excel (`data_warga_mesjidyaman.xlsx`), pencatatan kematian lengkap beserta koordinat lokasi kuburan, pemetaan titik rumah Kepala Keluarga dan aset desa, serta fitur **Cetak Laporan Excel (.xlsx)** terformat untuk **Admin** dan **Super Admin**.

## Pembaruan Fitur Utama
1. **Cetak / Export Excel (.xlsx) untuk Admin & Super Admin:**
   - Menu khusus **Cetak Laporan Excel** untuk mengunduh buku kerja terpadu (3 sheet: *Data Penduduk*, *Data Kematian*, dan *Aset & Fasilitas Desa*) maupun tombol cetak langsung pada masing-masing modul.
   - Format `.xlsx` sudah dilengkapi kop laporan gampong, header berbingkai, warna selang-seling, dan lebar kolom otomatis siap cetak.
2. **Kelengkapan Atribut Data Kematian:**
   - **Nama Almarhum/Almarhumah**
   - **Tanggal Lahir & Tahun Lahir** (otomatis diekstrak dari 16-digit NIK warga dan dapat disesuaikan)
   - **Keluarga Almarhum** (otomatis menghimpun daftar anggota keluarga dalam 1 Nomor KK beserta status hubungannya)
   - **Tanggal Meninggal & Tahun Meninggal**
   - **Lokasi Pemakaman (TPU), Blok Makam, Patokan Nisan, serta Koordinat Latitude & Longitude**.

## Cara Menjalankan Aplikasi
1. Install library yang dibutuhkan:
   ```bash
   pip install -r requirements.txt
   ```
2. Jalankan aplikasi:
   ```bash
   streamlit run app.py
   ```
