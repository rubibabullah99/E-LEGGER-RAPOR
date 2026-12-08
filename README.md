# e-Rapor Kurikulum Merdeka (White-Label — Google Apps Script + Google Sheets)

Aplikasi web **e-Rapor Kurikulum Merdeka** berbasis **Google Apps Script (`Code.gs` + `Index.html`)** dengan database **Google Sheets** otomatis (terstruktur multi-tab + `DB_JSON`) dan fallback `localStorage` untuk pratinjau lokal.

## Fitur Utama
- **White-Label & Mobile-First**: Identitas sekolah, kepala sekolah, wali kelas, kelas/fase, semester, tahun ajaran, **Unggah Logo Sekolah** (sampul & ikon), serta **Unggah Kop Surat** (header isi rapor).
- **Data Peserta Didik**: Edit langsung di tabel, tambah/hapus siswa, plus **Unduh Template / Import / Export Excel (`.xlsx`)**.
- **Input Nilai TP & SAS (Otomatis & Editable Manual)**:
  - Kelola Mata Pelajaran, Lingkup Materi, dan Tujuan Pembelajaran (TP).
  - Hitung otomatis Nilai Akhir & Deskripsi Capaian (bebas `#NUM!`, `#DIV/0!`, `#VALUE!`, `#N/A`), serta dapat di-override manual per siswa.
  - **Unduh Template / Import / Export Excel (`.xlsx`)** per mata pelajaran.
- **Kokurikuler, Ekstrakurikuler & Catatan Wali Kelas**: Lengkap dengan Template, Import, dan Export Excel.
- **Leger Otomatis**: Rekap nilai seluruh mapel, jumlah, rata-rata kelas, peringkat kompetisi, rekap S/I/A, serta export `.xlsx` dan `.csv`.
- **Pratinjau & Cetak Rapor A4 / F4 (Folio)**: Mode *Isi Rapor*, *Sampul & Identitas*, dan *Lengkap* dengan layout `@media print` bersih.
- **Sinkronisasi Multi-Tab Google Sheets**: Otomatis menulis ke tab `Identitas_Sekolah`, `Data_Siswa`, `Master_TP`, `Nilai_<Mapel>`, `Kokurikuler_Catatan`, dan `Leger_Nilai`.

## Deploy ke Google Apps Script (`clasp`)
```powershell
clasp push -f
clasp deploy -d "Release e-Rapor Kurikulum Merdeka"
```
