# Standar Format Word (Offline `.bat` Tool)

Tool otomatisasi **100% offline** berbasis Python (`python-docx` + OXML + Microsoft Word COM) untuk merapikan tata letak, tipografi, tabel, blok tanda tangan, dan membersihkan *comments* pada dokumen Microsoft Word (`.docx`) hanya dengan klik 2x file `.bat`.

## Fitur Utama
- **Kertas & Margin Standar**: Otomatis mengatur kertas **A4** (`2,0 cm` Atas, `2,0 cm` Bawah, `2,5 cm` Kiri, `2,0 cm` Kanan; mendukung *Portrait* `6.50 in` maupun *Landscape* `9.92 in`).
- **Tipografi Resmi**: Menyeragamkan font ke **Times New Roman** hitam (`#000000`) tanpa menghilangkan format **Bold** atau *Italic* bawaan.
- **Pembersih Spasi Berlebih**: Menghapus paragraf kosong / `<br>` ganda di dalam sel tabel maupun antar-tabel.
- **Perataan Baris Kedua (*Hanging Indent*)**: Menyejajarkan baris kedua dan seterusnya pada poin berawalan simbol/angka (`•`, `✓`, `-`, `1.`, `2.`, `a.`, dst.) tepat lurus di bawah huruf pertama baris atas.
- **Perapian Blok Tanda Tangan**: Mengubah tanda tangan sebaris (`Mengetahui, Kepala ... Guru Kelas`) menjadi tabel `1×2` *borderless* anti-terpotong halaman dengan jarak **5 *enter***.
- **Standar Tabel Presisi**:
  - Mengunci lebar kolom (*Fixed Layout*) tepat selebar area cetak dan mencegah teks kolom sempit seperti **`No`** terpisah menjadi `N / o`.
  - Memberi warna header **`#D9E1F2`** (**Bold**, **Center**, otomatis berulang di halaman sambungan `<w:tblHeader/>`).
  - Memberi warna baris **`TOTAL` / `JUMLAH`** **`#FFF2CC`** (**Bold**).
  - Garis tunggal rapi (`#222222` luar, `#444444` dalam) tanpa *double cell-spacing*, serta tetap aman untuk tabel KOP surat, tabel *borderless*, dan sel *merge*.
- **Auto-Backup & 0 Comments**: Menyimpan *backup* file asli ke folder `Backup_Word/` sebelum memproses, lalu menghapus seluruh *comments* hingga **0** (`DeleteAllComments()`).

## Persyaratan Sistem
- Windows dengan **Microsoft Word** terinstal.
- **Python 3.x** beserta paket:
  ```bash
  pip install -r requirements.txt
  ```

## Cara Penggunaan
1. Tutup file `.docx` yang ingin dirapikan di Microsoft Word.
2. Klik 2x **`Rapikan_Word_Standar.bat`** lalu pilih satu atau beberapa file `.docx` pada jendela yang muncul (**atau** *drag & drop* file `.docx` ke atas `Rapikan_Word_Standar.bat`).
