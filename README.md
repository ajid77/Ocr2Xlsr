# Sistem Automasi Resit Kerajaan (iGFMAS -> Excel) v2.6.0

Aplikasi desktop Python berasaskan Tkinter dengan tema antaramuka *light pink* untuk mengekstrak maklumat resit rasmi **Kew. 38E** daripada fail PDF (termasuk dokumen imbasan OCR), memproses aliran kerja berasaskan **3 blok utama**, melaksanakan pelarasan *balancing* kategori **`N/A` (`KOD A0452103`)** (serta logikal notifikasi *key-in* manual apabila nilai `N/A` sukar dibaca), dan mengemas kini fail masterlist Excel (`RESIT MASTERLIST <TAHUN>.xlsx`) berserta auto-simpan log.

---

## Ringkasan Naratif & Evolusi Sistem

Sistem ini dibangunkan dan diperhalusi secara berperingkat berdasarkan keperluan operasi sebenar serta semakan silang hasil janaan pada helaian bulan (seperti `NOVEMBER` dan `DISEMBER`) dan fail log pemantauan:

1. **Struktur Pemprosesan Berasaskan 3 Blok Utama:**
   - **1. TARIKH RESIT (UTAMA / ID Master List):** Menjadi kunci utama untuk menapis resit rasmi Kew. 38E serta menentukan baris dan helaian bulan sasaran pada *Master List*.
   - **2. TARIKH TRANSAKSI TERLIBAT:** Mengekstrak tarikh transaksi sah daripada memo, jadual pecahan, atau dokumen sokongan selepas menapis tarikh kalendar sebenar, tahun sasaran, dan mengecualikan `TARIKH RESIT` agar tidak bercampur.
   - **3. MEDIUM PEMBAYARAN:** Menghubungkan saluran bayaran (`BIMB836`, `BIMB858`, `POS`, `CIMB`, `TUNAI`, `CEK TEMPATAN`) antara jadual pecahan/memo dan resit yang diproses pada `TARIKH RESIT` tersebut.
2. **Klasifikasi Peranan Halaman PDF:**
   - Membezakan halaman **`RESIT_KEW38E`** (sumber utama baris resit ke helaian bulan sasaran), **`JADUAL_PECAHAN`** (sumber saluran & nilai `N/A` daripada *Pecahan Terimaan Pindahan Kredit*), dan **`DOKUMEN_SOKONGAN`** (borang serahan, emel, senarai subsidiari *ebankers*, dan penyata akaun bank) agar dokumen rujukan tidak mencipta baris resit palsu atau mengganggu ekstraksi resit utama.
3. **Pelarasan `N/A` Ke Lajur `N` & Logikal *Fallback* Key-In Manual:**
   - Apabila angka `N/A` positif jelas dibaca dan sepadan dengan saluran aktif, sistem memindahkannya ke **Lajur `N`** (`N/A (KOD A0452103)`) serta menolak amaun yang sama daripada **Lajur `G`** (`TPP (KOD A0452103)`) pada resit induk saluran berkaitan (`BIMB836` dan `BIMB858`) tanpa mengubah jumlah di **Lajur `O`** (`=SUM(G:N)`).
   - Sekiranya label `N/A` wujud tetapi angkanya kabur/sukar dibaca pada jadual berbintik, bilangan angka tidak sepadan dengan saluran, atau jadual bank kabur, sistem **tidak meneka nilai**—sebaliknya memaparkan **sepanduk kuning amaran manual di Menu Utama** (berserta butang **Buka Excel Sekarang**), amaran kuning dalam **Log**, dan status semakan manual pada tetingkap **Eksport Berjaya** lengkap dengan nombor resit dan baris sasaran.
4. **Overwrite Bersih, Semakan Ralat & Auto-Simpan Log:**
   - Apabila rekod pendua dikemas kini, baris lama bagi `TARIKH RESIT` sasaran dipadam sebelum menulis semula rekod baharu terformat serta menyusun semula nombor `BIL` dan formula `=SUM(G:N)`.
   - Menyerlahkan baris **`ALERT SALAH KODING`** (`GR` / `ETB`), menyemak panjang No. Kad Pengenalan bukan 12 digit, serta menyimpan log penuh secara automatik ke folder `logs`.
5. **Versi `2.6.0` & Kepraktisan Penggunaan:**
   - Menjadikan versi `2.6.0` sebagai rujukan utama di Windows dengan tema *light pink*, animasi beruang (`BlueBearRunning.gif`), tetingkap notis **Eksport Berjaya** yang lebar (`920x600`), pembungkusan `.exe` melalui `buildexe.bat`, dan *installer* melalui `Ocr2Xlsr_Installer.iss`.

---

## Ciri-Ciri Utama

- **Pemilihan Folder Input (PDF) & Output (Excel):** Menyokong folder lalai `C:\Ocr2Xlsr` serta pemilihan folder tersuai yang disimpan ke fail konfigurasi.
- **Penapis Tarikh Resit Sasaran:** Memilih **Tahun**, **Bulan (Helaian)**, dan **Hari** (atau `SEMUA HARI`) supaya hanya resit yang sepadan diproses ke helaian bulan berkaitan.
- **OCR Automatik & Cache Pantas (PyMuPDF + Tesseract):** Mengimbas halaman PDF yang tidak mempunyai lapisan teks atau mempunyai teks minimum pada resolusi 300 DPI, lengkap dengan *cache* OCR dan penapisan bintik (*median denoise*) untuk jadual.
- **Pelarasan *Balancing* `N/A` & Notifikasi Manual:** Menyelaraskan nilai `N/A` ke Lajur `N` dan mengurangkan Lajur `G` (`TPP`), atau mencetuskan notifikasi *key-in* manual di Menu Utama dan Log apabila angka `N/A` sukar dibaca.
- **Pengurusan Sejarah Imbasan & Log:** Menyediakan butang **Reset Sejarah Imbasan PDF**, auto-simpan log ke `%LOCALAPPDATA%\Ocr2Xlsr\logs\`, dan butang **Folder Log**.

---

## Struktur Lokasi & Fail

- **Skrip Utama:** `resit_gui_app_v2_6_0.py`
- **Skrip Bina EXE:** `buildexe.bat`
- **Skrip Installer (Inno Setup):** `Ocr2Xlsr_Installer.iss`
- **Animasi Beruang (Pilihan):** `BlueBearRunning.gif`
- **Folder Lalai Kerja:** `C:\Ocr2Xlsr`
- **Fail Masterlist Excel:** `RESIT MASTERLIST <TAHUN>.xlsx` (contoh: `RESIT MASTERLIST 2026.xlsx`)
- **Data Aplikasi & Log (`%LOCALAPPDATA%\Ocr2Xlsr`):**
  - `tetapan_resit.ini` — Tetapan folder input/output dan laluan Tesseract.
  - `rekod_fail_diproses.json` — Rekod sejarah imbasan fail PDF.
  - `ocr_cache\` — *Cache* hasil ekstraksi/OCR halaman PDF.
  - `logs\` — Fail log `.txt` bagi setiap sesi pemprosesan.

---

## Cara Menjalankan

### 1. Menjalankan Melalui Python
Pastikan pustaka yang diperlukan telah dipasang (`pymupdf`, `pytesseract`, `pillow`, `openpyxl`) serta **Tesseract OCR** tersedia pada sistem:

```bash
python resit_gui_app_v2_6_0.py
```

### 2. Membina Fail `.exe` Melalui `buildexe.bat`
1. Letakkan `buildexe.bat` di folder yang sama dengan `resit_gui_app_v2_6_0.py` (dan `BlueBearRunning.gif` jika ada).
2. Klik dua kali `buildexe.bat` untuk menjana `ResitMasterlist_v2.6.0.exe` menggunakan PyInstaller.
3. Jalankan `ResitMasterlist_v2.6.0.exe` terus tanpa perlu membuka terminal setiap kali.

### 3. Menjana *Installer* Melalui `Ocr2Xlsr_Installer.iss`
1. Pastikan `ResitMasterlist_v2.6.0.exe` sudah dibina di folder projek.
2. Buka `Ocr2Xlsr_Installer.iss` dalam **Inno Setup Compiler** dan kompilasi skrip tersebut untuk menghasilkan `Ocr2Xlsr_Setup_v2.6.0.exe` di folder `.\installer_output`.

---

## Panduan Ringkas Sebelum Eksport

- Tutup fail `RESIT MASTERLIST <TAHUN>.xlsx` di Microsoft Excel sebelum memulakan proses eksport.
- Klik **Reset Sejarah Imbasan PDF** jika anda mahu memaksa semua fail PDF dalam folder input diimbas semula.
- Semak sepanduk amaran manual di **Menu Utama**, tab log, tetingkap ringkasan **Eksport Berjaya**, dan fail `.txt` dalam **Folder Log** selepas eksport selesai untuk mengesahkan pelarasan atau *key-in* manual `N/A`, amaran salah koding, dan semakan No. KP.