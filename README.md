# Sistem Automasi Resit Kerajaan (iGFMAS -> Excel) — ENJIN 3.0 (`v3.0.0`)

Aplikasi desktop Python berasaskan **Tkinter** dengan tema antaramuka *light pink* untuk mengekstrak maklumat resit rasmi **Kew. 38E** daripada fail PDF (termasuk dokumen imbasan OCR), memproses aliran kerja berasaskan **3 blok utama**, melaksanakan pelarasan *balancing* kategori **`N/A` (`KOD A0452103`)** (serta logikal notifikasi *key-in* manual apabila nilai `N/A` sukar dibaca), mengisi ruangan **`CATATAN`** secara automatik bagi transaksi pemulangan balik (`K` & `L`), menjana laporan **PDF / Cetakan Pencetak**, dan mengemas kini fail masterlist Excel (`RESIT MASTERLIST <TAHUN>.xlsx`) berserta auto-simpan log.

---

## Ringkasan Naratif & Evolusi Sistem (Kesinambungan Versi `2.6.0` -> `ENJIN 3.0`)

Sistem ini dibangunkan dan diperhalusi secara berperingkat berdasarkan keperluan operasi sebenar serta semakan silang hasil janaan pada helaian bulan (seperti `NOVEMBER` dan `DISEMBER`) dan fail log pemantauan:

1. **Struktur Pemprosesan Berasaskan 3 Blok Utama:**
   - **1. TARIKH RESIT (UTAMA / ID Master List):** Menjadi kunci utama untuk menapis resit rasmi Kew. 38E serta menentukan baris dan helaian bulan sasaran pada *Master List*.
   - **2. TARIKH TRANSAKSI TERLIBAT:** Mengekstrak tarikh transaksi sah daripada memo, jadual pecahan, atau dokumen sokongan selepas menapis tarikh kalendar sebenar, tahun sasaran, dan mengecualikan `TARIKH RESIT` agar tidak bercampur.
   - **3. MEDIUM PEMBAYARAN:** Menghubungkan saluran bayaran (`BIMB836`, `BIMB858`, `POS`, `CIMB`, `TUNAI`, `CEK TEMPATAN`) antara jadual pecahan/memo dan resit yang diproses pada `TARIKH RESIT` tersebut.
2. **Klasifikasi Peranan Halaman PDF:**
   - Membezakan halaman **`RESIT_KEW38E`** (sumber utama baris resit ke helaian bulan sasaran), **`JADUAL_PECAHAN`** (sumber saluran & nilai `N/A` daripada *Pecahan Terimaan Pindahan Kredit*), dan **`DOKUMEN_SOKONGAN`** (borang serahan, emel, senarai subsidiari *ebankers*, dan penyata akaun bank) agar dokumen rujukan tidak mencipta baris resit palsu atau mengganggu ekstraksi resit utama.
3. **Pelarasan `N/A` Ke Lajur `N` & Logikal *Fallback* Key-In Manual:**
   - Apabila angka `N/A` positif jelas dibaca dan sepadan dengan saluran aktif, sistem memindahkannya ke **Lajur `N`** (`N/A (KOD A0452103)`) serta menolak amaun yang sama daripada **Lajur `G`** (`TPP (KOD A0452103)`) pada resit induk saluran berkaitan (`BIMB836` dan `BIMB858`) tanpa mengubah jumlah di **Lajur `O`** (`=SUM(G:N)`).
   - Sekiranya label `N/A` wujud tetapi angkanya kabur/sukar dibaca pada jadual berbintik, bilangan angka tidak sepadan dengan saluran, atau jadual bank kabur, sistem **tidak meneka nilai**—sebaliknya memaparkan **sepanduk kuning amaran manual di Menu Utama** (berserta butang **Buka Excel Sekarang**), amaran kuning dalam **Log**, dan status semakan manual pada tetingkap ringkasan akhir lengkap dengan nombor resit dan baris sasaran.
4. **Overwrite Bersih, Semakan Ralat & Auto-Simpan Log:**
   - Apabila rekod pendua dikemas kini, baris lama bagi `TARIKH RESIT` sasaran dipadam sebelum menulis semula rekod baharu terformat serta menyusun semula nombor `BIL` dan formula `=SUM(G:N)`[cite: 11].
   - Menyerlahkan baris **`ALERT SALAH KODING`** (`GR` / `ETB`), menyemak panjang No. Kad Pengenalan bukan 12 digit (sambil mengekalkan angka sifar di hadapan bagi No. KP 12 digit yang bermula dengan `0`), serta menyimpan log penuh secara automatik ke folder `logs`[cite: 11].
5. **Daripada Versi `2.6.0` Ke `ENJIN 3.0` (`v3.0.0`):**
   - Menjadikan **`ENJIN 3.0`** (`resit_gui_app_v3_0_0.py`) sebagai kesinambungan rasmi selepas `v2.6.0` (termasuk keupayaan eksport PDF dan cetakan pencetak daripada `v2.6.2`) dengan penambahan berikut[cite: 11]:
     - **Pengisian Ruangan `CATATAN` (Lajur `P`) Bagi Kod `K` & `L`:** Mengisi lajur `CATATAN` secara automatik bagi transaksi pemulangan balik di **Lajur `K`** (`PULANGAN BALIK TAHUN SEMASA - DALAM NEGARA - (KOD B0441101)`) dan **Lajur `L`** (`PULANGAN BALIK TAHUN SEMASA - LUAR NEGARA - (KOD B0441201)`), disertakan butiran rujukan pemulangan balik pada resit jika ada.
     - **Pilihan Cetak PDF & Cetakan Fizikal Pencetak:** Menyediakan butang **Simpan PDF...** dan **Cetak (Printer)** pada tetingkap ringkasan akhir (serta pilihan lampiran log penuh dan butang **Cetak / PDF Ringkasan** di Menu Utama).
     - **Animasi Beruang Lebih Besar & Berjenaka:** Memperbesarkan saiz paparan animasi beruang (`BlueBearRunning.gif` / emoji sandaran) dengan kapsyen jenaka bergilir sepanjang tempoh menunggu proses imbasan OCR.

---
<img width="1081" height="1035" alt="image" src="https://github.com/user-attachments/assets/0f84c74b-7834-4a27-a1dd-97005d113c4c" />

## Ciri-Ciri Utama

- **Pemilihan Folder Input (PDF) & Output (Excel):** Menyokong folder lalai `C:\Ocr2Xlsr` serta pemilihan folder tersuai yang disimpan ke fail konfigurasi[cite: 11].
- **Penapis Tarikh Resit Sasaran:** Memilih **Tahun**, **Bulan (Helaian)**, dan **Hari** (atau `SEMUA HARI`) supaya hanya resit yang sepadan diproses ke helaian bulan berkaitan[cite: 11].
- **OCR Automatik & Cache Pantas (PyMuPDF + Tesseract):** Mengimbas halaman PDF yang tidak mempunyai lapisan teks atau mempunyai teks minimum pada resolusi 300 DPI, lengkap dengan *cache* OCR dan penapisan bintik (*median denoise*) untuk jadual[cite: 11].
- **Pengisian `CATATAN` Kod `K` & `L`:** Menjana label kod `B0441101` (Dalam Negara) dan `B0441201` (Luar Negara) serta butiran perihal pemulangan balik pada lajur `CATATAN`.
- **Pelarasan *Balancing* `N/A` & Notifikasi Manual:** Menyelaraskan nilai `N/A` ke Lajur `N` dan mengurangkan Lajur `G` (`TPP`), atau mencetuskan notifikasi *key-in* manual di Menu Utama dan Log apabila angka `N/A` sukar dibaca[cite: 11].
- **Simpan PDF & Cetakan Pencetak:** Menjana laporan PDF bersaiz A4 Landskap dan menghantar arahan cetak ke pencetak Windows.
- **Pengurusan Sejarah Imbasan & Log:** Menyediakan butang **Reset Sejarah Imbasan PDF**, auto-simpan log ke `%LOCALAPPDATA%\Ocr2Xlsr\logs\`, dan butang **Folder Log**[cite: 11].

---

## Struktur Lokasi & Fail

- **Skrip Utama (ENJIN 3.0):** `resit_gui_app_v3_0_0.py` *(kesinambungan daripada `resit_gui_app_v2_6_0.py`)*[cite: 11]
- **Skrip Bina EXE:** `buildexe.bat`[cite: 11]
- **Skrip Installer (Inno Setup):** `Ocr2Xlsr_Installer.iss`[cite: 11]
- **Animasi Beruang (Pilihan):** `BlueBearRunning.gif`[cite: 11]
- **Folder Lalai Kerja:** `C:\Ocr2Xlsr`[cite: 11]
- **Fail Masterlist Excel:** `RESIT MASTERLIST <TAHUN>.xlsx` (contoh: `RESIT MASTERLIST 2026.xlsx`)[cite: 11]
- **Data Aplikasi, Log & Laporan (`%LOCALAPPDATA%\Ocr2Xlsr`):**
  - `tetapan_resit.ini` — Tetapan folder input/output dan laluan Tesseract
  - `rekod_fail_diproses.json` — Rekod sejarah imbasan fail PDF
  - `ocr_cache\` — *Cache* hasil ekstraksi/OCR halaman PDF
  - `logs\` — Fail log `.txt` bagi setiap sesi pemprosesan
  - `laporan_pdf\` — Fail laporan ringkasan PDF & fail cetakan yang dijana[cite: 11]

---

## Cara Menjalankan

### 1. Menjalankan Melalui Python
Pastikan pustaka yang diperlukan telah dipasang (`pymupdf`, `pytesseract`, `pillow`, `openpyxl`) serta **Tesseract OCR** tersedia pada sistem[cite: 11]:

```bash
python resit_gui_app_v3_0_0.py
