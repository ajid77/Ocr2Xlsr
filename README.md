# Sistem Automasi Resit Kerajaan (iGFMAS -> Excel) v2.5

Aplikasi desktop Python berasaskan Tkinter untuk mengekstrak maklumat resit rasmi **Kew. 38E** daripada fail PDF (termasuk dokumen imbasan OCR), memproses jadual **Pecahan Terimaan Pindahan Kredit**, melaksanakan pelarasan *balancing* kategori **`N/A` (`KOD A0452103`)**, dan mengemas kini fail masterlist Excel (`RESIT MASTERLIST <TAHUN>.xlsx`) berserta auto-simpan log.

---

## Ringkasan Naratif & Evolusi Sistem

Sistem ini dibangunkan dan diperhalusi secara berperingkat berdasarkan keperluan operasi sebenar serta semakan silang hasil janaan pada helaian bulan (seperti `DISEMBER`, tarikh `01.12.2026`) dan fail log pemantauan:

1. **Klasifikasi Peranan Halaman PDF:**
   - Membezakan halaman **`RESIT_KEW38E`** (sumber utama baris resit ke helaian bulan sasaran), **`JADUAL_PECAHAN`** (sumber saluran & nilai `N/A` daripada *Pecahan Terimaan Pindahan Kredit*), dan **`DOKUMEN_SOKONGAN`** (borang serahan, emel, senarai subsidiari *ebankers*, dan penyata akaun bank) agar dokumen rujukan tidak mencipta baris resit palsu atau mengganggu ekstraksi resit utama.
2. **Pemetaan Saluran & Resit Induk:**
   - Resit individu `GANTI RUGI` (`GR`) diasingkan mengikut rekod pembayar, manakala resit induk saluran (`POS`, `BIMB836`, `BIMB858`, `CIMB`) dipadankan mengikut saluran pembayaran dan baki `TPP` yang mencukupi.
3. **Pelarasan `N/A` Ke Lajur `N` & *Balancing* Lajur `G` (`TPP`):**
   - Nilai `N/A` dipindahkan ke **Lajur `N`** (`N/A (KOD A0452103)`) dan amaun yang sama ditolak daripada **Lajur `G`** (`TPP (KOD A0452103)`) pada resit induk saluran berkaitan (`BIMB836` dan `BIMB858`), tanpa mengubah jumlah resit induk di **Lajur `O`** (`=SUM(G:N)`) dan tanpa tersalah padan ke saluran `CIMB` atau menjumlahkan salinan jadual berulang secara berganda.
4. **Semakan Ralat, Rekod Pendua & Auto-Simpan Log:**
   - Menyerlahkan baris **`ALERT SALAH KODING`** (contohnya `GR` / `ETB`), menyemak panjang No. Kad Pengenalan bukan 12 digit, meminta pengesahan untuk rekod pendua, serta menyimpan log penuh secara automatik ke folder `logs`.
5. **Versi Final `2.5` & Kepraktisan Penggunaan:**
   - Menjadikan versi `2.5` sebagai rujukan utama di PC/Windows (lebih praktikal berbanding APK Android kerana pemprosesan OCR PDF berat, akses fail/folder, dan pemeliharaan format Excel) serta menyokong pembungkusan `.exe` melalui `buildexe.bat`.

---

## Ciri-Ciri Utama

- **Pemilihan Folder Input (PDF) & Output (Excel):** Menyokong folder lalai `C:\Ocr2Xlsr` serta pemilihan folder tersuai yang disimpan ke fail konfigurasi.
- **Penapis Tarikh Resit Sasaran:** Memilih **Tahun**, **Bulan (Helaian)**, dan **Hari** (atau `SEMUA HARI`) supaya hanya resit yang sepadan diproses ke helaian bulan berkaitan.
- **OCR Automatik (PyMuPDF + Tesseract):** Mengimbas halaman PDF yang tidak mempunyai lapisan teks atau mempunyai teks minimum pada resolusi 300 DPI.
- **Pelarasan *Balancing* `N/A`:** Menyelaraskan nilai `N/A` ke Lajur `N` dan mengurangkan Lajur `G` (`TPP`), lengkap dengan notifikasi pada log dan tetingkap ringkasan eksport.
- **Pengurusan Sejarah Imbasan & Log:** Menyediakan butang **Reset Sejarah Imbasan PDF**, auto-simpan log ke `%LOCALAPPDATA%\Ocr2Xlsr\logs\`, dan butang **Folder Log**.

---

## Struktur Lokasi & Fail

- **Skrip Utama:** `resit_gui_app_v2_5.py`
- **Skrip Bina EXE:** `buildexe.bat`
- **Folder Lalai Kerja:** `C:\Ocr2Xlsr`
- **Fail Masterlist Excel:** `RESIT MASTERLIST <TAHUN>.xlsx` (contoh: `RESIT MASTERLIST 2026.xlsx`)
- **Data Aplikasi & Log (`%LOCALAPPDATA%\Ocr2Xlsr`):**
  - `tetapan_resit.ini` — Tetapan folder input/output dan laluan Tesseract.
  - `rekod_fail_diproses.json` — Rekod sejarah imbasan fail PDF.
  - `logs\` — Fail log `.txt` bagi setiap sesi pemprosesan.

---

## Cara Menjalankan

### 1. Menjalankan Melalui Python
Pastikan pustaka yang diperlukan telah dipasang (`pymupdf`, `pytesseract`, `pillow`, `openpyxl`) serta **Tesseract OCR** tersedia pada sistem:

```bash
python resit_gui_app_v2_5.py
```

### 2. Membina Fail `.exe` Melalui `buildexe.bat`
1. Letakkan `buildexe.bat` di folder yang sama dengan `resit_gui_app_v2_5.py`.
2. Klik dua kali `buildexe.bat` untuk menjana `ResitMasterlist_v2.5.exe` menggunakan PyInstaller.
3. Jalankan `ResitMasterlist_v2.5.exe` terus tanpa perlu membuka terminal setiap kali.

---

## Panduan Ringkas Sebelum Eksport

- Tutup fail `RESIT MASTERLIST <TAHUN>.xlsx` di Microsoft Excel sebelum memulakan proses eksport.
- Klik **Reset Sejarah Imbasan PDF** jika anda mahu memaksa semua fail PDF dalam folder input diimbas semula.
- Semak tab log dan fail `.txt` dalam **Folder Log** selepas eksport selesai untuk mengesahkan pelarasan `N/A`, amaran salah koding, dan semakan No. KP.