import configparser
import os
import re
import shutil
import sys
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, scrolledtext, ttk
import pymupdf as fitz
import pytesseract
from PIL import Image, ImageOps
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# --- TETAPAN ASAS ---
DEFAULT_WORK_DIR = r"C:\Ocr2Xlsr"
DEFAULT_START_BIL = 210
KOD_COLUMNS = ["G", "H", "I", "J", "K", "L", "M", "N"]

BULAN_MELAYU = [
    "JANUARI", "FEBRUARI", "MAC", "APRIL", "MEI", "JUN",
    "JULAI", "OGOS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DISEMBER"
]


def dapatkan_laluan_config():
    base_appdata = os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))
    config_dir = os.path.join(base_appdata, "Ocr2Xlsr")
    os.makedirs(config_dir, exist_ok=True)
    return os.path.join(config_dir, "tetapan_resit.ini")


CONFIG_FILE = dapatkan_laluan_config()


def pastikan_folder_lalai():
    try:
        os.makedirs(DEFAULT_WORK_DIR, exist_ok=True)
    except Exception:
        pass


def cari_tesseract():
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        bundled = os.path.join(sys._MEIPASS, "Tesseract-OCR", "tesseract.exe")
        if os.path.exists(bundled):
            return bundled

    in_path = shutil.which("tesseract")
    if in_path and os.path.exists(in_path):
        return in_path

    calon_lokasi = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Programs\Tesseract-OCR\tesseract.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Tesseract-OCR\tesseract.exe"),
    ]
    for path in calon_lokasi:
        if path and os.path.exists(path):
            return path
    return ""


def muat_tetapan_lokasi():
    pastikan_folder_lalai()
    config = configparser.ConfigParser()
    folder_pdf = DEFAULT_WORK_DIR
    folder_excel = DEFAULT_WORK_DIR
    tesseract_saved = ""

    if os.path.exists(CONFIG_FILE):
        config.read(CONFIG_FILE, encoding="utf-8")
        saved_pdf = config.get("TETAPAN", "FOLDER_PDF", fallback="").strip()
        saved_excel = config.get("TETAPAN", "FOLDER_EXCEL", fallback="").strip()
        tesseract_saved = config.get("TETAPAN", "TESSERACT_PATH", fallback="").strip()

        if saved_pdf and os.path.exists(saved_pdf):
            folder_pdf = saved_pdf
        if saved_excel and os.path.exists(saved_excel):
            folder_excel = saved_excel

    return folder_pdf, folder_excel, tesseract_saved


def simpan_tetapan_ke_fail(folder_pdf, folder_excel, tesseract_path=""):
    config = configparser.ConfigParser()
    config["TETAPAN"] = {
        "FOLDER_PDF": folder_pdf,
        "FOLDER_EXCEL": folder_excel,
        "TESSERACT_PATH": tesseract_path,
    }
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        config.write(f)


def normalize_ocr_digits(teks):
    """Penormalan penuh huruf-ke-nombor bagi menangani kesilapan lazim OCR."""
    return (
        teks.upper()
        .replace("O", "0")
        .replace("Q", "0")
        .replace("D", "0")
        .replace("I", "1")
        .replace("L", "1")
        .replace("|", "1")
        .replace("!", "1")
        .replace("]", "1")
        .replace("[", "1")
        .replace("Z", "2")
        .replace("S", "5")
        .replace("G", "6")
        .replace("B", "8")
    )


def ocr_zon_khas(page_img, box_rel, psm=6):
    """Potong (crop) mengikut peratusan halaman, besarkan 2x ganda & jalankan OCR sasaran."""
    if page_img is None:
        return ""
    w, h = page_img.size
    crop_box = (
        int(box_rel[0] * w),
        int(box_rel[1] * h),
        int(box_rel[2] * w),
        int(box_rel[3] * h),
    )
    sub = page_img.crop(crop_box)
    gray = ImageOps.grayscale(sub)
    upscaled = gray.resize((gray.width * 2, gray.height * 2), Image.Resampling.LANCZOS)
    return pytesseract.image_to_string(upscaled, lang="eng", config=f"--psm {psm}") or ""


def kesan_no_resit(upper_text):
    """Kesan No. Resit Kew. 38E walaupun ada ralat huruf/ruang OCR (seperti R302B01 atau ruang kosong)."""
    for m in re.finditer(r"2[0OQD][\s0-9OQDIL|!\[\]ZSGB]{8,15}[RKP][\s0-9OQDIL|!\[\]ZSGB]{6,9}", upper_text):
        raw = m.group(0)
        m_split = re.match(r"^(.{10,17}?)([RKP])(.*)$", raw)
        if not m_split:
            continue
        kiri_d = normalize_ocr_digits(re.sub(r"\s+", "", m_split.group(1)))
        kanan_d = normalize_ocr_digits(re.sub(r"\s+", "", m_split.group(3)))
        m_kiri = re.search(r"(20\d{10})$", kiri_d)
        m_kanan = re.match(r"(\d{6})", kanan_d)
        if m_kiri and m_kanan:
            return m_kiri.group(1) + "R" + m_kanan.group(1)

    # Sandaran melalui kod PTJ 62300901 + R + 6 digit
    for m in re.finditer(r"([0-9OQDIL|!\[\]ZSGB]{8,13})\s*[RKP]\s*([0-9OQDIL|!\[\]ZSGB]{6})", upper_text):
        kd = normalize_ocr_digits(m.group(1))
        rd = normalize_ocr_digits(m.group(2))
        if "62300901" in kd and len(rd) == 6 and rd.isdigit():
            yr = kd[:4] if len(kd) >= 12 and kd[:2] == "20" else "2026"
            return f"{yr}62300901R{rd}"

    return None


def ekstrak_senarai_kod(zon_jadual):
    """Kesan semua Kod Akaun dalam jadual tanpa terganggu oleh garisan kotak menegak '|'."""
    peta_akhiran = {
        "0452103": "G",
        "0176103": "H",
        "0181101": "I",
        "0182503": "J",
        "0441101": "K",
        "0441201": "L",
        "0441102": "L",
        "0441299": "L",
        "0275401": "M",
    }
    corak = r"(0452103|0176103|0181101|0182503|0441101|0441201|0441102|0441299|0275401)"
    norm_z = normalize_ocr_digits(zon_jadual)
    padanan = re.findall(corak, norm_z)
    if not padanan:
        padat = "\n".join(re.sub(r"[ \t]+", "", baris) for baris in norm_z.splitlines())
        padanan = re.findall(corak, padat)
    return [peta_akhiran[p] for p in padanan]


def bersihkan_nama_pembayar(raw_nama):
    """Buang simbol hingar OCR pada permulaan/hujung nama & betulkan ejaan BINTI."""
    s = re.split(
        r"\b(?:KERAJAAN\s+MALAYSIA|RESIT\s+RASMI|\(?KEW\.?\s*38|NO\.?\s*RESIT|TARIKH|MUKA\s+SURAT)\b",
        raw_nama.upper(),
    )[0]
    s = re.sub(r"^[^A-Z]+", "", s).strip()
    s = re.sub(r"\bBINT[I1!\]|L]+\b", "BINTI", s)
    s = re.sub(r"[^A-Z0-9@/'\-\s.]", "", s)
    s = re.sub(r"\bBINT(?=\s)", "BINTI", s)
    s = " ".join(s.split())

    if "BANK ISLAM" in s:
        return "BANK ISLAM"
    if "CIMB BANK" in s:
        return "CIMB BANK BERHAD"
    if "POS MALAYSIA" in s:
        return "POS MALAYSIA BERHAD"
    return s


def ekstrak_nama_dan_pelanggan(upper_text):
    """Ekstrak Nama Pembayar & No. Pelanggan (kebal simbol ‘, > atau susunan 2 lajur)."""
    nama_pembayar = ""
    raw_pelanggan = ""

    # 1. Cuba bacaan sebaris (terima sebarang simbol bacaan seperti ‘, >, :, | selepas label)
    m_nama = re.search(r"DITERIMA\s+DARIPADA[^A-Z0-9\n\r]*([A-Z][^\n\r]+)", upper_text)
    if m_nama:
        calon = bersihkan_nama_pembayar(m_nama.group(1))
        if calon and not any(k in calon for k in ("NO. PELANGGAN", "NO PELANGGAN", "ALAMAT")):
            nama_pembayar = calon

    m_pel = re.search(r"NO\.?\s*PELANGGAN[^A-Z0-9\n\r]*([A-Z0-9][^\n\r]+)", upper_text)
    if m_pel:
        calon_p = re.split(
            r"\b(?:KERAJAAN\s+MALAYSIA|RESIT\s+RASMI|\(?KEW\.?\s*38|NO\.?\s*RESIT|TARIKH|ALAMAT)\b",
            m_pel.group(1).strip(),
        )[0].strip()
        if calon_p:
            raw_pelanggan = calon_p

    # 2. Jika terpisah kepada 2 blok atau nama masih kosong
    if not raw_pelanggan or not nama_pembayar:
        baris_senarai = [b.strip() for b in upper_text.splitlines() if b.strip()]
        for idx, baris in enumerate(baris_senarai):
            if re.search(r"(POS\s*/|BIMB\s*/|CIMB\s*/|\d{12}\s*/\s*6000|\b6000\d{6}\b)", baris):
                if not raw_pelanggan:
                    b_bersih = re.sub(r"^.*NO\.?\s*PELANGGAN[^A-Z0-9]*", "", baris)
                    raw_pelanggan = re.sub(r"^[^A-Z0-9]+", "", b_bersih)
                if not nama_pembayar and idx > 0:
                    sebelum = re.sub(r"^.*DITERIMA\s+DARIPADA[^A-Z0-9]*", "", baris_senarai[idx - 1])
                    calon_n = bersihkan_nama_pembayar(sebelum)
                    if calon_n and not any(k in calon_n for k in ("PELANGGAN", "ALAMAT", "TARIKH", "MUKA SURAT")):
                        nama_pembayar = calon_n
                break

    return nama_pembayar, raw_pelanggan


def detect_pdf_context(pages_data):
    full_upper = "\n".join(d["text"].upper() for d in pages_data)
    report_mode = ""
    report_match = re.search(
        r"LAPORAN\s+PENGENALPASTIAN?\s+PEMBAYAR[\s_\-:]*([A-Z0-9]+)",
        full_upper,
    )
    if report_match:
        cand = report_match.group(1).strip()
        if cand in ("POS", "BIMB836", "BIMB858", "CIMB"):
            report_mode = cand
    return report_mode, full_upper


def kesan_mode_bayaran_resit(upper_text, raw_pelanggan, nama_pembayar, report_mode):
    if "POS MALAYSIA" in nama_pembayar or "POS/" in raw_pelanggan or re.search(r"\bPOS\s*/\s*6000", upper_text):
        return "POS"
    if re.search(r"ACC\s*NO\s*[:\-]?\s*1?858|62300901\d*13B|62300901[I1|]3B", upper_text):
        return "BIMB858"
    if re.search(r"ACC\s*NO\s*[:\-]?\s*1?836|62300901\d*11B|62300901[I1|]{2}B", upper_text):
        return "BIMB836"
    if (
        "CIMB BANK" in nama_pembayar
        or "CIMB/" in raw_pelanggan
        or re.search(r"KPTMAL|62300901C|CIMB\s*/\s*6000", upper_text)
    ):
        return "CIMB"
    if re.search(r"\bBIMB\s*/\s*6000", upper_text) or "BANK ISLAM" in nama_pembayar:
        return report_mode if report_mode.startswith("BIMB") else "BIMB836"
    if re.search(r"CARA\s+BAYARAN.*CEK|\bCEK\s+TEMPATAN\b", upper_text, re.DOTALL):
        return "CEK TEMPATAN"
    if re.search(r"CARA\s+BAYARAN.*TUNAI", upper_text, re.DOTALL):
        return "TUNAI"
    return report_mode


def parse_amaun_str(s):
    s = s.strip()
    if re.match(r"^\d{1,3}(?:,\d{3})+,\d{2}$", s):
        s = s[:-3].replace(",", "") + "." + s[-2:]
    else:
        s = s.replace(",", "")
    return float(s)


def parse_kew38e_receipt(source_label, page_text, page_img, report_mode, pdf_full_upper):
    upper_text = page_text.upper()

    # 1. Kesan No. Resit (dengan sandaran imbasan semula--psm 3 & crop penjuru kanan-atas jika gagal)
    no_resit = kesan_no_resit(upper_text)
    if not no_resit and page_img is not None:
        teks_header_kanan = ocr_zon_khas(page_img, (0.52, 0.02, 0.98, 0.15), psm=6).upper()
        no_resit = kesan_no_resit(teks_header_kanan)
        if not no_resit:
            teks_psm3 = (pytesseract.image_to_string(page_img, lang="eng", config="--psm 3") or "").upper()
            no_resit = kesan_no_resit(teks_psm3)
            if no_resit:
                upper_text = upper_text + "\n" + teks_psm3

    if not no_resit:
        return None

    # 2. Kesan Tarikh Resit (elak BERTARIKH dalam Catatan)
    tarikh = ""
    tarikh_match = re.search(r"(?<![A-Z])TARIKH\s*[|:\-]?\s*(\d{2}[./-]\d{2}[./-]\d{4})", upper_text)
    if tarikh_match:
        tarikh = re.sub(r"[/-]", ".", tarikh_match.group(1))
    else:
        ts_match = re.search(r"\((\d{2}[./-]\d{2}[./-]\d{4})\)\s*\(\d{1,2}:\d{2}", upper_text)
        if ts_match:
            tarikh = re.sub(r"[/-]", ".", ts_match.group(1))
        elif page_img is not None:
            teks_hdr = ocr_zon_khas(page_img, (0.52, 0.02, 0.98, 0.15), psm=6).upper()
            tm2 = re.search(r"(\d{2}[./-]\d{2}[./-]\d{4})", teks_hdr)
            if tm2:
                tarikh = re.sub(r"[/-]", ".", tm2.group(1))

    # 3. Kesan Nama Pembayar & No. Pelanggan (dengan sandaran crop zon penerima jika nama kosong!)
    nama_pembayar, raw_pelanggan = ekstrak_nama_dan_pelanggan(upper_text)
    if (not nama_pembayar or not raw_pelanggan) and page_img is not None:
        # Zon nilai 'Diterima daripada' & 'No. Pelanggan' pada borang Kew. 38E
        zon_penerima = ocr_zon_khas(page_img, (0.31, 0.11, 0.96, 0.20), psm=6).upper()
        baris_z = [b.strip() for b in zon_penerima.splitlines() if b.strip()]
        for idx, b in enumerate(baris_z):
            if not raw_pelanggan and re.search(r"(POS|BIMB|CIMB|\d{12}|6000\d{4})", b):
                raw_pelanggan = re.sub(r"^[^A-Z0-9]+", "", b)
                if not nama_pembayar and idx > 0:
                    nama_pembayar = bersihkan_nama_pembayar(baris_z[idx - 1])
                break
        if not nama_pembayar and baris_z:
            calon_pertama = bersihkan_nama_pembayar(baris_z[0])
            if calon_pertama and not re.search(r"\d{6}", calon_pertama):
                nama_pembayar = calon_pertama

    # 4. Ekstrak 12 digit No. KP individu sahaja
    no_kp = None
    adalah_bank_agensi = any(
        b in nama_pembayar or b in raw_pelanggan for b in ("POS MALAYSIA", "POS/", "BANK ISLAM", "BIMB/", "CIMB")
    )
    if not adalah_bank_agensi:
        ic_match = re.search(r"(?<!\d)(\d{12})(?=\s*/|\b)", raw_pelanggan)
        if not ic_match:
            ic_match = re.search(r"KP[TM]\.?\s*\([A-Z]+\)\s*(\d{12})", upper_text)
        if ic_match:
            no_kp = int(ic_match.group(1))

    # 5. Kesan Mode Bayaran per resit
    mode_bayaran = kesan_mode_bayaran_resit(upper_text, raw_pelanggan, nama_pembayar, report_mode)

    # 6. Ekstrak pasangan Kod Akaun & Amaun (kebal garisan kotak jadual + crop lajur Kod Akaun jika perlu)
    sebelum_jumlah = re.split(r"JUMLAH\s+(?:SEBELUM|SELEPAS)\s+CUKAI|CUKAI\s*\(0", upper_text)[0]
    if "AMAUN" in sebelum_jumlah:
        zon_jadual = re.split(r"AMAUN\s*\(?RM\)?", sebelum_jumlah, maxsplit=1)[1]
    else:
        zon_jadual = sebelum_jumlah

    senarai_kol = ekstrak_senarai_kod(zon_jadual)
    if not senarai_kol and page_img is not None:
        # Crop terus lajur 'Kod Akaun' pada jadual Kew. 38E (x: 58%..78%, y: 28%..50%)
        zon_kod_crop = ocr_zon_khas(page_img, (0.58, 0.28, 0.78, 0.50), psm=6).upper()
        senarai_kol = ekstrak_senarai_kod(zon_kod_crop)

    raw_amaun = re.findall(
        r"(?<![0-9./-])([0-9]{1,3}(?:,[0-9]{3})*[.,][0-9]{2})(?![0-9./%-])",
        zon_jadual,
    )
    senarai_amaun = [parse_amaun_str(a) for a in raw_amaun]

    jum_match = re.search(
        r"JUMLAH\s+SELEPAS\s+CUKAI[\s|:\-]*([0-9]{1,3}(?:,[0-9]{3})*[.,][0-9]{2})",
        upper_text,
    )
    jumlah_rasmi = parse_amaun_str(jum_match.group(1)) if jum_match else 0.0

    amounts_by_col = {c: 0.0 for c in KOD_COLUMNS}
    if senarai_kol and len(senarai_kol) == len(senarai_amaun):
        for kol, val in zip(senarai_kol, senarai_amaun):
            if kol == "G" and "N/A" in zon_jadual and adalah_bank_agensi:
                amounts_by_col["N"] += val
            else:
                amounts_by_col[kol] += val
    elif senarai_kol and (senarai_amaun or jumlah_rasmi > 0):
        if len(senarai_kol) == 1:
            amounts_by_col[senarai_kol[0]] = jumlah_rasmi if jumlah_rasmi > 0 else senarai_amaun[0]
        else:
            for kol, val in zip(senarai_kol, senarai_amaun):
                amounts_by_col[kol] += val
    else:
        # Sandaran pintar berdasarkan teks Perihal Terimaan (elak tersasar ke G secara membuta tuli)
        nilai_fallback = jumlah_rasmi if jumlah_rasmi > 0 else (senarai_amaun[0] if senarai_amaun else 0.0)
        semua_kod = ekstrak_senarai_kod(upper_text)
        if semua_kod:
            kol_fb = semua_kod[0]
        elif "ELAUN TERLEBIH" in upper_text or "TAHUN LALU" in upper_text:
            kol_fb = "I"
        elif "HUTANG LAPUK" in upper_text:
            kol_fb = "J"
        elif "RUJUK INVOIS" in upper_text or "PECAH KONTRAK" in upper_text:
            kol_fb = "H"
        else:
            kol_fb = "G"
        amounts_by_col[kol_fb] = nilai_fallback

    # 7. Peraturan Catatan & SALAH KODING Automatik (No. KP individu di bawah ETB Kolum I)
    catatan = ""
    if (no_kp is not None and amounts_by_col["I"] > 0) or "SALAH KOD" in upper_text:
        catatan = "SALAH KODING ( SISTEM IGFMAS SECARA AUTOMATIK LETAK IC DI BAWAH ETB)"
    elif "PEMULANGAN BALIK" in upper_text or "PEMULANGAN BAKI" in upper_text:
        pem_match = re.search(r"(PEMULANGAN\s+BA(?:LIK|KI)[^\n\r]+)", upper_text)
        catatan = pem_match.group(1).strip() if pem_match else "PEMULANGAN BALIK"

    jumlah_dikira = sum(amounts_by_col.values())

    return {
        "TARIKH": tarikh,
        "NO_RESIT": no_resit,
        "MODE_BAYARAN": mode_bayaran,
        "NAMA_PEMBAYAR": nama_pembayar,
        "NO_KP": no_kp,
        "AMOUNTS_BY_COL": amounts_by_col,
        "AMOUNT_TOTAL": jumlah_dikira,
        "OFFICIAL_TOTAL": jumlah_rasmi,
        "CATATAN": catatan,
        "SOURCE": source_label,
    }


class ResitKerajaanApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistem Automasi Resit Kerajaan (iGFMAS -> Excel)")
        self.root.geometry("800x745")
        self.root.resizable(False, False)

        style = ttk.Style()
        style.theme_use("vista" if "vista" in style.theme_names() else "clam")
        style.configure("Header.TLabel", font=("Segoe UI", 14, "bold"), foreground="#1B365D")
        style.configure("SubHeader.TLabel", font=("Segoe UI", 9), foreground="#555555")
        style.configure("Bold.TLabel", font=("Segoe UI", 10, "bold"))
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=8)
        style.configure("Save.TButton", font=("Segoe UI", 9, "bold"), padding=5)
        style.configure("FooterTitle.TLabel", font=("Segoe UI", 8, "bold"), foreground="#1B365D")
        style.configure("FooterText.TLabel", font=("Segoe UI", 8), foreground="#444444")

        folder_pdf_awal, folder_excel_awal, tesseract_saved = muat_tetapan_lokasi()
        self.folder_pdf_var = tk.StringVar(value=folder_pdf_awal)
        self.folder_excel_var = tk.StringVar(value=folder_excel_awal)
        self.tahun_var = tk.StringVar(value=str(datetime.now().year))
        self.bulan_var = tk.StringVar(value=BULAN_MELAYU[datetime.now().month - 1])
        self.status_fail_var = tk.StringVar()

        if tesseract_saved and os.path.exists(tesseract_saved):
            self.tesseract_path = tesseract_saved
        else:
            self.tesseract_path = cari_tesseract()

        self._bina_antaramuka()
        self._kemaskini_label_sasaran()

        if not self.tesseract_path:
            self.log("[PERHATIAN] Tesseract OCR tidak dijumpai secara automatik. Sila klik 'Tetapan OCR' jika imbasan gagal.")

    def _bina_antaramuka(self):
        main_frame = ttk.Frame(self.root, padding=(20, 16, 20, 12))
        main_frame.pack(fill="both", expand=True)

        ttk.Label(main_frame, text="AUTOMASI EKSPORT RESIT KERAJAAN KE EXCEL", style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            main_frame,
            text="Mengekstrak data resit PDF (Kew. 38E 01) secara automatik ke dalam RESIT MASTERLIST.",
            style="SubHeader.TLabel",
        ).pack(anchor="w", pady=(0, 12))

        lokasi_box = ttk.LabelFrame(main_frame, text=" 1. Tetapan Lokasi Input (PDF) & Output (Excel) ", padding=10)
        lokasi_box.pack(fill="x", pady=(0, 10))

        ttk.Label(lokasi_box, text="Folder Fail PDF Resit (Input):", style="Bold.TLabel").pack(anchor="w")
        pdf_row = ttk.Frame(lokasi_box)
        pdf_row.pack(fill="x", pady=(2, 8))

        ttk.Entry(pdf_row, textvariable=self.folder_pdf_var, state="readonly", font=("Segoe UI", 9)).pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        ttk.Button(pdf_row, text="Pilih Folder PDF...", width=18, command=self.pilih_folder_pdf).pack(side="right")

        ttk.Label(lokasi_box, text="Folder Fail Excel Masterlist (Output):", style="Bold.TLabel").pack(anchor="w")
        excel_row = ttk.Frame(lokasi_box)
        excel_row.pack(fill="x", pady=(2, 10))

        ttk.Entry(excel_row, textvariable=self.folder_excel_var, state="readonly", font=("Segoe UI", 9)).pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        ttk.Button(excel_row, text="Pilih Folder Excel...", width=18, command=self.pilih_folder_excel).pack(side="right")

        opt_row = ttk.Frame(lokasi_box)
        opt_row.pack(fill="x")

        ttk.Button(
            opt_row,
            text="💾 Simpan Tetapan Lokasi",
            style="Save.TButton",
            command=self.simpan_lokasi_manual,
        ).pack(side="left", padx=(0, 8))

        ttk.Button(
            opt_row,
            text="↺ Reset Lalai (C:\\Ocr2Xlsr)",
            command=self.reset_lokasi_lalai,
        ).pack(side="left", ipady=3)

        ttk.Label(
            opt_row,
            text="Lokasi tersimpan akan digunakan secara automatik setiap kali sistem dibuka.",
            foreground="#555555",
            font=("Segoe UI", 8, "italic"),
        ).pack(side="right")

        tarikh_box = ttk.LabelFrame(main_frame, text=" 2. Tetapan Tahun & Bulan Masterlist ", padding=10)
        tarikh_box.pack(fill="x", pady=(0, 12))

        grid_frame = ttk.Frame(tarikh_box)
        grid_frame.pack(fill="x")

        ttk.Label(grid_frame, text="Tahun Masterlist:", style="Bold.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8))
        tahun_list = [str(y) for y in range(2024, 2031)]
        self.tahun_combo = ttk.Combobox(grid_frame, textvariable=self.tahun_var, values=tahun_list, width=10, state="readonly", font=("Segoe UI", 10))
        self.tahun_combo.grid(row=0, column=1, sticky="w", padx=(0, 25))
        self.tahun_combo.bind("<<ComboboxSelected>>", lambda e: self._kemaskini_label_sasaran())

        ttk.Label(grid_frame, text="Bulan (Helaian Excel):", style="Bold.TLabel").grid(row=0, column=2, sticky="w", padx=(0, 8))
        self.bulan_combo = ttk.Combobox(grid_frame, textvariable=self.bulan_var, values=BULAN_MELAYU, width=16, state="readonly", font=("Segoe UI", 10))
        self.bulan_combo.grid(row=0, column=3, sticky="w")
        self.bulan_combo.bind("<<ComboboxSelected>>", lambda e: self._kemaskini_label_sasaran())

        ttk.Label(tarikh_box, textvariable=self.status_fail_var, foreground="#0B5394", font=("Segoe UI", 9, "italic")).pack(anchor="w", pady=(8, 0))

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill="x", pady=(0, 10))

        self.btn_mula = ttk.Button(
            btn_frame,
            text="▶  MULA EKSPORT KE EXCEL",
            style="Primary.TButton",
            command=self.mula_proses_thread,
        )
        self.btn_mula.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.btn_buka_excel = ttk.Button(
            btn_frame,
            text="📂 Buka Fail Excel",
            command=self.buka_fail_excel,
        )
        self.btn_buka_excel.pack(side="left", padx=(0, 8), ipady=6)

        ttk.Button(
            btn_frame,
            text="⚙ Tetapan OCR",
            command=self.tetapkan_tesseract_manual,
        ).pack(side="right", ipady=6)

        self.progress = ttk.Progressbar(main_frame, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 10))

        log_box = ttk.LabelFrame(main_frame, text=" Status & Log Pemprosesan ", padding=8)
        log_box.pack(fill="both", expand=True)

        self.log_text = scrolledtext.ScrolledText(log_box, height=9, font=("Consolas", 9), state="disabled", bg="#F8F9FA")
        self.log_text.pack(fill="both", expand=True)

        ttk.Separator(main_frame, orient="horizontal").pack(fill="x", pady=(10, 6))

        footer_frame = ttk.Frame(main_frame)
        footer_frame.pack(fill="x")

        ttk.Label(footer_frame, text="Unit Kutipan Balik", style="FooterTitle.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Seksyen Kewangan dan Penguatkuasaan", style="FooterText.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Bahagian Biasiswa", style="FooterText.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Kementerian Pendidikan Tinggi", style="FooterTitle.TLabel").pack(anchor="center")

    def _kemaskini_label_sasaran(self):
        tahun = self.tahun_var.get()
        bulan = self.bulan_var.get()
        nama_fail = f"RESIT MASTERLIST {tahun}.xlsx"
        self.status_fail_var.set(f"Fail Sasaran: {nama_fail}  |  Helaian (Worksheet): {bulan}")

    def log(self, mesej):
        def _append():
            self.log_text.configure(state="normal")
            self.log_text.insert(tk.END, mesej + "\n")
            self.log_text.see(tk.END)
            self.log_text.configure(state="disabled")
        self.root.after(0, _append)

    def pilih_folder_pdf(self):
        dipilih = filedialog.askdirectory(
            title="Pilih Folder yang mengandungi Fail PDF Resit",
            initialdir=self.folder_pdf_var.get(),
        )
        if dipilih:
            folder_bersih = os.path.normpath(dipilih)
            self.folder_pdf_var.set(folder_bersih)
            jumlah_pdf = len([f for f in os.listdir(folder_bersih) if f.lower().endswith(".pdf")])
            self.log(f"[INFO] Folder Input PDF dipilih: {folder_bersih} ({jumlah_pdf} fail PDF)")

    def pilih_folder_excel(self):
        dipilih = filedialog.askdirectory(
            title="Pilih Folder yang menyimpan Fail RESIT MASTERLIST Excel",
            initialdir=self.folder_excel_var.get(),
        )
        if dipilih:
            folder_bersih = os.path.normpath(dipilih)
            self.folder_excel_var.set(folder_bersih)
            self.log(f"[INFO] Folder Output Excel dipilih: {folder_bersih}")

    def simpan_lokasi_manual(self):
        folder_pdf = self.folder_pdf_var.get()
        folder_excel = self.folder_excel_var.get()
        simpan_tetapan_ke_fail(folder_pdf, folder_excel, self.tesseract_path)
        self.log(f"[DISIMPAN] Tetapan lokasi berjaya disimpan:\n  -> Input PDF  : {folder_pdf}\n  -> Output Excel: {folder_excel}")
        messagebox.showinfo(
            "Tetapan Disimpan",
            f"Lokasi pilihan anda telah disimpan:\n\nInput PDF:\n{folder_pdf}\n\nOutput Excel:\n{folder_excel}",
        )

    def reset_lokasi_lalai(self):
        pastikan_folder_lalai()
        self.folder_pdf_var.set(DEFAULT_WORK_DIR)
        self.folder_excel_var.set(DEFAULT_WORK_DIR)
        simpan_tetapan_ke_fail(DEFAULT_WORK_DIR, DEFAULT_WORK_DIR, self.tesseract_path)
        self.log(f"[RESET] Lokasi input dan output ditetapkan semula ke lalai: {DEFAULT_WORK_DIR}")

    def tetapkan_tesseract_manual(self):
        exe_path = filedialog.askopenfilename(
            title="Pilih fail tesseract.exe",
            filetypes=[("Executable", "tesseract.exe"), ("All files", "*.*")],
        )
        if exe_path:
            self.tesseract_path = os.path.normpath(exe_path)
            simpan_tetapan_ke_fail(self.folder_pdf_var.get(), self.folder_excel_var.get(), self.tesseract_path)
            self.log(f"[INFO] Laluan Tesseract OCR dikemas kini & disimpan: {self.tesseract_path}")

    def buka_fail_excel(self):
        folder_excel = self.folder_excel_var.get()
        tahun = self.tahun_var.get()
        excel_path = os.path.join(folder_excel, f"RESIT MASTERLIST {tahun}.xlsx")
        if os.path.exists(excel_path):
            os.startfile(excel_path)
        else:
            messagebox.showwarning("Fail Tidak Dijumpai", f"Fail tidak dijumpai di:\n{excel_path}")

    def mula_proses_thread(self):
        folder_pdf = self.folder_pdf_var.get()
        folder_excel = self.folder_excel_var.get()
        tahun = self.tahun_var.get()
        bulan = self.bulan_var.get()
        excel_path = os.path.join(folder_excel, f"RESIT MASTERLIST {tahun}.xlsx")

        if not os.path.exists(folder_pdf):
            messagebox.showerror("Ralat Folder PDF", f"Folder PDF tidak dijumpai:\n{folder_pdf}")
            return

        if not os.path.exists(excel_path):
            messagebox.showerror(
                "Fail Excel Tidak Dijumpai",
                f"Fail 'RESIT MASTERLIST {tahun}.xlsx' tidak dijumpai dalam folder:\n{folder_excel}\n\nSila klik 'Pilih Folder Excel...' untuk memilih lokasi fail Excel anda.",
            )
            return

        if not self.tesseract_path or not os.path.exists(self.tesseract_path):
            messagebox.showerror(
                "Tesseract OCR Diperlukan",
                "Perisian Tesseract OCR tidak dijumpai pada PC ini.\nSila pasang Tesseract OCR atau klik 'Tetapan OCR' untuk memilih fail tesseract.exe.",
            )
            return

        pytesseract.pytesseract.tesseract_cmd = self.tesseract_path
        self.btn_mula.configure(state="disabled")
        self.progress["value"] = 0

        self.log_text.configure(state="normal")
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state="disabled")

        t = threading.Thread(target=self.jalankan_eksport, args=(folder_pdf, excel_path, bulan), daemon=True)
        t.start()

    def jalankan_eksport(self, folder_pdf, excel_path, target_sheet):
        try:
            pdf_files = sorted([f for f in os.listdir(folder_pdf) if f.lower().endswith(".pdf")])
            if not pdf_files:
                self.log("[INFO] Tiada fail PDF dijumpai dalam folder PDF yang dipilih.")
                self.root.after(0, lambda: messagebox.showinfo("Tiada PDF", "Tiada fail PDF dijumpai di dalam folder PDF yang dipilih."))
                return

            self.log(f"Sumber PDF : {folder_pdf}")
            self.log(f"Destinasi  : {excel_path} [{target_sheet}]")
            self.log(f"Memulakan pemprosesan {len(pdf_files)} fail PDF...\n")

            records = []
            total_files = len(pdf_files)

            for idx, pdf_file in enumerate(pdf_files, start=1):
                full_path = os.path.join(folder_pdf, pdf_file)
                self.log(f"[{idx}/{total_files}] Membaca fail: {pdf_file}")

                doc = fitz.open(full_path)
                pages_data = []
                for page_num, page in enumerate(doc, start=1):
                    text = page.get_text() or ""
                    img = None
                    if len(text.strip()) < 30:
                        self.log(f"    -> Menjalankan OCR pada Halaman {page_num}...")
                        pix = page.get_pixmap(dpi=300)
                        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        text = pytesseract.image_to_string(img, lang="eng", config="--psm 6") or ""
                    pages_data.append({"page_num": page_num, "text": text, "img": img})
                doc.close()

                report_mode, pdf_full_upper = detect_pdf_context(pages_data)
                for pdata in pages_data:
                    pnum = pdata["page_num"]
                    parsed = parse_kew38e_receipt(
                        f"{pdf_file} [Hlm.{pnum}]",
                        pdata["text"],
                        pdata["img"],
                        report_mode,
                        pdf_full_upper,
                    )
                    pdata["img"] = None  # Bebaskan memori RAM serta-merta
                    if parsed:
                        records.append(parsed)
                    else:
                        self.log(f"    [INFO] Halaman {pnum} tiada No. Resit Kew. 38E (dilangkau).")

                self.root.after(0, lambda v=(idx / total_files) * 80: self.progress.configure(value=v))

            if not records:
                self.log("\n[INFO] Tiada resit rasmi iGFMAS (Kew. 38E) yang sah dikesan.")
                self.root.after(0, lambda: messagebox.showwarning("Tiada Resit Dikesan", "Tiada resit rasmi iGFMAS yang sah dijumpai dalam fail PDF tersebut."))
                return

            records.sort(key=lambda r: r["NO_RESIT"])
            self.log(f"\nMenyimpan {len(records)} resit ke dalam '{os.path.basename(excel_path)}' ({target_sheet})...")

            try:
                wb = load_workbook(excel_path)
            except PermissionError:
                self.log("\n[RALAT] Fail Excel sedang dibuka! Sila tutup Excel dan cuba lagi.")
                self.root.after(0, lambda: messagebox.showerror(
                    "Fail Excel Sedang Dibuka",
                    f"Fail '{os.path.basename(excel_path)}' sedang dibuka di Microsoft Excel.\n\nSila tutup fail Excel tersebut dahulu dan klik 'Mula Eksport' semula.",
                ))
                return

            if target_sheet not in wb.sheetnames:
                self.log(f"\n[RALAT] Helaian '{target_sheet}' tidak wujud dalam fail Excel.")
                self.root.after(0, lambda: messagebox.showerror("Helaian Tidak Wujud", f"Helaian '{target_sheet}' tidak dijumpai dalam fail Excel."))
                return

            ws = wb[target_sheet]
            next_row = 6
            last_bil = DEFAULT_START_BIL - 1
            while ws.cell(row=next_row, column=2).value is not None or ws.cell(row=next_row, column=3).value is not None:
                bil_val = ws.cell(row=next_row, column=1).value
                if isinstance(bil_val, (int, float)):
                    last_bil = int(bil_val)
                next_row += 1

            yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

            for idx, rec in enumerate(records):
                row_num = next_row + idx
                if ws[f"A{row_num}"].value is None:
                    ws[f"A{row_num}"] = last_bil + idx + 1

                ws[f"B{row_num}"] = rec["TARIKH"]
                ws[f"C{row_num}"] = rec["NO_RESIT"]
                ws[f"D{row_num}"] = rec["MODE_BAYARAN"]
                ws[f"E{row_num}"] = rec["NAMA_PEMBAYAR"]

                if rec["NO_KP"] is not None:
                    ws[f"F{row_num}"] = rec["NO_KP"]
                    ws[f"F{row_num}"].number_format = "0"
                else:
                    ws[f"F{row_num}"] = None

                ringkasan_kol = []
                for col_letter in KOD_COLUMNS:
                    val = rec["AMOUNTS_BY_COL"].get(col_letter, 0.0)
                    ws[f"{col_letter}{row_num}"] = val
                    ws[f"{col_letter}{row_num}"].number_format = "#,##0.00"
                    if val > 0:
                        ringkasan_kol.append(f"{col_letter}:{val:,.2f}")

                ws[f"O{row_num}"] = f"=SUM(G{row_num}:N{row_num})"
                ws[f"O{row_num}"].number_format = "#,##0.00"
                ws[f"P{row_num}"] = rec["CATATAN"] if rec["CATATAN"] else None

                if "SALAH KODING" in rec["CATATAN"]:
                    for col_idx in range(1, 17):
                        ws.cell(row=row_num, column=col_idx).fill = yellow_fill

                amaran = ""
                if rec["OFFICIAL_TOTAL"] > 0 and abs(rec["AMOUNT_TOTAL"] - rec["OFFICIAL_TOTAL"]) > 0.01:
                    amaran = f" [SEMAK: Jumlah Resit RM {rec['OFFICIAL_TOTAL']:,.2f}]"

                self.log(
                    f"  ✔ Baris {row_num} (BIL {ws[f'A{row_num}'].value}): {rec['NO_RESIT']} | "
                    f"{rec['MODE_BAYARAN']} | {rec['NAMA_PEMBAYAR']} | RM {rec['AMOUNT_TOTAL']:,.2f} "
                    f"[{' + '.join(ringkasan_kol)}]{amaran}"
                )

            wb.save(excel_path)
            self.root.after(0, lambda: self.progress.configure(value=100))
            self.log(f"\n[SELESAI] Semua {len(records)} resit berjaya dieksport!")
            self.root.after(0, lambda: messagebox.showinfo(
                "Eksport Berjaya",
                f"Sebanyak {len(records)} resit telah berjaya dieksport ke helaian '{target_sheet}'.\n\nAnda boleh klik 'Buka Fail Excel' untuk menyemak hasil.",
            ))

        except Exception as e:
            self.log(f"\n[RALAT SISTEM] {str(e)}")
            self.root.after(0, lambda: messagebox.showerror("Ralat", f"Ralat berlaku:\n{str(e)}"))
        finally:
            self.root.after(0, lambda: self.btn_mula.configure(state="normal"))


if __name__ == "__main__":
    root = tk.Tk()
    app = ResitKerajaanApp(root)
    root.mainloop()
