# -*- coding: utf-8 -*-
import calendar
import configparser
import hashlib
import io
import json
import os
import re
import shutil
import sys
import subprocess
import tempfile
import threading
import webbrowser
import tkinter as tk
from copy import copy
from datetime import datetime
from tkinter import filedialog, messagebox, scrolledtext, ttk
import pymupdf as fitz
import pytesseract
from PIL import Image, ImageFilter, ImageOps
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# --- TETAPAN ASAS ---
APP_VERSION = "3.0.0"
DEFAULT_WORK_DIR = r"C:\Ocr2Xlsr"
DEFAULT_START_BIL = 1
KOD_COLUMNS = ["G", "H", "I", "J", "K", "L", "M", "N"]

BULAN_MELAYU = [
    "JANUARI", "FEBRUARI", "MAC", "APRIL", "MEI", "JUN",
    "JULAI", "OGOS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DISEMBER"
]


def dapatkan_folder_appdata():
    base_appdata = os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))
    config_dir = os.path.join(base_appdata, "Ocr2Xlsr")
    os.makedirs(config_dir, exist_ok=True)
    return config_dir


APPDATA_DIR = dapatkan_folder_appdata()
CONFIG_FILE = os.path.join(APPDATA_DIR, "tetapan_resit.ini")
HISTORY_FILE = os.path.join(APPDATA_DIR, "rekod_fail_diproses.json")
LOG_DIR = os.path.join(APPDATA_DIR, "logs")
LAPORAN_DIR = os.path.join(APPDATA_DIR, "laporan_pdf")
OCR_CACHE_DIR = os.path.join(APPDATA_DIR, "ocr_cache")


def _kunci_cache_pdf(full_path, st):
    norm_p = os.path.normcase(os.path.abspath(full_path))
    digest = hashlib.sha256(f"{norm_p}|{st.st_size}|{int(st.st_mtime)}".encode("utf-8")).hexdigest()[:16]
    base_name = os.path.splitext(os.path.basename(full_path))[0]
    safe_base = re.sub(r"[^A-Za-z0-9_-]+", "_", base_name)[:40]
    return os.path.join(OCR_CACHE_DIR, f"{safe_base}_{digest}.json")


def muat_cache_pdf(full_path, st):
    cache_path = _kunci_cache_pdf(full_path, st)
    if not os.path.exists(cache_path):
        return None
    try:
        with open(cache_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if data.get("size") == st.st_size and abs(float(data.get("mtime", 0.0)) - float(st.st_mtime)) <= 1.0:
            pages = data.get("pages")
            if isinstance(pages, list) and pages:
                return pages
    except Exception:
        pass
    return None


def simpan_cache_pdf(full_path, st, pages_data):
    try:
        os.makedirs(OCR_CACHE_DIR, exist_ok=True)
        cache_path = _kunci_cache_pdf(full_path, st)
        payload = {
            "path": os.path.normcase(os.path.abspath(full_path)),
            "size": st.st_size,
            "mtime": st.st_mtime,
            "saved_at": datetime.now().isoformat(),
            "pages": [
                {
                    "page_num": p.get("page_num"),
                    "text": p.get("text") or "",
                }
                for p in pages_data
            ],
        }
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
    except Exception:
        pass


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
        try:
            config.read(CONFIG_FILE, encoding="utf-8-sig")
            saved_pdf = config.get("TETAPAN", "FOLDER_PDF", fallback="").strip()
            saved_excel = config.get("TETAPAN", "FOLDER_EXCEL", fallback="").strip()
            tesseract_saved = config.get("TETAPAN", "TESSERACT_PATH", fallback="").strip()

            if saved_pdf and os.path.exists(saved_pdf):
                folder_pdf = saved_pdf
            if saved_excel and os.path.exists(saved_excel):
                folder_excel = saved_excel
        except configparser.Error:
            pass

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


def muat_rekod_fail():
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def simpan_rekod_fail(rekod):
    try:
        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump(rekod, f, indent=2)
    except Exception:
        pass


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


def parse_amaun_str(s):
    s = s.strip()
    if re.match(r"^\d{1,3}(?:,\d{3})+,\d{2}$", s):
        s = s[:-3].replace(",", "") + "." + s[-2:]
    else:
        s = s.replace(",", "")
    return float(s)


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


def kesan_no_resit(upper_text, tahun_lalai="2026"):
    """Kesan No. Resit Kew. 38E walaupun ada ralat huruf/ruang OCR (menyokong tahun 2000 ke atas)."""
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

    for m in re.finditer(r"([0-9OQDIL|!\[\]ZSGB]{8,13})\s*[RKP]\s*([0-9OQDIL|!\[\]ZSGB]{6})", upper_text):
        kd = normalize_ocr_digits(m.group(1))
        rd = normalize_ocr_digits(m.group(2))
        if "62300901" in kd and len(rd) == 6 and rd.isdigit():
            yr = kd[:4] if len(kd) >= 12 and kd[:2] == "20" else str(tahun_lalai)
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
    s = re.split(
        r"\b(?:KERAJAAN\s+MALAYSIA|RESIT\s+RASMI|\(?KEW\.?\s*38|NO\.?\s*RESIT|TARIKH|MUKA\s+SURAT)\b",
        raw_nama.upper(),
    )[0]
    s = re.sub(r"^[^A-Z]+", "", s).strip()
    s = re.sub(r"\bBINT[I1!\]|L]+\b", "BINTI", s)
    s = re.sub(r"[^A-Z0-9@/'\-\s.]", "", s)
    s = re.sub(r"\bBINT(?=\s)", "BINTI", s)
    s = re.sub(r"^SIT(?=\s+[A-Z])", "SITI", s)
    s = " ".join(s.split()).rstrip(" .,-/")

    if "BANK ISLAM" in s:
        return "BANK ISLAM"
    if "CIMB BANK" in s:
        return "CIMB BANK BERHAD"
    if "POS MALAYSIA" in s:
        return "POS MALAYSIA BERHAD"
    return s


def ekstrak_nama_dan_pelanggan(upper_text):
    nama_pembayar = ""
    raw_pelanggan = ""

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


def ekstrak_tarikh_transaksi_terlibat(teks_atas, tahun_sasaran=None, tarikh_resit_dikecualikan=None):
    """
    Kesan tarikh transaksi sah (dd/mm/yyyy atau dd.mm.yyyy) pada memo/jadual/dokumen sokongan.
    Mengesahkan kalendar sebenar (datetime), menapis tahun ralat OCR (cth. 2006, 2008, 2028, 2086),
    dan mengasingkan TARIKH RESIT supaya tidak bercampur dengan TARIKH TRANSAKSI TERLIBAT.
    """
    if not teks_atas:
        return []
    ditemui = []
    kecuali_set = set(tarikh_resit_dikecualikan or [])
    thn_int = int(str(tahun_sasaran).strip()) if (tahun_sasaran and str(tahun_sasaran).strip().isdigit()) else None

    for m in re.finditer(r"\b(\d{2})[./-](\d{2})[./-](\d{4})\b", teks_atas.upper()):
        dd_s, mm_s, yy_s = m.group(1), m.group(2), m.group(3)
        try:
            dd, mm, yy = int(dd_s), int(mm_s), int(yy_s)
            datetime(yy, mm, dd)
        except ValueError:
            continue

        if thn_int is not None:
            # Benarkan tahun sasaran atau akhir tahun sebelumnya (Nov/Dis -> resit awal tahun baharu)
            if not (yy == thn_int or (yy == thn_int - 1 and mm in (11, 12))):
                continue
        elif not (2000 <= yy <= 2099):
            continue

        t_norm = f"{dd:02d}.{mm:02d}.{yy:04d}"
        if t_norm in kecuali_set:
            continue
        if t_norm not in ditemui:
            ditemui.append(t_norm)

    ditemui.sort(key=lambda d_str: tuple(reversed(d_str.split("."))))
    return ditemui


def klasifikasi_halaman_pdf(upper_text):
    """
    Prinsip Asas Enjin 2.5 (Final): Mengklasifikasikan peranan setiap halaman PDF sebelum ekstraksi:
    - 'RESIT_KEW38E' : Halaman Resit Rasmi Kew. 38E (sumber baris masterlist)
    - 'JADUAL_PECAHAN' : Laporan/Jadual Pecahan Terimaan Pindahan Kredit (sumber saluran & N/A)
    - 'DOKUMEN_SOKONGAN' : Borang Serahan, Emel, Senarai Subsidiari eBankers, atau Penyata Akaun Bank
    """
    ada_no_resit = kesan_no_resit(upper_text) is not None
    ada_kepala_resit = (
        ("KERAJAAN MALAYSIA" in upper_text and "RESIT RASMI" in upper_text)
        or ("KEW. 38E" in upper_text)
        or ("PERIHAL TERIMAAN" in upper_text and "KOD AKAUN" in upper_text)
    )
    if ada_no_resit and ada_kepala_resit:
        return "RESIT_KEW38E"

    adalah_subsidiari_atau_penyata = (
        "ACCOUNT STATEMENT" in upper_text
        or "PAYMENT VIA INTERNET AND MOBILE BANKING" in upper_text
        or ("MODE BAYARAN" in upper_text and "NO.KP" in upper_text.replace(" ", ""))
    )
    if adalah_subsidiari_atau_penyata:
        return "DOKUMEN_SOKONGAN"

    ada_jadual_pecahan = (
        "PECAHAN TERIMAAN PINDAHAN KREDIT" in upper_text
        or "TERIMAAN PINDAHAN KREDIT" in upper_text
        or "PINDAHAN KREDIT" in upper_text
        or "KATEGORI PEMBAYAR MENGIKUT JENIS PINDAHAN KREDIT" in upper_text
        or (
            "TPP" in upper_text
            and ("GANTI" in upper_text or "RUGI" in upper_text or "LAPUK" in upper_text or "PROFIT" in upper_text)
            and ("1836" in upper_text or "1858" in upper_text or "BANK ISLAM" in upper_text or "CIMB" in upper_text)
        )
    )
    if ada_jadual_pecahan:
        return "JADUAL_PECAHAN"

    if ada_no_resit:
        return "RESIT_KEW38E"

    return "DOKUMEN_SOKONGAN"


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


def _ocr_jadual_bersih_bintik(page_img, box_rel=(0.0, 0.45, 1.0, 0.98), psm=6):
    """Pra-pemprosesan khas (median denoise + autocontrast + binarize) untuk jadual emel berbintik (halftone)."""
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
    denoised = upscaled.filter(ImageFilter.MedianFilter(size=3))
    contrasted = ImageOps.autocontrast(denoised, cutoff=2)
    bw = contrasted.point(lambda p: 255 if p > 155 else 0)
    return pytesseract.image_to_string(bw, lang="eng", config=f"--psm {psm}") or ""


def _semak_baris_na_dan_status(teks):
    """
    Fungsi Logikal Baris 'N/A':
    Menyemak sama ada halaman mengandungi baris/label 'N/A' serta menilai sama ada angkanya:
      1) Berjaya dibaca dengan jelas (nilai_dikesan > 0), ATAU
      2) Jelas tiada nilai / sengkang ('-' / '0.00') tanpa serpihan nombor kabur (adalah_sifar_jelas = True), ATAU
      3) Ada petunjuk 'N/A' tetapi angkanya gagal dibaca / kabur / meragukan (perlu_semak_manual = True).
    """
    baris_senarai = [" ".join(b.split()) for b in teks.splitlines() if b.strip()]
    nilai_dikesan = []
    ada_label_na = False
    petikan_senarai = []

    # Padankan label #N/A, #NA, N/A termasuk variasi OCR lazim pada jadual berbintik (#N/A, #NA, #NJA, N/A, N / A, NIA, N|A, N\A, N1A)
    corak_na = r"(?:(?<![A-Z0-9])#\s*N\s*(?:[/|\\]\s*(?:J\s*)?|J\s*)?A(?![A-Z0-9])|(?<![A-Z0-9])N\s*(?:[/|\\]|I(?=A\b)|1(?=A\b))\s*A(?![A-Z0-9]))"

    for i, b_bersih in enumerate(baris_senarai):
        if re.search(corak_na, b_bersih):
            ada_label_na = True
            petikan_senarai.append(b_bersih)
            b_tanpa_tarikh = re.sub(r"\b\d{2}[./-]\d{2}[./-]\d{4}\b", " ", b_bersih)
            angka_baris = [
                parse_amaun_str(a)
                for a in re.findall(r"(?<![A-Z0-9])([0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2})(?![A-Z0-9])", b_tanpa_tarikh)
                if parse_amaun_str(a) > 0
            ]
            if angka_baris:
                nilai_dikesan.extend(angka_baris)
                continue

            for j in range(i + 1, min(i + 4, len(baris_senarai))):
                b_next = baris_senarai[j]
                if re.search(r"\b(JUMLAH|TPP|GANTI|RUGI|ETB|HUTANG|LAPUK|TERPULIH|PROFIT|PAID|TARIKH|ACC|NO\.)\b", b_next):
                    break
                petikan_senarai.append(b_next)
                b_next_bersih = re.sub(r"\b\d{2}[./-]\d{2}[./-]\d{4}\b", " ", b_next)
                angka_next = [
                    parse_amaun_str(a)
                    for a in re.findall(r"(?<![A-Z0-9])([0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2})(?![A-Z0-9])", b_next_bersih)
                    if parse_amaun_str(a) > 0
                ]
                if angka_next:
                    nilai_dikesan.extend(angka_next)
                    break

    petikan_gabung = " | ".join(petikan_senarai)
    adalah_sifar_jelas = False
    if ada_label_na and not nilai_dikesan:
        selepas_label = re.sub(corak_na, " ", petikan_gabung).strip()
        # Sifar jelas hanya jika selepas 'N/A' terdapat tanda '-' atau '0.00' yang bersih tanpa sebarang digit 1-9 atau aksara kabur OCR
        ada_digit_bukan_sifar = bool(re.search(r"[1-9]", selepas_label))
        hanya_sengkang_atau_sifar = (
            bool(selepas_label)
            and bool(re.fullmatch(r"[\s\-—–_:;|.,0]+", selepas_label))
            and bool(re.search(r"[\-—–0]", selepas_label))
        )
        if hanya_sengkang_atau_sifar and not ada_digit_bukan_sifar:
            adalah_sifar_jelas = True

    return nilai_dikesan, ada_label_na, adalah_sifar_jelas, petikan_gabung


def _ekstrak_nilai_na_pada_teks(teks):
    """Fungsi keserasian: pulangkan senarai nilai N/A positif yang jelas sahaja."""
    nilai_dikesan, _, _, _ = _semak_baris_na_dan_status(teks)
    return nilai_dikesan


def ekstrak_peta_na_pecahan_kredit(pages_data, log_fn=None, nama_fail_pdf=""):
    """
    Enjin 2.6.0 (Logikal Pengesanan N/A + Fallback Notifikasi Key-In Manual):
    - Jika angka N/A positif berjaya dibaca dengan jelas & kolumnya sepadan tepat dengan saluran aktif -> laras automatik.
    - LOGIKAL FUNCTION FALLBACK: Jika terdapat baris 'N/A' (atau jadual pecahan berbintik/kabur sehingga baris N/A
      atau angkanya gagal dibaca dengan pasti / bilangan angka tidak sepadan dengan bilangan kolum saluran),
      sistem TIDAK meneka atau mengabaikan secara senyap. Sebaliknya sistem menjana rekod 'manual_na_alerts'
      supaya notifikasi dipaparkan terus pada MENU UTAMA, LOG, dan RINGKASAN AKHIR untuk semakan & key-in manual di Excel.
    """
    peta_na = {}
    manual_na_alerts = []

    for pdata in pages_data:
        pnum = pdata.get("page_num", "?")
        teks = (pdata.get("text") or "").upper()
        page_img = pdata.get("img")

        jenis_hal = klasifikasi_halaman_pdf(teks)
        if jenis_hal != "JADUAL_PECAHAN" and page_img is not None:
            teks_alt = (pytesseract.image_to_string(page_img, lang="eng", config="--psm 3") or "").upper()
            if klasifikasi_halaman_pdf(teks_alt) == "JADUAL_PECAHAN":
                teks = teks + "\n" + teks_alt
                jenis_hal = "JADUAL_PECAHAN"

        # Semak juga jika halaman sokongan (bukan penyata/subsidiari individu) mempunyai label #N/A atau N/A berhampiran kata kunci jadual bank
        if jenis_hal != "JADUAL_PECAHAN":
            adalah_senarai_subsidiari = (
                "ACCOUNT STATEMENT" in teks
                or "PAYMENT VIA INTERNET AND MOBILE BANKING" in teks
                or ("MODE BAYARAN" in teks and "NO.KP" in teks.replace(" ", ""))
                or (kesan_no_resit(teks) is not None and "RESIT RASMI" in teks)
            )
            if adalah_senarai_subsidiari:
                continue
            _, ada_lbl_sok, sifar_sok, petik_sok = _semak_baris_na_dan_status(teks)
            ada_konteks_bank = any(k in teks for k in ("1836", "1858", "BANK ISLAM", "TPP", "PINDAHAN", "LAPUK", "PROFIT"))
            if ada_lbl_sok and ada_konteks_bank and not sifar_sok:
                manual_na_alerts.append({
                    "pdf": nama_fail_pdf,
                    "page": pnum,
                    "saluran": ["BIMB836", "BIMB858"],
                    "sebab": (
                        f"Dikesan label 'N/A' pada Hlm.{pnum} ({nama_fail_pdf}), tetapi jadual kabur / angka tidak dapat dibaca. "
                        f"Sila semak dokumen asal & key-in manual nilai N/A di Excel (Lajur N & pelarasan Lajur G TPP)."
                    ),
                    "petikan": petik_sok or "-",
                })
            continue

        ada_1836 = bool(re.search(r"183[685]", teks)) or ("836" in teks and "BANK ISLAM" in teks)
        ada_1858 = bool(re.search(r"[12]858", teks)) or ("858" in teks and "BANK ISLAM" in teks)
        ada_bimb = (
            ("BANK ISLAM" in teks)
            or ("PECAHAN TERIMAAN PINDAHAN KREDIT" in teks)
            or ("TERIMAAN PINDAHAN KREDIT" in teks)
            or ("PINDAHAN KREDIT" in teks)
            or ("KATEGORI PEMBAYAR MENGIKUT JENIS PINDAHAN KREDIT" in teks)
        )

        if not (ada_1836 or ada_1858 or ada_bimb):
            if log_fn:
                log_fn(
                    f"    [DIAGNOSTIK JADUAL PECAHAN Hlm.{pnum}] Bukan jadual BIMB 1836/1858 (dilangkau).",
                    "info_na",
                )
            continue

        nilai_na_halaman, ada_label_na, adalah_sifar_jelas, petikan_na = _semak_baris_na_dan_status(teks)
        if not nilai_na_halaman and page_img is not None:
            zon_bawah = ocr_zon_khas(page_img, (0.0, 0.50, 1.0, 0.98), psm=6).upper()
            zon_denoise = _ocr_jadual_bersih_bintik(page_img, (0.0, 0.45, 1.0, 0.98), psm=6).upper()
            gabung_bawah = "\n".join(x for x in (zon_bawah, zon_denoise) if x)
            if gabung_bawah:
                teks_gabung = teks + "\n" + gabung_bawah
                n2, lbl2, sif2, pet2 = _semak_baris_na_dan_status(teks_gabung)
                if n2:
                    nilai_na_halaman = n2
                if lbl2:
                    ada_label_na = True
                    petikan_na = pet2
                    adalah_sifar_jelas = sif2

        saluran_aktif = []
        if ada_1836:
            saluran_aktif.append("BIMB836")
        if ada_1858:
            saluran_aktif.append("BIMB858")
        if not saluran_aktif and ada_bimb:
            saluran_aktif = ["BIMB836", "BIMB858"]

        nilai_valid = [v for v in nilai_na_halaman if v > 0.0]

        # Semak sama ada jadual imbasan berbintik/kabur menyebabkan baris bawah (N/A) gagal dibaca oleh OCR
        kata_kunci_jadual = sum(1 for kw in ("JUMLAH", "TPP", "GANTI", "ETB", "LAPUK", "PROFIT") if kw in teks)
        jadual_kabur_tanpa_label_na = (not ada_label_na) and (kata_kunci_jadual < 5)

        if log_fn:
            log_fn(
                f"    [DIAGNOSTIK JADUAL PECAHAN Hlm.{pnum}] Saluran={saluran_aktif} | "
                f"Label N/A={'ADA' if ada_label_na else 'KABUR/TIADA'} | Nilai N/A terbaca={nilai_valid}",
                "info_na",
            )

        # KES A: Nilai N/A positif berjaya dibaca dengan jelas & sepadan dengan kolum saluran aktif
        if nilai_valid and len(saluran_aktif) == len(nilai_valid):
            for sal, val in zip(saluran_aktif, nilai_valid):
                peta_na[sal] = max(peta_na.get(sal, 0.0), round(val, 2))
            continue

        # KES B: Angka N/A positif terbaca tetapi bilangan angka != bilangan saluran aktif (risiko salah kolum jika diteka)
        if nilai_valid and len(saluran_aktif) != len(nilai_valid):
            sebab = (
                f"Nilai N/A {nilai_valid} dikesan pada Hlm.{pnum} ({nama_fail_pdf}), namun terdapat {len(saluran_aktif)} "
                f"saluran ({', '.join(saluran_aktif)}) — sukar dipadankan ke kolum tepat secara automatik. "
                f"Sila semak jadual asal & key-in manual di Excel."
            )
            manual_na_alerts.append({
                "pdf": nama_fail_pdf,
                "page": pnum,
                "saluran": saluran_aktif,
                "sebab": sebab,
                "petikan": petikan_na or "-",
            })
            if log_fn:
                log_fn(f"    [PERLU KEY-IN MANUAL N/A] {sebab}", "amaran_kuning")
            continue

        # KES C: Label 'N/A' wujud tetapi tiada angka dapat dibaca (dan bukan sengkang '-' sifar yang bersih),
        # ATAU jadual pecahan kabur/berbintik sehingga baris 'N/A' tidak dapat dibaca langsung oleh OCR.
        if (ada_label_na and not adalah_sifar_jelas) or jadual_kabur_tanpa_label_na:
            if ada_label_na:
                sebab = (
                    f"Baris 'N/A' dikesan pada Jadual Pecahan Hlm.{pnum} ({nama_fail_pdf}) bagi saluran {', '.join(saluran_aktif)}, "
                    f"tetapi ANGKA GAGAL DIBACA oleh OCR. Sila semak dokumen PDF & key-in manual nilai N/A di Excel (Lajur N & pelarasan Lajur G TPP)."
                )
            else:
                sebab = (
                    f"Jadual Pecahan Hlm.{pnum} ({nama_fail_pdf}) bagi saluran {', '.join(saluran_aktif)} kabur/berbintik — "
                    f"baris 'N/A' tidak dapat disahkan oleh OCR. Sila semak jadual PDF & key-in manual di Excel sekiranya terdapat nilai N/A."
                )
            manual_na_alerts.append({
                "pdf": nama_fail_pdf,
                "page": pnum,
                "saluran": saluran_aktif,
                "sebab": sebab,
                "petikan": petikan_na or "(Cetakan jadual berbintik / kabur)",
            })
            if log_fn:
                log_fn(f"    [PERLU KEY-IN MANUAL N/A] {sebab}", "amaran_kuning")

    return peta_na, manual_na_alerts


def imbangkan_na_ke_lajur_n(rec, nilai_na):
    """
    Enjin 2.5 (Final): Menulis nilai N/A ke lajur 'N' (N/A (KOD A0452103)) dan
    mengurangkan amaun yang sama daripada lajur 'G' (TPP (KOD A0452103)) supaya
    jumlah di lajur 'O' (=SUM(G:N)) serta amaun terkumpul kekal seimbang.
    """
    na_bersih = round(max(0.0, float(nilai_na or 0.0)), 2)
    if na_bersih <= 0.0:
        return rec

    kol_map = rec["AMOUNTS_BY_COL"]
    tpp_semasa = round(float(kol_map.get("G", 0.0)), 2)
    potongan_tpp = min(tpp_semasa, na_bersih)
    baki_tidak_seimbang = round(na_bersih - potongan_tpp, 2)

    kol_map["G"] = round(tpp_semasa - potongan_tpp, 2)
    kol_map["N"] = round(float(kol_map.get("N", 0.0)) + potongan_tpp, 2)
    rec["AMOUNT_TOTAL"] = round(sum(kol_map.values()), 2)
    rec["NA_APPLIED"] = round(float(rec.get("NA_APPLIED", 0.0)) + potongan_tpp, 2)
    rec["NA_UNBALANCED"] = round(float(rec.get("NA_UNBALANCED", 0.0)) + baki_tidak_seimbang, 2)

    return rec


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
        or re.search(r"KPTMAL|62300901C|CIMB\s*/\s*6000|CIBBMYKL", upper_text)
    ):
        return "CIMB"
    if (
        re.search(r"\bBIMB\s*/\s*6000|BIMBMYKL", upper_text)
        or "BANK ISLAM" in nama_pembayar
    ):
        return report_mode if report_mode.startswith("BIMB") else "BIMB836"
    if re.search(r"KIRIMAN\s+WANG|WANG\s+POS", upper_text):
        return "KIRIMAN WANG"
    if re.search(r"CARA\s+BAYARAN.*CEK|\bCEK\s+TEMPATAN\b", upper_text, re.DOTALL):
        return "CEK TEMPATAN"
    if re.search(r"CARA\s+BAYARAN.*TUNAI", upper_text, re.DOTALL):
        return "TUNAI"
    if re.search(r"ELECTRONIC\s+FUND|\bEFT\b|PINDAHAN\s+KREDIT", upper_text):
        return report_mode if report_mode else "BIMB836"
    return report_mode


def parse_kew38e_receipt(source_label, page_text, page_img, report_mode, pdf_full_upper, file_mtime=0.0, tahun_lalai="2026"):
    upper_text = page_text.upper()

    # Dokumen sokongan / jadual pecahan bukan resit Kew. 38E individu
    if klasifikasi_halaman_pdf(upper_text) == "JADUAL_PECAHAN":
        return None

    no_resit = kesan_no_resit(upper_text, tahun_lalai=tahun_lalai)
    if not no_resit and page_img is not None:
        teks_header_kanan = ocr_zon_khas(page_img, (0.52, 0.02, 0.98, 0.15), psm=6).upper()
        no_resit = kesan_no_resit(teks_header_kanan, tahun_lalai=tahun_lalai)
        if not no_resit:
            teks_psm3 = (pytesseract.image_to_string(page_img, lang="eng", config="--psm 3") or "").upper()
            no_resit = kesan_no_resit(teks_psm3, tahun_lalai=tahun_lalai)
            if no_resit:
                upper_text = upper_text + "\n" + teks_psm3

    if not no_resit:
        return None

    tarikh = ""
    tarikh_match = re.search(r"(?<![A-Z])TAR[I1|L]KH\s*[|:\-]?\s*(\d{2}[./-]\d{2}[./-]\d{4})", upper_text)
    if tarikh_match:
        tarikh = re.sub(r"[/-]", ".", tarikh_match.group(1))
    else:
        if page_img is not None:
            teks_hdr = ocr_zon_khas(page_img, (0.52, 0.02, 0.98, 0.15), psm=6).upper()
            tm2 = re.search(r"(\d{2}[./-]\d{2}[./-]\d{4})", teks_hdr)
            if tm2:
                tarikh = re.sub(r"[/-]", ".", tm2.group(1))
        if not tarikh:
            ts_match = re.search(r"\((\d{2}[./-]\d{2}[./-]\d{4})\)\s*\(\d{1,2}:\d{2}", upper_text)
            if ts_match:
                tarikh = re.sub(r"[/-]", ".", ts_match.group(1))

    nama_pembayar, raw_pelanggan = ekstrak_nama_dan_pelanggan(upper_text)
    if (not nama_pembayar or not raw_pelanggan) and page_img is not None:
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

    no_kp = None
    adalah_bank_agensi = any(
        b in nama_pembayar or b in raw_pelanggan for b in ("POS MALAYSIA", "POS/", "BANK ISLAM", "BIMB/", "CIMB")
    )
    if not adalah_bank_agensi:
        ic_match = re.search(r"(?<!\d)(\d{11,13})(?=\s*/|\b)", raw_pelanggan)
        if not ic_match:
            ic_match = re.search(r"KP[TM]\.?\s*\([A-Z]+\)\s*(\d{11,13})", upper_text)
        if ic_match:
            raw_kp = ic_match.group(1).strip()
            # Kekalkan rentetan jika bermula '0' (cth. kelahiran 2000-2009: 020627...) supaya sifar hadapan tidak hilang
            no_kp = raw_kp if raw_kp.startswith("0") else int(raw_kp)

    mode_bayaran = kesan_mode_bayaran_resit(upper_text, raw_pelanggan, nama_pembayar, report_mode)

    sebelum_jumlah = re.split(r"JUMLAH\s+(?:SEBELUM|SELEPAS)\s+CUKAI|CUKAI\s*\(0", upper_text)[0]
    if "AMAUN" in sebelum_jumlah:
        parts_amaun = re.split(r"AMAUN\s*\(?RM\)?", sebelum_jumlah, maxsplit=1)
        zon_jadual = parts_amaun[1] if len(parts_amaun) > 1 else sebelum_jumlah
    else:
        zon_jadual = sebelum_jumlah

    senarai_kol = ekstrak_senarai_kod(zon_jadual)
    if not senarai_kol and page_img is not None:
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
            amounts_by_col[kol] += val
    elif senarai_kol and (senarai_amaun or jumlah_rasmi > 0):
        if len(senarai_kol) == 1:
            amounts_by_col[senarai_kol[0]] = jumlah_rasmi if jumlah_rasmi > 0 else senarai_amaun[0]
        else:
            for kol, val in zip(senarai_kol, senarai_amaun):
                amounts_by_col[kol] += val
    else:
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

    memo_ada_gr = bool(re.search(r"\bGR\b|H0176103", upper_text))
    catatan = ""
    if (no_kp is not None and amounts_by_col["I"] > 0) or "SALAH KOD" in upper_text:
        if memo_ada_gr:
            catatan = "ALERT: SALAH KODING - MEMO RESIT MENUNJUKKAN GR (H0176103) TERSILAP MASUK BAWAH ETB (0181101)"
        else:
            catatan = "ALERT: SALAH KODING (SISTEM IGFMAS SECARA AUTOMATIK LETAK DI BAWAH ETB)"
    elif amounts_by_col.get("K", 0.0) > 0 or amounts_by_col.get("L", 0.0) > 0 or "PEMULANGAN BALIK" in upper_text or "PEMULANGAN BAKI" in upper_text or "PULANGAN BALIK" in upper_text:
        # Ekstrak perihal / butiran pemulangan balik sebenar (tanpa kod teknikal EFT / SWIFT / amaun jadual)
        butiran_pem = ""
        for pat_p in (
            r"((?:PEMULANGAN|PULANGAN)\s+(?:AMAUN|BAKI|SEMULA)[^\n\r]+)",
            r"(LEBIHAN\s+(?:BAYARAN|ELAUN|BIASISWA|ESH|EBU|EAP)[^\n\r]+)",
            r"((?:PEMULANGAN|PULANGAN)\s+BALIK\s+(?!ELECTRONIC\s+FUND|TAHUN\s+SEMASA)[^\n\r]+)",
            r"(REFUND\s+[^\n\r]+)",
        ):
            m_p = re.search(pat_p, upper_text)
            if m_p:
                cand_p = re.sub(r"\s+", " ", m_p.group(1)).strip(" -|:\t")
                # Buang ekor teknikal SWIFT/kod akaun/amaun jadual Kew.38E (cth: ELECTRONIC FUND BIMBMYKL B0441101 1,400.00)
                cand_p = re.sub(
                    r"\b(?:ELECTRONIC\s+FUND(?:\s+TRANSFER)?|BIMBMYKL|CIBBMYKL|[ABH]0\d{6}|0441\d{3}|0181101)\b.*$",
                    "",
                    cand_p,
                ).strip(" -|:\t,.")
                cand_p = re.sub(r"\b[0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2}\s*$", "", cand_p).strip(" -|:\t,.")
                if len(cand_p) > 5 and not cand_p.startswith("KOD ") and cand_p not in ("PEMULANGAN BALIK", "PULANGAN BALIK"):
                    butiran_pem = cand_p[:95]
                    break

        if amounts_by_col.get("K", 0.0) > 0 and amounts_by_col.get("L", 0.0) > 0:
            label_kl = "PULANGAN BALIK TAHUN SEMASA - DALAM NEGARA (KOD B0441101) & LUAR NEGARA (KOD B0441201)"
        elif amounts_by_col.get("K", 0.0) > 0 or "B0441101" in upper_text or "DALAM NEGARA" in upper_text:
            label_kl = "PULANGAN BALIK TAHUN SEMASA - DALAM NEGARA (KOD B0441101)"
        elif amounts_by_col.get("L", 0.0) > 0 or any(k in upper_text for k in ("B0441201", "B0441102", "B0441299", "LUAR NEGARA")):
            label_kl = "PULANGAN BALIK TAHUN SEMASA - LUAR NEGARA (KOD B0441201)"
        else:
            label_kl = "PEMULANGAN BALIK"

        if butiran_pem and butiran_pem.upper() not in label_kl.upper():
            catatan = f"{label_kl} | {butiran_pem}"
        else:
            catatan = label_kl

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
        "FILE_MTIME": file_mtime,
        "NA_APPLIED": 0.0,
        "NA_UNBALANCED": 0.0,
        "NA_UNCERTAIN_TPP_RED": False,
    }


def bina_ringkasan_3_blok(tarikh_resit_utama, tarikh_trx_senarai, medium_senarai):
    """Susun struktur pemprosesan mengikut 3 blok utama dengan TARIKH RESIT sebagai ID utama."""
    trx_str = ", ".join(tarikh_trx_senarai) if tarikh_trx_senarai else "-"
    med_str = ", ".join(medium_senarai) if medium_senarai else "-"
    return (
        f"[1. TARIKH RESIT (UTAMA): {tarikh_resit_utama}] "
        f"| [2. TARIKH TRANSAKSI TERLIBAT: {trx_str}] "
        f"| [3. MEDIUM PEMBAYARAN: {med_str}]"
    )


def bina_jadual_ringkasan_teks(
    tarikh_sasaran_str,
    target_sheet,
    tarikh_trx_senarai,
    records_list,
    bil_ditambah,
    bil_dikemaskini,
    jumlah_na_dilaras,
    tpp_terkumpul_akhir,
    medium_senarai=None,
    amaran_na_manual=None,
):
    """Bina jadual ringkasan kemas kini mengikut 3 blok + pecahan lengkap G..N & status notifikasi manual N/A."""
    import textwrap
    trx_raw = ", ".join(tarikh_trx_senarai) if tarikh_trx_senarai else "-"
    trx_wrapped = textwrap.wrap(trx_raw, width=62) or ["-"]

    med_list = medium_senarai if medium_senarai else sorted(
        {str(r.get("MODE_BAYARAN") or "").strip() for r in records_list if str(r.get("MODE_BAYARAN") or "").strip()}
    )
    med_raw = ", ".join(med_list) if med_list else "-"

    jum_amaun = round(sum(float(r.get("AMOUNT_TOTAL", 0.0)) for r in records_list), 2)
    jum_g = round(sum(float(r.get("AMOUNTS_BY_COL", {}).get("G", 0.0)) for r in records_list), 2)
    jum_h = round(sum(float(r.get("AMOUNTS_BY_COL", {}).get("H", 0.0)) for r in records_list), 2)
    jum_i = round(sum(float(r.get("AMOUNTS_BY_COL", {}).get("I", 0.0)) for r in records_list), 2)
    jum_j = round(sum(float(r.get("AMOUNTS_BY_COL", {}).get("J", 0.0)) for r in records_list), 2)
    jum_klm = round(
        sum(
            float(r.get("AMOUNTS_BY_COL", {}).get(c, 0.0))
            for r in records_list
            for c in ("K", "L", "M")
        ),
        2,
    )

    bil_resit_tpp_merah = sum(
        1 for r in records_list
        if r.get("NA_UNCERTAIN_TPP_RED") and float(r.get("AMOUNTS_BY_COL", {}).get("G", 0.0) or 0.0) > 0.0
    )
    if round(float(jumlah_na_dilaras or 0.0), 2) > 0.0 and not amaran_na_manual:
        na_status_str = f"RM {jumlah_na_dilaras:,.2f} (DILARAS AUTO)"
    elif amaran_na_manual or bil_resit_tpp_merah > 0:
        na_status_str = f"TPP MERAH - ADJUST MANUAL ({max(1, bil_resit_tpp_merah)} RESIT)"
    else:
        na_status_str = "TIADA (RM 0.00)"

    lines = [
        "+-----------------------------------+------------------------------------------------------------------+",
        "| BLOK / PERKARA                    | BUTIRAN / NILAI                                                  |",
        "+-----------------------------------+------------------------------------------------------------------+",
        f"| 1. TARIKH RESIT (UTAMA / ID)      | {tarikh_sasaran_str:<64} |",
        f"| HELAIAN MASTER LIST               | {target_sheet:<64} |",
    ]
    for idx_w, w_line in enumerate(trx_wrapped):
        lbl = "2. TARIKH TRANSAKSI TERLIBAT" if idx_w == 0 else ""
        lines.append(f"| {lbl:<33} | {w_line:<64} |")

    lines.extend([
        f"| 3. MEDIUM PEMBAYARAN              | {med_raw[:64]:<64} |",
        f"| REKOD BAHARU / KEMAS KINI         | {str(bil_ditambah) + ' baharu, ' + str(bil_dikemaskini) + ' dikemas kini':<64} |",
        f"| JUMLAH G (TPP) / STATUS N/A       | {'RM ' + format(jum_g, ',.2f') + ' / ' + na_status_str:<64} |",
        f"| JUMLAH H (GR) / I (ETB)           | {'RM ' + format(jum_h, ',.2f') + ' / RM ' + format(jum_i, ',.2f'):<64} |",
        f"| JUMLAH J (HL) / K-M (LAIN-LAIN)   | {'RM ' + format(jum_j, ',.2f') + ' / RM ' + format(jum_klm, ',.2f'):<64} |",
        f"| N/A DILARAS / TPP TERKUMPUL       | {na_status_str + ' / RM ' + format(tpp_terkumpul_akhir, ',.2f'):<64} |",
        f"| JUMLAH AMAUN RESIT DIPROSES       | {'RM ' + format(jum_amaun, ',.2f'):<64} |",
        "+-----------------------------------+------------------------------------------------------------------+",
    ])
    return "\n".join(lines)


def _semak_no_kp_bukan_12_digit(no_kp):
    """Kembalikan rentetan digit jika No. KP (tanpa '-') bukan 12 digit, selain itu None."""
    if no_kp is None:
        return None
    s_kp = str(no_kp).strip()
    if "-" in s_kp:
        return None
    digits_only = re.sub(r"\D", "", s_kp)
    if digits_only and len(digits_only) != 12:
        return digits_only
    return None


class ResitKerajaanApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Sistem Automasi Resit Kerajaan (iGFMAS -> Excel) v{APP_VERSION}")
        self.root.geometry("865x835")
        self.root.resizable(False, False)

        pink_bg = "#FFF0F5"
        pink_panel = "#FFE4EC"
        pink_accent = "#F8BBD0"
        pink_btn = "#FCE4EC"
        pink_text = "#6A1B4D"

        self.root.configure(bg=pink_bg)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TFrame", background=pink_bg)
        style.configure("TLabelframe", background=pink_bg, bordercolor="#F48FB1")
        style.configure("TLabelframe.Label", background=pink_bg, foreground=pink_text, font=("Segoe UI", 9, "bold"))
        style.configure("TLabel", background=pink_bg, foreground="#3B1329")
        style.configure("Header.TLabel", font=("Segoe UI", 14, "bold"), foreground=pink_text, background=pink_bg)
        style.configure("SubHeader.TLabel", font=("Segoe UI", 9), foreground="#7A3E5E", background=pink_bg)
        style.configure("Bold.TLabel", font=("Segoe UI", 10, "bold"), foreground="#4A1533", background=pink_bg)
        style.configure("TButton", font=("Segoe UI", 9), background=pink_btn, foreground="#4A1533", bordercolor="#F48FB1")
        style.map("TButton", background=[("active", pink_accent)])
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=8, background="#F48FB1", foreground="#3A0B24")
        style.map("Primary.TButton", background=[("active", "#EC407A"), ("disabled", "#F8BBD0")])
        style.configure("Save.TButton", font=("Segoe UI", 9, "bold"), padding=5, background="#F8BBD0", foreground="#3A0B24")
        style.map("Save.TButton", background=[("active", "#F48FB1")])
        style.configure("Pink.Horizontal.TProgressbar", troughcolor=pink_panel, background="#EC407A", bordercolor="#F48FB1")
        style.configure("FooterTitle.TLabel", font=("Segoe UI", 8, "bold"), foreground=pink_text, background=pink_bg)
        style.configure("FooterText.TLabel", font=("Segoe UI", 8), foreground="#7A3E5E", background=pink_bg)

        sekarang = datetime.now()
        folder_pdf_awal, folder_excel_awal, tesseract_saved = muat_tetapan_lokasi()
        self.folder_pdf_var = tk.StringVar(value=folder_pdf_awal)
        self.folder_excel_var = tk.StringVar(value=folder_excel_awal)
        self.tahun_var = tk.StringVar(value=str(sekarang.year))
        self.bulan_var = tk.StringVar(value=BULAN_MELAYU[sekarang.month - 1])
        self.hari_var = tk.StringVar(value=f"{sekarang.day:02d}")
        self.status_fail_var = tk.StringVar()
        self.notis_na_menu_var = tk.StringVar(value="")
        self._laporan_terakhir = None

        if tesseract_saved and os.path.exists(tesseract_saved):
            self.tesseract_path = tesseract_saved
        else:
            self.tesseract_path = cari_tesseract()

        self._anim_aktif = False
        self._anim_idx = 0
        self._anim_after_id = None
        self._anim_label_var = tk.StringVar(value="Sedia")
        self._gif_display_img = None
        self._gif_path = self._cari_fail_gif_beruang()
        self._gif_frames, self._gif_delays = self._muat_bingkai_gif(self._gif_path, target_h=72) if self._gif_path else ([], [])

        self._bina_antaramuka()
        self._kemaskini_senarai_hari()
        self._kemaskini_label_sasaran()

        if not self.tesseract_path:
            self.log("[PERHATIAN] Tesseract OCR tidak dijumpai secara automatik. Sila klik 'Tetapan OCR' jika imbasan gagal.")

    def _bina_antaramuka(self):
        main_frame = ttk.Frame(self.root, padding=(20, 16, 20, 12))
        main_frame.pack(fill="both", expand=True)

        ttk.Label(main_frame, text="AUTOMASI EKSPORT RESIT KERAJAAN KE EXCEL", style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            main_frame,
            text=f"Versi {APP_VERSION} — Mengekstrak data resit PDF (Kew. 38E 01) & N/A Balancing ke dalam RESIT MASTERLIST.",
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
            text=r"↺ Reset Lalai (C:\Ocr2Xlsr)",
            command=self.reset_lokasi_lalai,
        ).pack(side="left", ipady=3)

        ttk.Button(
            opt_row,
            text="🔄 Reset Sejarah Imbasan PDF",
            command=self.reset_sejarah_pdf,
        ).pack(side="left", padx=(8, 0), ipady=3)

        ttk.Button(
            opt_row,
            text="📄 Folder Log",
            command=self.buka_folder_log,
        ).pack(side="right", ipady=3)

        tarikh_box = ttk.LabelFrame(main_frame, text=" 2. Tetapan Tarikh Resit Sasaran (Tahun, Bulan & Hari) ", padding=10)
        tarikh_box.pack(fill="x", pady=(0, 12))

        grid_frame = ttk.Frame(tarikh_box)
        grid_frame.pack(fill="x")

        ttk.Label(grid_frame, text="Tahun:", style="Bold.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6))
        tahun_list = [str(y) for y in range(2000, datetime.now().year + 6)]
        self.tahun_combo = ttk.Combobox(grid_frame, textvariable=self.tahun_var, values=tahun_list, width=8, state="readonly", font=("Segoe UI", 10))
        self.tahun_combo.grid(row=0, column=1, sticky="w", padx=(0, 20))
        self.tahun_combo.bind("<<ComboboxSelected>>", self._on_tarikh_berubah)

        ttk.Label(grid_frame, text="Bulan (Helaian):", style="Bold.TLabel").grid(row=0, column=2, sticky="w", padx=(0, 6))
        self.bulan_combo = ttk.Combobox(grid_frame, textvariable=self.bulan_var, values=BULAN_MELAYU, width=14, state="readonly", font=("Segoe UI", 10))
        self.bulan_combo.grid(row=0, column=3, sticky="w", padx=(0, 20))
        self.bulan_combo.bind("<<ComboboxSelected>>", self._on_tarikh_berubah)

        ttk.Label(grid_frame, text="Hari (Tarikh Resit):", style="Bold.TLabel").grid(row=0, column=4, sticky="w", padx=(0, 6))
        self.hari_combo = ttk.Combobox(grid_frame, textvariable=self.hari_var, width=13, state="readonly", font=("Segoe UI", 10))
        self.hari_combo.grid(row=0, column=5, sticky="w")
        self.hari_combo.bind("<<ComboboxSelected>>", lambda e: self._kemaskini_label_sasaran())

        ttk.Label(tarikh_box, textvariable=self.status_fail_var, foreground="#880E4F", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(8, 0))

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

        self.btn_laporan_akhir = ttk.Button(
            btn_frame,
            text="🖨 Cetak / PDF Ringkasan",
            command=self.buka_semula_laporan_terakhir,
            state="disabled",
        )
        self.btn_laporan_akhir.pack(side="left", padx=(0, 8), ipady=6)

        ttk.Button(
            btn_frame,
            text="⚙ Tetapan OCR",
            command=self.tetapkan_tesseract_manual,
        ).pack(side="right", ipady=6)

        anim_row = ttk.Frame(main_frame)
        anim_row.pack(fill="x", pady=(0, 10))

        self.progress = ttk.Progressbar(anim_row, mode="determinate", style="Pink.Horizontal.TProgressbar")
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, 10), pady=8)

        bear_box = ttk.Frame(anim_row)
        bear_box.pack(side="right")

        self.lbl_beruang_anim = tk.Label(
            bear_box,
            text="🐻" if not self._gif_frames else "",
            image=self._gif_frames[0] if self._gif_frames else None,
            font=("Segoe UI Emoji", 30),
            bg="#FFE4EC",
            padx=10,
            pady=4,
            relief="groove",
            bd=2,
        )
        if self._gif_frames:
            self._gif_display_img = self._gif_frames[0]
        self.lbl_beruang_anim.pack(side="left")

        tk.Label(
            bear_box,
            textvariable=self._anim_label_var,
            font=("Segoe UI", 9, "bold italic"),
            bg="#FFF0F5",
            fg="#6A1B4D",
            justify="left",
            wraplength=250,
        ).pack(side="left", padx=(8, 0))

        # Panel Notifikasi Khas pada MENU UTAMA untuk tindakan Key-In Manual N/A di Excel
        self.frame_notis_na_menu = tk.Frame(
            main_frame,
            bg="#FFF3CD",
            highlightbackground="#D97706",
            highlightthickness=2,
            padx=10,
            pady=7,
        )
        top_banner_row = tk.Frame(self.frame_notis_na_menu, bg="#FFF3CD")
        top_banner_row.pack(fill="x")
        self.lbl_notis_na_menu = tk.Label(
            top_banner_row,
            textvariable=self.notis_na_menu_var,
            font=("Segoe UI", 9, "bold"),
            bg="#FFF3CD",
            fg="#7C2D12",
            justify="left",
            anchor="w",
            wraplength=700,
        )
        self.lbl_notis_na_menu.pack(side="left", fill="x", expand=True)
        tk.Button(
            top_banner_row,
            text="Buka Excel Sekarang",
            font=("Segoe UI", 8, "bold"),
            bg="#F59E0B",
            fg="#1F2937",
            activebackground="#D97706",
            padx=8,
            pady=2,
            command=self.buka_fail_excel,
        ).pack(side="right", padx=(8, 0))
        self.frame_notis_na_menu.pack_forget()

        log_box = ttk.LabelFrame(main_frame, text=" Status & Log Pemprosesan ", padding=8)
        log_box.pack(fill="both", expand=True)

        self.log_text = scrolledtext.ScrolledText(log_box, height=9, font=("Consolas", 9), state="disabled", bg="#FFF9FB", fg="#2D0A1D")
        self.log_text.pack(fill="both", expand=True)
        self.log_text.tag_configure("amaran_merah", foreground="#C00000", font=("Consolas", 9, "bold"))
        self.log_text.tag_configure("teks_tpp_merah", foreground="#FF0000", font=("Consolas", 9, "bold"))
        self.log_text.tag_configure("amaran_kuning", background="#FFF200", foreground="#1B1B1B", font=("Consolas", 9, "bold"))
        self.log_text.tag_configure("info_na", background="#FCE4EC", foreground="#880E4F", font=("Consolas", 9, "bold"))

        ttk.Separator(main_frame, orient="horizontal").pack(fill="x", pady=(10, 6))

        footer_frame = ttk.Frame(main_frame)
        footer_frame.pack(fill="x")

        ttk.Label(footer_frame, text="Unit Kutipan Balik", style="FooterTitle.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Seksyen Kewangan dan Penguatkuasaan", style="FooterText.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Bahagian Biasiswa", style="FooterText.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Kementerian Pendidikan Tinggi", style="FooterTitle.TLabel").pack(anchor="center")

    def _set_notis_na_menu_utama(self, mesej_banner):
        """Paparkan atau sembunyikan sepanduk amaran Key-In Manual N/A terus pada MENU UTAMA."""
        def _kemas():
            if mesej_banner:
                self.notis_na_menu_var.set(mesej_banner)
                if not self.frame_notis_na_menu.winfo_ismapped():
                    self.frame_notis_na_menu.pack(fill="x", pady=(0, 8), before=self.log_text.master)
            else:
                self.notis_na_menu_var.set("")
                if self.frame_notis_na_menu.winfo_ismapped():
                    self.frame_notis_na_menu.pack_forget()
        self.root.after(0, _kemas)

    def _bersihkan_teks_untuk_pdf(self, teks):
        """Tukar simbol emoji/Unicode khas kepada padanan ASCII/Latin bersih supaya fon Cour/Helv PDF tiada kotak kosong."""
        if not teks:
            return ""
        peta_simbol = {
            "✔": "[OK]",
            "⚠": "[!]",
            "•": "-",
            "↻": "[KEMAS KINI]",
            "↺": "[RESET]",
            "🗑": "[PADAM]",
            "▶": ">",
            "📂": "",
            "📄": "",
            "💾": "",
            "🔄": "",
            "⚙": "",
            "🖨": "",
            "🐻": "",
            "💨": "",
            "—": "-",
            "–": "-",
        }
        hasil = teks
        for asal, ganti in peta_simbol.items():
            hasil = hasil.replace(asal, ganti)
        return hasil.encode("latin-1", errors="replace").decode("latin-1")

    def _jana_fail_pdf_laporan(self, laluan_pdf, mesej_ringkasan, tarikh_resit="", helaian="", sertakan_log=False, teks_log_penuh=""):
        """Jana fail PDF rasmi (A4 Landskap) menggunakan PyMuPDF (fitz) yang kemas dan sedia dicetak."""
        doc = fitz.open()
        # A4 Landscape: 842 x 595 pt (supaya jadual 102 aksara lebar muat sepenuhnya tanpa terpotong)
        page_w, page_h = 842, 595
        margin_x = 36
        margin_top = 36
        margin_bottom = 38

        kandungan_utama = self._bersihkan_teks_untuk_pdf(mesej_ringkasan)
        baris_semua = kandungan_utama.splitlines()
        if sertakan_log and teks_log_penuh.strip():
            baris_semua.append("")
            baris_semua.append("=" * 98)
            baris_semua.append("LAMPIRAN: LOG PEMPROSESAN PENUH")
            baris_semua.append("=" * 98)
            baris_semua.extend(self._bersihkan_teks_untuk_pdf(teks_log_penuh).splitlines())

        cap_cetakan = datetime.now().strftime("%d/%m/%Y %I:%M:%S %p")
        tajuk_atas = f"LAPORAN RINGKASAN EKSPORT RESIT KERAJAAN (v{APP_VERSION})"
        sub_atas = (
            f"Tarikh Resit Sasaran: {tarikh_resit or '-'}   |   Helaian Master List: {helaian or '-'}   |   "
            f"Dijana: {cap_cetakan}"
        )

        idx_baris = 0
        no_muka = 1
        total_baris = max(1, len(baris_semua))

        while idx_baris < total_baris:
            page = doc.new_page(width=page_w, height=page_h)

            hdr_rect = fitz.Rect(margin_x, margin_top, page_w - margin_x, margin_top + 44)
            page.draw_rect(hdr_rect, color=(0.85, 0.45, 0.62), fill=(0.99, 0.90, 0.94), width=1.0)
            page.insert_text(
                fitz.Point(margin_x + 12, margin_top + 18),
                tajuk_atas,
                fontname="helv",
                fontsize=12,
                color=(0.35, 0.05, 0.20),
            )
            page.insert_text(
                fitz.Point(margin_x + 12, margin_top + 34),
                sub_atas,
                fontname="helv",
                fontsize=8.5,
                color=(0.30, 0.15, 0.22),
            )

            y_cursor = margin_top + 62
            line_h = 11.2
            font_sz = 8.4

            while idx_baris < len(baris_semua) and (y_cursor + line_h) <= (page_h - margin_bottom):
                b_teks = baris_semua[idx_baris]
                if len(b_teks) > 132:
                    potongan = b_teks[:132]
                    baki = "    " + b_teks[132:]
                    baris_semua.insert(idx_baris + 1, baki)
                    b_teks = potongan

                adalah_baris_tpp_merah = any(
                    k in b_teks for k in ("[TPP MERAH", "TPP MERAH - ADJUST MANUAL")
                )
                if any(k in b_teks for k in ("SEMAKAN MANUAL N/A", "ALERT SALAH KODING", "PERLU KEY-IN MANUAL", "AMARAN NO. KAD", "[TPP MERAH")):
                    hl_rect = fitz.Rect(margin_x + 2, y_cursor - 8.5, page_w - margin_x - 2, y_cursor + 2.8)
                    page.draw_rect(hl_rect, color=None, fill=(1.0, 0.94, 0.94) if adalah_baris_tpp_merah else (1.0, 0.96, 0.80))

                page.insert_text(
                    fitz.Point(margin_x + 6, y_cursor),
                    b_teks,
                    fontname="cour",
                    fontsize=font_sz,
                    color=(0.80, 0.0, 0.0) if adalah_baris_tpp_merah else (0.12, 0.05, 0.10),
                )
                y_cursor += line_h
                idx_baris += 1

            page.draw_line(
                fitz.Point(margin_x, page_h - 26),
                fitz.Point(page_w - margin_x, page_h - 26),
                color=(0.82, 0.65, 0.73),
                width=0.6,
            )
            page.insert_text(
                fitz.Point(margin_x, page_h - 14),
                "Unit Kutipan Balik | Seksyen Kewangan dan Penguatkuasaan | Bahagian Biasiswa, KPT",
                fontname="helv",
                fontsize=7.8,
                color=(0.42, 0.20, 0.32),
            )
            page.insert_text(
                fitz.Point(page_w - margin_x - 75, page_h - 14),
                f"Muka Surat {no_muka}",
                fontname="helv",
                fontsize=7.8,
                color=(0.42, 0.20, 0.32),
            )
            no_muka += 1
            if not baris_semua:
                break

        os.makedirs(os.path.dirname(os.path.abspath(laluan_pdf)), exist_ok=True)
        doc.save(laluan_pdf)
        doc.close()
        return laluan_pdf

    def _simpan_laporan_sebagai_pdf(self, parent_win, mesej_ringkasan, tarikh_resit="", helaian="", sertakan_log=False, teks_log_penuh=""):
        """Buka dialog Save As untuk menyimpan laporan ringkasan ke fail PDF pilihan pengguna."""
        os.makedirs(LAPORAN_DIR, exist_ok=True)
        tarikh_bersih = (tarikh_resit or "RESIT").replace("*", "ALL").replace("/", "-").replace(":", "-")
        nama_lalai = f"Laporan_Resit_{helaian}_{tarikh_bersih}.pdf"
        folder_awal = self.folder_excel_var.get() if os.path.isdir(self.folder_excel_var.get()) else LAPORAN_DIR

        laluan_simpan = filedialog.asksaveasfilename(
            parent=parent_win,
            title="Simpan Laporan Ringkasan Sebagai PDF",
            initialdir=folder_awal,
            initialfile=nama_lalai,
            defaultextension=".pdf",
            filetypes=[("Fail PDF", "*.pdf"), ("Semua Fail", "*.*")],
        )
        if not laluan_simpan:
            return

        try:
            self._jana_fail_pdf_laporan(
                laluan_pdf=laluan_simpan,
                mesej_ringkasan=mesej_ringkasan,
                tarikh_resit=tarikh_resit,
                helaian=helaian,
                sertakan_log=sertakan_log,
                teks_log_penuh=teks_log_penuh,
            )
            self.log(f"[PDF DISIMPAN] Laporan ringkasan disimpan ke: {laluan_simpan}", "info_na")
            buka_terus = messagebox.askyesno(
                "Laporan PDF Berjaya Disimpan",
                f"Fail PDF berjaya dijana:\n{laluan_simpan}\n\nAdakah anda mahu membuka fail PDF ini sekarang?",
                parent=parent_win,
            )
            if buka_terus:
                os.startfile(laluan_simpan)
        except Exception as exc:
            messagebox.showerror(
                "Gagal Menjana PDF",
                f"Tidak dapat menyimpan fail PDF:\n{exc}",
                parent=parent_win,
            )

    def _cetak_laporan_terus(self, parent_win, mesej_ringkasan, tarikh_resit="", helaian="", sertakan_log=False, teks_log_penuh=""):
        """
        Cetak laporan melalui pencetak Windows:
        1. Menjana PDF laporan berformat kemas di folder laporan_pdf.
        2. Cuba menghantar arahan cetak terus ke pencetak lalai Windows (os.startfile(..., 'print')).
        3. Jika PC/Surface Go tiada perisian PDF yang mendaftarkan kata kerja 'print' (WinError 1155),
           tawarkan pratonton PDF (Ctrl+P untuk pilih Printer / Microsoft Print to PDF) atau cetakan terus Notepad.
        """
        try:
            os.makedirs(LAPORAN_DIR, exist_ok=True)
            cap_masa = datetime.now().strftime("%Y%m%d_%H%M%S")
            tarikh_bersih = (tarikh_resit or "RESIT").replace("*", "ALL").replace("/", "-").replace(":", "-")
            laluan_pdf_cetak = os.path.join(LAPORAN_DIR, f"Cetak_{helaian}_{tarikh_bersih}_{cap_masa}.pdf")

            self._jana_fail_pdf_laporan(
                laluan_pdf=laluan_pdf_cetak,
                mesej_ringkasan=mesej_ringkasan,
                tarikh_resit=tarikh_resit,
                helaian=helaian,
                sertakan_log=sertakan_log,
                teks_log_penuh=teks_log_penuh,
            )

            try:
                os.startfile(laluan_pdf_cetak, "print")
                self.log(f"[CETAK] Arahan cetak dihantar ke pencetak lalai: {laluan_pdf_cetak}", "info_na")
                messagebox.showinfo(
                    "Arahan Cetak Dihantar",
                    f"Laporan telah dihantar ke pencetak lalai Windows anda.\n\nSalinan PDF turut disimpan di:\n{laluan_pdf_cetak}",
                    parent=parent_win,
                )
                return
            except OSError:
                pilih_kaedah = messagebox.askyesnocancel(
                    "Pilih Kaedah Cetakan Pencetak",
                    "Laporan PDF sedia untuk dicetak, tetapi pembaca PDF lalai memerlukan tetingkap pratonton untuk memilih pencetak.\n\n"
                    "• Klik [Yes] untuk BUKA PRATONTON PDF (kemudian tekan Ctrl+P untuk pilih Printer / Microsoft Print to PDF).\n"
                    "• Klik [No] untuk CETAK TERUS SEGERA ke pencetak lalai melalui enjin cetakan teks Windows (Notepad Print).\n"
                    "• Klik [Cancel] untuk batal.",
                    parent=parent_win,
                )
                if pilih_kaedah is None:
                    return
                if pilih_kaedah:
                    try:
                        os.startfile(laluan_pdf_cetak)
                    except Exception:
                        webbrowser.open(f"file:///{laluan_pdf_cetak.replace(os.sep, '/')}")
                    self.log(f"[PRATONTON CETAK PDF] Dibuka untuk cetakan (Ctrl+P): {laluan_pdf_cetak}", "info_na")
                else:
                    teks_gabung = mesej_ringkasan
                    if sertakan_log and teks_log_penuh.strip():
                        teks_gabung += "\n\n" + ("=" * 80) + "\nLAMPIRAN LOG PENUH\n" + ("=" * 80) + "\n" + teks_log_penuh
                    laluan_txt_temp = os.path.join(tempfile.gettempdir(), f"Cetak_Resit_{tarikh_bersih}_{cap_masa}.txt")
                    with open(laluan_txt_temp, "w", encoding="utf-8-sig") as f_txt:
                        f_txt.write(teks_gabung)
                    subprocess.Popen(["notepad.exe", "/p", laluan_txt_temp])
                    self.log(f"[CETAK TERUS] Dihantar ke pencetak lalai melalui Notepad: {laluan_txt_temp}", "info_na")
                    messagebox.showinfo(
                        "Cetakan Dihantar",
                        "Laporan sedang dicetak terus ke pencetak lalai Windows anda.",
                        parent=parent_win,
                    )
        except Exception as exc:
            messagebox.showerror(
                "Ralat Cetakan",
                f"Gagal memproses arahan cetakan:\n{exc}",
                parent=parent_win,
            )

    def buka_semula_laporan_terakhir(self):
        """Buka semula tetingkap laporan ringkasan terakhir dari Menu Utama untuk Simpan PDF / Cetak."""
        if not self._laporan_terakhir:
            messagebox.showinfo("Tiada Laporan Semasa", "Belum ada laporan eksport dijana dalam sesi ini.")
            return
        info = self._laporan_terakhir
        self._tunjuk_notis_eksport_berjaya(
            info["tajuk"],
            info["mesej_teks"],
            tarikh_resit=info.get("tarikh_resit", ""),
            helaian=info.get("helaian", ""),
            teks_log_penuh=info.get("teks_log_penuh", ""),
        )

    def _tunjuk_notis_eksport_berjaya(self, tajuk, mesej_teks, tarikh_resit="", helaian="", teks_log_penuh=""):
        """Paparkan tetingkap notis Eksport Berjaya lengkap dengan pilihan Simpan PDF dan Cetak Printer."""
        self._laporan_terakhir = {
            "tajuk": tajuk,
            "mesej_teks": mesej_teks,
            "tarikh_resit": tarikh_resit,
            "helaian": helaian,
            "teks_log_penuh": teks_log_penuh,
        }

        def _open():
            if hasattr(self, "btn_laporan_akhir"):
                self.btn_laporan_akhir.configure(state="normal")

            win = tk.Toplevel(self.root)
            win.title(tajuk)
            win.geometry("940x630")
            win.minsize(860, 500)
            win.configure(bg="#FFF0F5")
            win.transient(self.root)
            win.grab_set()

            hdr = tk.Frame(win, bg="#F8BBD0", padx=14, pady=8)
            hdr.pack(fill="x")
            tk.Label(
                hdr,
                text="✔  EKSPORT BERJAYA — RINGKASAN MASTER LIST RESIT",
                font=("Segoe UI", 11, "bold"),
                bg="#F8BBD0",
                fg="#4A0E2E",
            ).pack(side="left", anchor="w")
            tk.Label(
                hdr,
                text="Boleh Simpan PDF atau Cetak Terus di bawah",
                font=("Segoe UI", 8, "italic"),
                bg="#F8BBD0",
                fg="#6A1B4D",
            ).pack(side="right")

            body = tk.Frame(win, bg="#FFF0F5", padx=14, pady=10)
            body.pack(fill="both", expand=True)

            txt = scrolledtext.ScrolledText(
                body,
                font=("Consolas", 9),
                bg="#FFF9FB",
                fg="#2D0A1D",
                wrap="none",
                relief="solid",
                bd=1,
            )
            txt.pack(fill="both", expand=True)
            txt.tag_configure("tpp_merah_popup", foreground="#D50000", font=("Consolas", 9, "bold"))
            txt.insert(tk.END, mesej_teks)
            # Merahkan semua baris/amaun TPP terlibat pada tetingkap ringkasan supaya jelas dilihat pengguna
            for line_no, baris_p in enumerate(mesej_teks.splitlines(), start=1):
                if "[TPP MERAH" in baris_p or "TPP MERAH - ADJUST MANUAL" in baris_p:
                    for m_rm in re.finditer(r"(?:RM\s*[0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2}|G:[0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2}|\[TPP MERAH[^\]]*\]|TPP MERAH - ADJUST MANUAL \([^)]+\))", baris_p):
                        txt.tag_add("tpp_merah_popup", f"{line_no}.{m_rm.start()}", f"{line_no}.{m_rm.end()}")
            txt.configure(state="disabled")

            btn_bar = tk.Frame(win, bg="#FFF0F5", padx=14, pady=10)
            btn_bar.pack(fill="x")

            sertakan_log_var = tk.BooleanVar(value=False)
            chk_log = tk.Checkbutton(
                btn_bar,
                text="Sertakan lampiran Log Penuh dalam PDF / Cetakan",
                variable=sertakan_log_var,
                bg="#FFF0F5",
                fg="#4A1533",
                activebackground="#FFF0F5",
                font=("Segoe UI", 9),
            )
            chk_log.pack(side="left")

            tk.Button(
                btn_bar,
                text="OK",
                width=12,
                font=("Segoe UI", 9, "bold"),
                bg="#F48FB1",
                fg="#3A0B24",
                activebackground="#EC407A",
                command=win.destroy,
            ).pack(side="right")

            tk.Button(
                btn_bar,
                text="🖨 Cetak (Printer)",
                width=18,
                font=("Segoe UI", 9, "bold"),
                bg="#FFE082",
                fg="#3E2723",
                activebackground="#FFD54F",
                command=lambda: self._cetak_laporan_terus(
                    parent_win=win,
                    mesej_ringkasan=mesej_teks,
                    tarikh_resit=tarikh_resit,
                    helaian=helaian,
                    sertakan_log=sertakan_log_var.get(),
                    teks_log_penuh=teks_log_penuh,
                ),
            ).pack(side="right", padx=(0, 8))

            tk.Button(
                btn_bar,
                text="📄 Simpan PDF...",
                width=18,
                font=("Segoe UI", 9, "bold"),
                bg="#CE93D8",
                fg="#2A0836",
                activebackground="#BA68C8",
                command=lambda: self._simpan_laporan_sebagai_pdf(
                    parent_win=win,
                    mesej_ringkasan=mesej_teks,
                    tarikh_resit=tarikh_resit,
                    helaian=helaian,
                    sertakan_log=sertakan_log_var.get(),
                    teks_log_penuh=teks_log_penuh,
                ),
            ).pack(side="right", padx=(0, 8))

            win.update_idletasks()
            x = self.root.winfo_x() + max(0, (self.root.winfo_width() - win.winfo_width()) // 2)
            y = self.root.winfo_y() + max(0, (self.root.winfo_height() - win.winfo_height()) // 2)
            win.geometry(f"+{x}+{y}")
            win.wait_window()

        self.root.after(0, _open)

    def _cari_fail_gif_beruang(self):
        nama_calon = [
            "BlueBearRunning.gif",
            "Blue Bear Running GIF by HexLabs.gif",
            "bear.gif",
            "beruang.gif",
            "loading.gif",
        ]
        folder_calon = []
        if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
            folder_calon.append(sys._MEIPASS)
        folder_calon.append(os.path.dirname(os.path.abspath(__file__)))
        folder_calon.append(os.getcwd())
        folder_calon.append(DEFAULT_WORK_DIR)
        folder_calon.append(APPDATA_DIR)

        for fld in folder_calon:
            if not fld or not os.path.isdir(fld):
                continue
            for nc in nama_calon:
                p = os.path.join(fld, nc)
                if os.path.exists(p):
                    return os.path.normpath(p)
            try:
                for fname in os.listdir(fld):
                    if fname.lower().endswith(".gif"):
                        return os.path.normpath(os.path.join(fld, fname))
            except Exception:
                pass
        return ""

    def _muat_bingkai_gif(self, gif_path, target_h=44):
        frames = []
        delays = []
        try:
            with Image.open(gif_path) as im:
                n_frames = getattr(im, "n_frames", 1)
                for i in range(n_frames):
                    im.seek(i)
                    rgba = im.convert("RGBA")
                    bbox = rgba.getbbox()
                    if bbox:
                        rgba = rgba.crop(bbox)
                    ratio = target_h / max(1, rgba.height)
                    new_w = max(1, int(round(rgba.width * ratio)))
                    resized = rgba.resize((new_w, target_h), Image.Resampling.LANCZOS)
                    bg = Image.new("RGBA", resized.size, (255, 228, 236, 255))
                    composed = Image.alpha_composite(bg, resized).convert("RGB")
                    photo = tk.PhotoImage(data=self._pil_to_ppm_bytes(composed))
                    frames.append(photo)
                    dur = im.info.get("duration", 80)
                    delays.append(max(30, min(250, int(dur))))
        except Exception:
            frames = []
            delays = []
        return frames, delays

    @staticmethod
    def _pil_to_ppm_bytes(pil_img):
        buf = io.BytesIO()
        pil_img.save(buf, format="PPM")
        return buf.getvalue()

    _JENAKA_BERUANG = [
        "🐻💨 Sabar yeop... beruang tengah tenung resit sampai juling!",
        "🐻☕ Kopi dah sejuk, OCR tengah eja satu-satu huruf resit...",
        "🐻👓 Mata beruang dah macam kanta pembesar 300 DPI!",
        "🐻🏋️ Beruang angkat angka RM & kira sen tanpa silap!",
        "🐻💤 Jangan tidur yeop, beruang je boleh mengantuk sikit...",
    ]

    def _mula_animasi_beruang(self):
        def _start():
            self._anim_aktif = True
            self._anim_idx = 0
            self._anim_label_var.set(self._JENAKA_BERUANG[0])
            if self._gif_frames:
                self._putarkan_bingkai_gif()
            else:
                self._putarkan_emoji_beruang()
        self.root.after(0, _start)

    def _putarkan_bingkai_gif(self):
        if not self._anim_aktif or not self._gif_frames:
            return
        frame = self._gif_frames[self._anim_idx % len(self._gif_frames)]
        self._gif_display_img = frame
        self.lbl_beruang_anim.configure(image=frame, text="")
        # Tukar kapsyen jenaka setiap 18 bingkai supaya nampak hidup tanpa mengganggu kelajuan GIF
        if self._anim_idx % 18 == 0:
            jenaka_i = (self._anim_idx // 18) % len(self._JENAKA_BERUANG)
            self._anim_label_var.set(self._JENAKA_BERUANG[jenaka_i])
        delay = self._gif_delays[self._anim_idx % len(self._gif_delays)] if self._gif_delays else 80
        self._anim_idx += 1
        self._anim_after_id = self.root.after(delay, self._putarkan_bingkai_gif)

    def _putarkan_emoji_beruang(self):
        if not self._anim_aktif:
            return
        aksi_lucu = [
            ("🐻💨", "Sabar yeop... beruang tengah tenung resit!"),
            ("🐻👓", "OCR tengah eja angka sampai juling..."),
            ("🐻☕", "Sambil tunggu, hirup kopi dulu yeop..."),
            ("🐻🏋️", "Beruang tengah angkat & susun amaun RM!"),
        ]
        emo, ayat = aksi_lucu[self._anim_idx % len(aksi_lucu)]
        titik = "." * ((self._anim_idx % 3) + 1)
        self.lbl_beruang_anim.configure(image="", text=f"{emo} {titik}")
        self._anim_label_var.set(ayat)
        self._anim_idx += 1
        self._anim_after_id = self.root.after(550, self._putarkan_emoji_beruang)

    def _henti_animasi_beruang(self, status_akhir="Sedia"):
        def _stop():
            self._anim_aktif = False
            if self._anim_after_id is not None:
                try:
                    self.root.after_cancel(self._anim_after_id)
                except Exception:
                    pass
                self._anim_after_id = None
            self._anim_label_var.set(f"{status_akhir} — Beruang dah boleh rehat 🐻")
            if self._gif_frames:
                self._gif_display_img = self._gif_frames[0]
                self.lbl_beruang_anim.configure(image=self._gif_display_img, text="")
            else:
                self.lbl_beruang_anim.configure(image="", text="🐻")
        self.root.after(0, _stop)

    def _kemaskini_senarai_hari(self):
        try:
            tahun = int(self.tahun_var.get())
            bulan_idx = BULAN_MELAYU.index(self.bulan_var.get()) + 1
            bil_hari = calendar.monthrange(tahun, bulan_idx)[1]
        except Exception:
            bil_hari = 31

        pilihan_hari = [f"{d:02d}" for d in range(1, bil_hari + 1)] + ["SEMUA HARI"]
        self.hari_combo["values"] = pilihan_hari
        semasa = self.hari_var.get()
        if semasa != "SEMUA HARI" and semasa.isdigit() and int(semasa) > bil_hari:
            self.hari_var.set(f"{bil_hari:02d}")

    def _on_tarikh_berubah(self, event=None):
        self._kemaskini_senarai_hari()
        self._kemaskini_label_sasaran()

    def _dapatkan_tarikh_sasaran_str(self):
        tahun = self.tahun_var.get()
        bulan_idx = BULAN_MELAYU.index(self.bulan_var.get()) + 1
        hari = self.hari_var.get()
        if hari == "SEMUA HARI":
            return f"*.{bulan_idx:02d}.{tahun}"
        return f"{int(hari):02d}.{bulan_idx:02d}.{tahun}"

    def _kemaskini_label_sasaran(self):
        tahun = self.tahun_var.get()
        bulan = self.bulan_var.get()
        tarikh_str = self._dapatkan_tarikh_sasaran_str()
        nama_fail = f"RESIT MASTERLIST {tahun}.xlsx"
        self.status_fail_var.set(
            f"Penapis Tarikh Resit: {tarikh_str}  |  Sasaran: {nama_fail} [Helaian: {bulan}]"
        )

    def log(self, mesej, tag=None, subteks_merah=None):
        def _append():
            self.log_text.configure(state="normal")
            start_idx = self.log_text.index(f"{tk.END}-1c")
            if tag:
                self.log_text.insert(tk.END, mesej + "\n", tag)
            else:
                self.log_text.insert(tk.END, mesej + "\n")
            if subteks_merah:
                senarai_sub = [subteks_merah] if isinstance(subteks_merah, str) else list(subteks_merah)
                for sub_s in senarai_sub:
                    if not sub_s:
                        continue
                    pos = start_idx
                    while True:
                        idx_found = self.log_text.search(sub_s, pos, stopindex=tk.END)
                        if not idx_found:
                            break
                        end_found = f"{idx_found}+{len(sub_s)}c"
                        self.log_text.tag_add("teks_tpp_merah", idx_found, end_found)
                        pos = end_found
                self.log_text.tag_raise("teks_tpp_merah")
            self.log_text.see(tk.END)
            self.log_text.configure(state="disabled")
        self.root.after(0, _append)

    def simpan_log_ke_fail(self, target_sheet, tarikh_sasaran_str):
        """Simpan kandungan penuh log pemprosesan semasa ke fail teks (.txt)."""
        try:
            os.makedirs(LOG_DIR, exist_ok=True)
            cap_masa = datetime.now().strftime("%Y%m%d_%H%M%S")
            tarikh_bersih = tarikh_sasaran_str.replace("*", "ALL").replace("/", "-").replace(":", "-")
            nama_fail = f"log_{cap_masa}_{target_sheet}_{tarikh_bersih}.txt"
            laluan_log = os.path.join(LOG_DIR, nama_fail)

            event = threading.Event()

            def _baca_dan_tulis():
                try:
                    self.log_text.configure(state="normal")
                    isi_log = self.log_text.get("1.0", tk.END)
                    self.log_text.configure(state="disabled")
                    with open(laluan_log, "w", encoding="utf-8") as f:
                        f.write(isi_log)
                finally:
                    event.set()

            self.root.after(0, _baca_dan_tulis)
            event.wait(timeout=3.0)
            self.log(f"\n[LOG DISIMPAN] Fail log pemantauan disimpan ke: {laluan_log}")
            return laluan_log
        except Exception as exc:
            self.log(f"[PERHATIAN] Gagal menyimpan fail log automatik: {exc}")
            return ""

    def buka_folder_log(self):
        os.makedirs(LOG_DIR, exist_ok=True)
        try:
            os.startfile(LOG_DIR)
        except Exception:
            messagebox.showinfo("Folder Log", f"Fail log disimpan di:\n{LOG_DIR}")

    def tanya_pengesahan_sync(self, jenis, tajuk, mesej):
        event = threading.Event()
        jawapan = {"val": None}

        def _papar():
            if jenis == "yesno":
                jawapan["val"] = messagebox.askyesno(tajuk, mesej, parent=self.root)
            else:
                jawapan["val"] = messagebox.askyesnocancel(tajuk, mesej, parent=self.root)
            event.set()

        self.root.after(0, _papar)
        event.wait()
        return jawapan["val"]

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

    def reset_sejarah_pdf(self):
        if os.path.exists(HISTORY_FILE):
            os.remove(HISTORY_FILE)
        if os.path.exists(OCR_CACHE_DIR):
            shutil.rmtree(OCR_CACHE_DIR, ignore_errors=True)
        self.log("[RESET] Sejarah imbasan fail PDF telah dikosongkan. Semua fail PDF akan diimbas semula pada larian seterusnya.")
        messagebox.showinfo("Sejarah Dikosongkan", "Rekod sejarah imbasan PDF telah dikosongkan.")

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
        hari = self.hari_var.get()
        tarikh_sasaran = self._dapatkan_tarikh_sasaran_str()
        excel_path = os.path.join(folder_excel, f"RESIT MASTERLIST {tahun}.xlsx")

        if not os.path.exists(folder_pdf):
            messagebox.showerror("Ralat Folder PDF", f"Folder PDF tidak dijumpai:\n{folder_pdf}")
            return

        if not os.path.exists(excel_path):
            messagebox.showerror(
                "Fail Excel Tidak Dijumpai",
                f"Fail \'RESIT MASTERLIST {tahun}.xlsx\' tidak dijumpai dalam folder:\n{folder_excel}\n\nSila klik \'Pilih Folder Excel...\' untuk memilih lokasi fail Excel anda.",
            )
            return

        if not self.tesseract_path or not os.path.exists(self.tesseract_path):
            messagebox.showerror(
                "Tesseract OCR Diperlukan",
                "Perisian Tesseract OCR tidak dijumpai pada PC ini.\nSila pasang Tesseract OCR atau klik \'Tetapan OCR\' untuk memilih fail tesseract.exe.",
            )
            return

        pytesseract.pytesseract.tesseract_cmd = self.tesseract_path
        self.btn_mula.configure(state="disabled")
        self.progress["value"] = 0

        self._set_notis_na_menu_utama("")
        self.log_text.configure(state="normal")
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state="disabled")

        self._mula_animasi_beruang()
        t = threading.Thread(
            target=self.jalankan_eksport,
            args=(folder_pdf, excel_path, bulan, tahun, hari, tarikh_sasaran),
            daemon=True,
        )
        t.start()

    def _tarikh_sepadan(self, tarikh_resit, tahun, bulan_nama, hari):
        if not tarikh_resit:
            return False
        bahagian = tarikh_resit.strip().split(".")
        if len(bahagian) != 3:
            return False
        d_str, m_str, y_str = bahagian
        bulan_idx = BULAN_MELAYU.index(bulan_nama) + 1
        if y_str != str(tahun) or m_str != f"{bulan_idx:02d}":
            return False
        if hari != "SEMUA HARI" and d_str != f"{int(hari):02d}":
            return False
        return True

    def _salin_gaya_baris(self, ws, src_row, dst_row, max_col=16):
        """Salin gaya sel (warna, font, border, alignment, format nombor) dari baris rujukan."""
        if src_row < 6 or src_row == dst_row:
            return
        for col_idx in range(1, max_col + 1):
            src_cell = ws.cell(row=src_row, column=col_idx)
            dst_cell = ws.cell(row=dst_row, column=col_idx)
            if src_cell.has_style:
                dst_cell.font = copy(src_cell.font)
                dst_cell.fill = copy(src_cell.fill)
                dst_cell.border = copy(src_cell.border)
                dst_cell.alignment = copy(src_cell.alignment)
                dst_cell.number_format = src_cell.number_format
        if ws.row_dimensions[src_row].height is not None:
            ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height

    @staticmethod
    def _sel_fon_merah(cell):
        fnt = cell.font
        if fnt and fnt.color and fnt.color.type == "rgb" and fnt.color.rgb:
            rgb_u = str(fnt.color.rgb).upper()[-6:]
            return rgb_u in ("C00000", "FF0000", "D50000", "D00000", "CC0000")
        return False

    @staticmethod
    def _adalah_fill_kuning(fill_obj, yellow_hex="FFFF00"):
        if not fill_obj or fill_obj.fill_type != "solid" or not fill_obj.fgColor:
            return False
        if fill_obj.fgColor.type == "rgb" and fill_obj.fgColor.rgb:
            return str(fill_obj.fgColor.rgb).upper()[-6:] == yellow_hex
        return False

    @staticmethod
    def _cari_helaian_sepadan(wb, target_sheet):
        """Padankan nama helaian walaupun terdapat ruang kosong di hujung (cth: 'APRIL ')."""
        if target_sheet in wb.sheetnames:
            return target_sheet
        sasaran_norm = target_sheet.strip().upper()
        for sh in wb.sheetnames:
            if sh.strip().upper() == sasaran_norm:
                return sh
        return None

    @staticmethod
    def _kesan_baris_pengepala(ws):
        """Kesan baris pengepala 'BIL' secara dinamik (menyokong kedua-dua Baris 5 dan Baris 7)."""
        for r_hdr in range(1, 15):
            val_a = str(ws.cell(row=r_hdr, column=1).value or "").strip().upper()
            val_b = str(ws.cell(row=r_hdr, column=2).value or "").strip().upper()
            if val_a == "BIL" and ("TARIKH" in val_b or "NO" in str(ws.cell(row=r_hdr, column=3).value or "").upper()):
                return r_hdr
        return 5

    @staticmethod
    def _kemaskini_julat_subtotal(ws, hdr_row, last_data_row):
        """
        Pastikan formula SUBTOTAL(109, ...) pada baris atas (sebelum pengepala) meliputi semua baris data
        serta pastikan sel semakan =SUM(G<sub_row>+N<sub_row>) wujud.
        """
        data_start = hdr_row + 1
        end_target = max(500, last_data_row + 50)
        sub_row_found = None

        for r_top in range(1, hdr_row):
            for c_idx in range(7, 16):
                val_f = ws.cell(row=r_top, column=c_idx).value
                if isinstance(val_f, str) and "SUBTOTAL" in val_f.upper():
                    sub_row_found = r_top
                    col_let = ws.cell(row=r_top, column=c_idx).column_letter
                    m_sub = re.search(r"SUBTOTAL\(\s*(\d+)\s*,\s*[A-Z]+\d+\s*:\s*[A-Z]+(\d+)\s*\)", val_f, re.IGNORECASE)
                    if m_sub:
                        func_num = m_sub.group(1)
                        cur_end = int(m_sub.group(2))
                        new_end = max(cur_end, end_target)
                        ws.cell(row=r_top, column=c_idx).value = f"=SUBTOTAL({func_num},{col_let}{data_start}:{col_let}{new_end})"
                        ws.cell(row=r_top, column=c_idx).number_format = "#,##0.00"

        if sub_row_found is not None and sub_row_found >= 3:
            chk_row = sub_row_found - 2
            chk_cell = ws.cell(row=chk_row, column=14)
            if chk_cell.value is None or (isinstance(chk_cell.value, str) and "G" in chk_cell.value.upper() and "N" in chk_cell.value.upper()):
                chk_cell.value = f"=SUM(G{sub_row_found}+N{sub_row_found})"
                chk_cell.number_format = "#,##0.00"

    def _cari_baris_gaya_bersih(self, ws, start_row, min_data_row=6, yellow_hex="FFFF00"):
        """Cari baris berhampiran yang mempunyai gaya penuh (termasuk warna Theme), bukan kuning SALAH KODING, dan bukan fon merah TPP."""
        for r in range(start_row, min(start_row + 25, ws.max_row + 1)):
            c1_fill = ws.cell(row=r, column=1).fill
            h_fill = ws.cell(row=r, column=8).fill
            if (
                c1_fill
                and c1_fill.fill_type == "solid"
                and not self._adalah_fill_kuning(c1_fill, yellow_hex)
                and h_fill
                and h_fill.fill_type == "solid"
                and not self._adalah_fill_kuning(h_fill, yellow_hex)
                and not self._sel_fon_merah(ws.cell(row=r, column=7))
            ):
                return r
        for r in range(start_row - 1, min_data_row - 1, -1):
            c1_fill = ws.cell(row=r, column=1).fill
            if (
                c1_fill
                and c1_fill.fill_type == "solid"
                and not self._adalah_fill_kuning(c1_fill, yellow_hex)
                and not self._sel_fon_merah(ws.cell(row=r, column=7))
            ):
                return r
        return None

    def _tulis_baris_excel(self, ws, row_num, rec, yellow_fill, bil_val=None, template_row=None, min_data_row=6):
        src_r = template_row if template_row is not None else (row_num - 1)
        if src_r >= min_data_row and src_r != row_num:
            self._salin_gaya_baris(ws, src_r, row_num, max_col=16)

        fill_putih = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        fill_hijau_muda = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        fill_hijau_terang = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")
        thin_side = Side(style="thin", color="000000")
        border_piawai = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        for col_idx in range(1, 17):
            cell_c = ws.cell(row=row_num, column=col_idx)
            cur_fill = cell_c.fill
            # Bersihkan sebarang pewarisan warna kuning (00FFFF00 atau FFFFFF00) atau sel tanpa warna latar
            if self._adalah_fill_kuning(cur_fill) or cur_fill is None or cur_fill.fill_type is None:
                if col_idx <= 6:
                    cell_c.fill = fill_putih
                elif col_idx == 8:
                    cell_c.fill = fill_hijau_terang
                else:
                    cell_c.fill = fill_hijau_muda

            # Pastikan setiap sel data mempunyai garis kotak (thin border) yang seragam
            cur_b = cell_c.border
            if not (cur_b and cur_b.left and cur_b.left.style and cur_b.right and cur_b.right.style):
                cell_c.border = border_piawai

        if bil_val is not None:
            ws[f"A{row_num}"] = bil_val
            ws[f"A{row_num}"].alignment = Alignment(horizontal="center", vertical="center")

        ws[f"B{row_num}"] = rec["TARIKH"]
        ws[f"C{row_num}"] = rec["NO_RESIT"]
        ws[f"D{row_num}"] = rec["MODE_BAYARAN"]
        ws[f"E{row_num}"] = rec["NAMA_PEMBAYAR"]

        if rec["NO_KP"] is not None:
            kp_val = rec["NO_KP"]
            if isinstance(kp_val, str) and kp_val.startswith("0"):
                ws[f"F{row_num}"] = kp_val
                ws[f"F{row_num}"].number_format = "@"
            else:
                ws[f"F{row_num}"] = int(kp_val) if str(kp_val).isdigit() else kp_val
                ws[f"F{row_num}"].number_format = "0"
        else:
            ws[f"F{row_num}"] = None

        perlu_merah_tpp = bool(rec.get("NA_UNCERTAIN_TPP_RED")) and float(rec["AMOUNTS_BY_COL"].get("G", 0.0) or 0.0) > 0.0

        for col_letter in KOD_COLUMNS:
            val = rec["AMOUNTS_BY_COL"].get(col_letter, 0.0)
            cell_kod = ws[f"{col_letter}{row_num}"]
            cell_kod.value = val
            cell_kod.number_format = "#,##0.00"
            base_f = cell_kod.font
            fname = base_f.name if base_f and base_f.name else "Arial"
            fsize = base_f.size if base_f and base_f.size else 10
            if col_letter == "G" and perlu_merah_tpp:
                # Merahkan teks nilai amaun TPP (Lajur G) pada baris No. Resit terlibat supaya pengguna boleh terus adjust nilai TPP
                cell_kod.font = Font(
                    name=fname,
                    size=fsize,
                    bold=True,
                    italic=bool(base_f and base_f.italic),
                    color="FF0000",
                )
            elif self._sel_fon_merah(cell_kod):
                # Pastikan sel biasa tidak mewarisi warna merah daripada baris templat sebelumnya
                cell_kod.font = Font(
                    name=fname,
                    size=fsize,
                    bold=bool(base_f and base_f.bold),
                    italic=bool(base_f and base_f.italic),
                    color="000000",
                )

        ws[f"O{row_num}"] = f"=SUM(G{row_num}:N{row_num})"
        ws[f"O{row_num}"].number_format = "#,##0.00"
        cat_final = (rec.get("CATATAN") or "").strip()
        if not cat_final:
            k_amt = float(rec.get("AMOUNTS_BY_COL", {}).get("K", 0.0) or 0.0)
            l_amt = float(rec.get("AMOUNTS_BY_COL", {}).get("L", 0.0) or 0.0)
            if k_amt > 0 and l_amt > 0:
                cat_final = "PULANGAN BALIK TAHUN SEMASA - DALAM NEGARA (KOD B0441101) & LUAR NEGARA (KOD B0441201)"
            elif k_amt > 0:
                cat_final = "PULANGAN BALIK TAHUN SEMASA - DALAM NEGARA (KOD B0441101)"
            elif l_amt > 0:
                cat_final = "PULANGAN BALIK TAHUN SEMASA - LUAR NEGARA (KOD B0441201)"
        ws[f"P{row_num}"] = cat_final if cat_final else None

        if "SALAH KODING" in (rec["CATATAN"] or ""):
            for col_idx in range(1, 17):
                ws.cell(row=row_num, column=col_idx).fill = yellow_fill

    def jalankan_eksport(self, folder_pdf, excel_path, target_sheet, tahun_sasaran, hari_sasaran, tarikh_sasaran_str):
        try:
            semua_pdf = sorted([f for f in os.listdir(folder_pdf) if f.lower().endswith(".pdf")])
            if not semua_pdf:
                self.log("[INFO] Tiada fail PDF dijumpai dalam folder PDF yang dipilih.")
                self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
                self.root.after(0, lambda: messagebox.showinfo("Tiada PDF", "Tiada fail PDF dijumpai di dalam folder PDF yang dipilih."))
                return

            rekod_sejarah = muat_rekod_fail()
            fail_berubah = []
            fail_lama = []

            for pdf_file in semua_pdf:
                full_path = os.path.join(folder_pdf, pdf_file)
                stat = os.stat(full_path)
                kunci_fail = f"{tarikh_sasaran_str}|{os.path.normcase(full_path)}"
                info_lama = rekod_sejarah.get(kunci_fail)

                if (
                    info_lama is None
                    or info_lama.get("size") != stat.st_size
                    or abs(info_lama.get("mtime", 0) - stat.st_mtime) > 1.0
                ):
                    fail_berubah.append(pdf_file)
                else:
                    fail_lama.append(pdf_file)

            self.log(f"Sumber PDF     : {folder_pdf}")
            self.log(f"Destinasi      : {excel_path} [{target_sheet}]")
            self.log(f"Tarikh Sasaran : {tarikh_sasaran_str} (Hanya resit bertarikh ini akan diproses)")
            self.log(f"Status Folder  : {len(fail_berubah)} fail PDF baharu/diubah suai, {len(fail_lama)} fail sudah diimbas.\n")

            if fail_berubah:
                senarai_papar = "\n".join(f"  • {f}" for f in fail_berubah[:8])
                if len(fail_berubah) > 8:
                    senarai_papar += f"\n  ... dan {len(fail_berubah) - 8} lagi fail."
                sahkan_mula = self.tanya_pengesahan_sync(
                    "yesno",
                    "Perubahan Fail PDF Dikesan",
                    f"Tarikh Sasaran Disetkan : {tarikh_sasaran_str}\n"
                    f"Dikesan {len(fail_berubah)} fail PDF baharu / dikemas kini dalam Folder Input:\n\n"
                    f"{senarai_papar}\n\n"
                    f"Adakah anda mahu meneruskan imbasan bagi resit bertarikh {tarikh_sasaran_str} sahaja?",
                )
                if not sahkan_mula:
                    self.log("[DIBATALKAN] Proses automasi dibatalkan oleh pengguna.")
                    self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
                    return
                pdf_untuk_proses = fail_berubah
            else:
                imbas_semula = self.tanya_pengesahan_sync(
                    "yesno",
                    "Tiada Fail PDF Baharu Dikesan",
                    f"Semua {len(semua_pdf)} fail PDF dalam Folder Input telah diimbas untuk tarikh {tarikh_sasaran_str} sebelum ini.\n\n"
                    f"Adakah anda masih mahu mengimbas semula semua fail PDF bagi tarikh {tarikh_sasaran_str}?",
                )
                if not imbas_semula:
                    self.log("[INFO] Tiada perubahan fail PDF. Proses dihentikan atas pilihan pengguna.")
                    self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
                    return
                pdf_untuk_proses = semua_pdf

            pdf_untuk_proses.sort(key=lambda f: os.path.getmtime(os.path.join(folder_pdf, f)))

            records_by_resit = {}
            pendua_dalam_pdf = []
            bil_dilangkau_tarikh = 0
            notifikasi_na = []
            amaran_na_manual_semua = []
            tarikh_trx_terlibat_semua = []
            total_files = len(pdf_untuk_proses)

            for idx, pdf_file in enumerate(pdf_untuk_proses, start=1):
                full_path = os.path.join(folder_pdf, pdf_file)
                st_pdf = os.stat(full_path)
                mtime = st_pdf.st_mtime
                cached_pages = muat_cache_pdf(full_path, st_pdf)

                if cached_pages is not None:
                    self.log(f"[{idx}/{total_files}] Memuatkan cache OCR pantas: {pdf_file} ({len(cached_pages)} hlm.)")
                    pages_data = [
                        {
                            "page_num": cp.get("page_num", p_i + 1),
                            "text": cp.get("text") or "",
                            "img": None,
                        }
                        for p_i, cp in enumerate(cached_pages)
                    ]
                else:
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
                    simpan_cache_pdf(full_path, st_pdf, pages_data)

                report_mode, pdf_full_upper = detect_pdf_context(pages_data)

                # --- FASA 1 (BLOK 1 UTAMA: TARIKH RESIT & BLOK 3: MEDIUM PEMBAYARAN) ---
                # Ekstrak semua resit Kew. 38E terlebih dahulu berpaksikan TARIKH RESIT sebagai ID Utama
                resit_halaman_ini = []
                semua_tarikh_resit_pdf = set()
                halaman_jadual_memo = []

                for pdata in pages_data:
                    pnum = pdata["page_num"]
                    teks_hlm_upper = (pdata.get("text") or "").upper()
                    jenis_hal = klasifikasi_halaman_pdf(teks_hlm_upper)

                    if jenis_hal == "JADUAL_PECAHAN":
                        halaman_jadual_memo.append(pdata)
                        continue

                    parsed = parse_kew38e_receipt(
                        f"{pdf_file} [Hlm.{pnum}]",
                        pdata["text"],
                        pdata["img"],
                        report_mode,
                        pdf_full_upper,
                        file_mtime=mtime,
                        tahun_lalai=tahun_sasaran,
                    )
                    pdata["img"] = None
                    if not parsed:
                        self.log(f"    [INFO] Halaman {pnum} bukan Resit Kew. 38E / tiada No. Resit (dilangkau).")
                        continue

                    if parsed.get("TARIKH"):
                        semua_tarikh_resit_pdf.add(parsed["TARIKH"])

                    if not self._tarikh_sepadan(parsed["TARIKH"], tahun_sasaran, target_sheet, hari_sasaran):
                        bil_dilangkau_tarikh += 1
                        self.log(
                            f"    [LANGKAU TARIKH] Halaman {pnum}: {parsed['NO_RESIT']} "
                            f"bertarikh '{parsed['TARIKH']}' (bukan {tarikh_sasaran_str})."
                        )
                        continue

                    no_res = parsed["NO_RESIT"]
                    resit_halaman_ini.append(parsed)
                    if no_res in records_by_resit:
                        pendua_dalam_pdf.append(no_res)
                        if parsed["FILE_MTIME"] >= records_by_resit[no_res]["FILE_MTIME"]:
                            records_by_resit[no_res] = parsed
                    else:
                        records_by_resit[no_res] = parsed

                # Jika fail PDF ini langsung TIADA resit bagi TARIKH RESIT sasaran, jangan campurkan
                # tarikh transaksi atau N/A daripada PDF ini ke dalam kumpulan TARIKH RESIT sasaran.
                if not resit_halaman_ini:
                    for p_j in halaman_jadual_memo:
                        p_j["img"] = None
                    self.root.after(0, lambda v=(idx / total_files) * 75: self.progress.configure(value=v))
                    continue

                # --- FASA 2 (BLOK 2: TARIKH TRANSAKSI TERLIBAT PADA SET DOKUMEN YANG SEPADAN) ---
                tarikh_resit_unik_pdf = sorted({r["TARIKH"] for r in resit_halaman_ini if r.get("TARIKH")})
                medium_unik_pdf = sorted({r["MODE_BAYARAN"] for r in resit_halaman_ini if r.get("MODE_BAYARAN")})
                tarikh_trx_pdf = []

                for pdata in pages_data:
                    j_hal = klasifikasi_halaman_pdf((pdata.get("text") or "").upper())
                    if j_hal in ("JADUAL_PECAHAN", "DOKUMEN_SOKONGAN"):
                        for t_x in ekstrak_tarikh_transaksi_terlibat(
                            pdata.get("text") or "",
                            tahun_sasaran=tahun_sasaran,
                            tarikh_resit_dikecualikan=semua_tarikh_resit_pdf,
                        ):
                            if t_x not in tarikh_trx_pdf:
                                tarikh_trx_pdf.append(t_x)

                for p_j in halaman_jadual_memo:
                    pnum_j = p_j["page_num"]
                    t_trx_hlm = ekstrak_tarikh_transaksi_terlibat(
                        p_j.get("text") or "",
                        tahun_sasaran=tahun_sasaran,
                        tarikh_resit_dikecualikan=semua_tarikh_resit_pdf,
                    )
                    self.log(
                        f"    [2. MEMO JADUAL Hlm.{pnum_j}] TARIKH TRANSAKSI TERLIBAT: {', '.join(t_trx_hlm) if t_trx_hlm else '-'} "
                        f"-> Rujukan TARIKH RESIT: {', '.join(tarikh_resit_unik_pdf)} | MEDIUM: {', '.join(medium_unik_pdf)}"
                    )

                if tarikh_trx_pdf:
                    for t_item in tarikh_trx_pdf:
                        if t_item not in tarikh_trx_terlibat_semua:
                            tarikh_trx_terlibat_semua.append(t_item)
                    tarikh_trx_terlibat_semua.sort(key=lambda d_s: tuple(reversed(d_s.split("."))))

                self.log(
                    "    [STRUKTUR 3 BLOK] "
                    + bina_ringkasan_3_blok(
                        ", ".join(tarikh_resit_unik_pdf) if tarikh_resit_unik_pdf else tarikh_sasaran_str,
                        tarikh_trx_pdf,
                        medium_unik_pdf,
                    ),
                    "info_na",
                )

                # --- FASA 3 (PENJEJAKAN N/A MENGIKUT 3 BLOK + LOGIKAL FALLBACK KEY-IN MANUAL) ---
                peta_na_pdf, manual_na_pdf = ekstrak_peta_na_pecahan_kredit(
                    pages_data,
                    log_fn=self.log,
                    nama_fail_pdf=pdf_file,
                )
                for p_j in halaman_jadual_memo:
                    p_j["img"] = None

                # Semakan Logikal Tambahan: Jika PDF mempunyai resit induk BANK ISLAM (BIMB836/BIMB858, NO_KP tiada),
                # ada halaman bukan resit (memo/sokongan), tetapi TIADA langsung halaman Jadual Pecahan dapat dibaca
                # (contoh: imej jadual emel terlalu berbintik/halftone sehingga OCR gagal mengecam jadual),
                # keluarkan notifikasi supaya pengguna menyemak & key-in manual jika terdapat nilai N/A.
                resit_induk_bimb_pdf = [
                    r for r in resit_halaman_ini
                    if r.get("MODE_BAYARAN") in ("BIMB836", "BIMB858") and r.get("NO_KP") is None
                ]
                ada_halaman_lain = len(pages_data) > len(resit_halaman_ini)
                if resit_induk_bimb_pdf and ada_halaman_lain and not halaman_jadual_memo and not peta_na_pdf and not manual_na_pdf:
                    sal_bimb = sorted({r["MODE_BAYARAN"] for r in resit_induk_bimb_pdf})
                    no_res_bimb = ", ".join(r["NO_RESIT"] for r in resit_induk_bimb_pdf)
                    sebab_kabur = (
                        f"Resit induk {', '.join(sal_bimb)} ({no_res_bimb}) dikesan dalam '{pdf_file}', tetapi halaman "
                        f"Jadual Pecahan/Memo tidak dapat dibaca dengan jelas oleh OCR (kemungkinan imbasan kabur/berbintik). "
                        f"Jika jadual asal mempunyai nilai 'N/A', sila key-in manual di Excel (Lajur N & laras Lajur G TPP)."
                    )
                    manual_na_pdf.append({
                        "pdf": pdf_file,
                        "page": "-",
                        "saluran": sal_bimb,
                        "sebab": sebab_kabur,
                        "petikan": "(Halaman jadual/memo kabur atau beresolusi rendah)",
                    })
                    self.log(f"    [PERLU KEY-IN MANUAL N/A] {sebab_kabur}", "amaran_kuning")

                # Lampirkan nombor resit & tandakan merah semua teks nilai amaun TPP pada baris No. Resit terlibat apabila #N/A / N/A tidak dapat dipastikan nilainya
                for m_alert in manual_na_pdf:
                    sal_sasaran = [
                        s for s in m_alert.get("saluran", [])
                        if round(float(peta_na_pdf.get(s, 0.0) or 0.0), 2) <= 0.0
                    ]
                    if m_alert.get("saluran") and not sal_sasaran:
                        # Saluran pada amaran ini sudah berjaya dilaras automatik daripada halaman lain yang jelas dalam PDF sama
                        continue

                    # Hadkan penandaan merah TPP HANYA kepada saluran bank yang terlibat pada jadual #N/A (BIMB836 / BIMB858),
                    # supaya resit agensi/bank lain seperti POS atau CIMB tidak turut dimerahkan secara salah.
                    sal_bank_na = sal_sasaran if sal_sasaran else ["BIMB836", "BIMB858"]
                    imej_resit_calon = [
                        r for r in resit_halaman_ini
                        if r.get("MODE_BAYARAN") in sal_bank_na
                        and r.get("NO_KP") is None
                        and float(r.get("AMOUNTS_BY_COL", {}).get("G", 0.0) or 0.0) > 0.0
                    ]
                    if not imej_resit_calon:
                        imej_resit_calon = [
                            r for r in resit_halaman_ini
                            if r.get("MODE_BAYARAN") in sal_bank_na
                            and float(r.get("AMOUNTS_BY_COL", {}).get("G", 0.0) or 0.0) > 0.0
                        ]

                    calon_sal = []
                    for r_cal in imej_resit_calon:
                        nr_cal = r_cal["NO_RESIT"]
                        if nr_cal not in calon_sal:
                            calon_sal.append(nr_cal)
                        rec_master = records_by_resit.get(nr_cal, r_cal)
                        rec_master["NA_UNCERTAIN_TPP_RED"] = True
                        r_cal["NA_UNCERTAIN_TPP_RED"] = True

                    m_alert["saluran"] = sal_sasaran or m_alert.get("saluran", [])
                    m_alert["tarikh_resit"] = ", ".join(tarikh_resit_unik_pdf) if tarikh_resit_unik_pdf else tarikh_sasaran_str
                    m_alert["calon_resit"] = calon_sal
                    amaran_na_manual_semua.append(m_alert)

                if peta_na_pdf:
                    self.log(
                        f"    [NOTIFIKASI LINE N/A] Jadual Pecahan mengesan N/A: {peta_na_pdf} "
                        f"| TARIKH RESIT: {', '.join(tarikh_resit_unik_pdf)} "
                        f"| TARIKH TRANSAKSI: {', '.join(tarikh_trx_pdf) if tarikh_trx_pdf else '-'} "
                        f"| MEDIUM: {', '.join(medium_unik_pdf)}",
                        "info_na",
                    )

                for sal, val_na in peta_na_pdf.items():
                    if val_na <= 0 or not resit_halaman_ini:
                        continue
                    # Utamakan resit induk bagi MEDIUM PEMBAYARAN berkaitan (NO_KP tiada) dengan G (TPP) >= val_na
                    calon_resit = [
                        r for r in resit_halaman_ini
                        if r["MODE_BAYARAN"] == sal
                        and r.get("NO_KP") is None
                        and r["AMOUNTS_BY_COL"].get("G", 0.0) >= val_na
                    ]
                    if not calon_resit:
                        calon_resit = [
                            r for r in resit_halaman_ini
                            if r["MODE_BAYARAN"] == sal and r["AMOUNTS_BY_COL"].get("G", 0.0) >= val_na
                        ]
                    if calon_resit:
                        target_rec = records_by_resit.get(calon_resit[0]["NO_RESIT"], calon_resit[0])
                        tpp_sebelum = round(float(target_rec["AMOUNTS_BY_COL"].get("G", 0.0)), 2)
                        imbangkan_na_ke_lajur_n(target_rec, val_na)
                        tpp_selepas = round(float(target_rec["AMOUNTS_BY_COL"].get("G", 0.0)), 2)
                        na_masuk = round(float(target_rec.get("NA_APPLIED", 0.0)), 2)

                        info_baris = (
                            f"TARIKH RESIT {target_rec['TARIKH']} | MEDIUM {sal} | Resit {target_rec['NO_RESIT']} | "
                            f"N/A (Lajur N): +RM {na_masuk:,.2f} | "
                            f"TPP (Lajur G): RM {tpp_sebelum:,.2f} -> RM {tpp_selepas:,.2f}"
                        )
                        notifikasi_na.append(info_baris)
                        self.log(f"    [NOTIFIKASI N/A BALANCING] {info_baris}", "info_na")

                self.root.after(0, lambda v=(idx / total_files) * 75: self.progress.configure(value=v))

            if not records_by_resit:
                self.log(f"\n[INFO] Tiada resit bertarikh \'{tarikh_sasaran_str}\' dijumpai (Dilangkau tarikh lain: {bil_dilangkau_tarikh}).")
                self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
                self.root.after(0, lambda: messagebox.showwarning(
                    "Tiada Resit Sepadan Tarikh",
                    f"Tiada resit rasmi Kew. 38E yang bertarikh \'{tarikh_sasaran_str}\' dijumpai dalam fail PDF tersebut.\n"
                    f"(Sebanyak {bil_dilangkau_tarikh} halaman resit bertarikh lain telah dilangkau).",
                ))
                return

            records = sorted(records_by_resit.values(), key=lambda r: r["NO_RESIT"])

            try:
                wb = load_workbook(excel_path)
            except PermissionError:
                self.log("\n[RALAT] Fail Excel sedang dibuka! Sila tutup Excel dan cuba lagi.")
                self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
                self.root.after(0, lambda: messagebox.showerror(
                    "Fail Excel Sedang Dibuka",
                    f"Fail \'{os.path.basename(excel_path)}\' sedang dibuka di Microsoft Excel.\n\nSila tutup fail Excel tersebut dahulu dan klik \'Mula Eksport\' semula.",
                ))
                return

            actual_sheet = self._cari_helaian_sepadan(wb, target_sheet)
            if not actual_sheet:
                self.log(f"\n[RALAT] Helaian \'{target_sheet}\' tidak wujud dalam fail Excel.")
                self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
                self.root.after(0, lambda: messagebox.showerror("Helaian Tidak Wujud", f"Helaian \'{target_sheet}\' tidak dijumpai dalam fail Excel."))
                return

            ws = wb[actual_sheet]
            hdr_row = self._kesan_baris_pengepala(ws)
            data_start_row = hdr_row + 1

            sedia_ada_map = {}
            next_row = data_start_row
            first_existing_bil = ws.cell(row=data_start_row, column=1).value
            has_existing_data = (
                ws.cell(row=data_start_row, column=2).value is not None
                or ws.cell(row=data_start_row, column=3).value is not None
            )
            start_bil_anchor = (
                int(first_existing_bil)
                if (has_existing_data and isinstance(first_existing_bil, (int, float)) and int(first_existing_bil) == 1)
                else DEFAULT_START_BIL
            )
            last_bil = start_bil_anchor - 1

            while ws.cell(row=next_row, column=2).value is not None or ws.cell(row=next_row, column=3).value is not None:
                last_bil += 1
                ws.cell(row=next_row, column=1, value=last_bil)
                tarikh_val = str(ws.cell(row=next_row, column=2).value or "").strip()
                resit_val = str(ws.cell(row=next_row, column=3).value or "").strip()
                if resit_val:
                    sedia_ada_map[resit_val] = (next_row, tarikh_val)
                next_row += 1

            baris_rujukan_gaya = self._cari_baris_gaya_bersih(ws, next_row, min_data_row=data_start_row)

            senarai_pendua = [r for r in records if r["NO_RESIT"] in sedia_ada_map]
            senarai_baharu = [r for r in records if r["NO_RESIT"] not in sedia_ada_map]

            tindakan_pendua = False
            if senarai_pendua or pendua_dalam_pdf:
                contoh_pendua = "\n".join(
                    f"  • {r['NO_RESIT']} (Tarikh: {r['TARIKH']} | Fail: {r['SOURCE']})"
                    for r in senarai_pendua[:6]
                )
                if not contoh_pendua and pendua_dalam_pdf:
                    contoh_pendua = "\n".join(f"  • {nr} (pendua antara fail PDF)" for nr in set(pendua_dalam_pdf[:6]))

                pilihan = self.tanya_pengesahan_sync(
                    "yesnocancel",
                    "Pengesahan Rekod Pendua (Duplicate)",
                    f"Dikesan {len(senarai_pendua)} rekod resit bertarikh {tarikh_sasaran_str} yang SUDAH WUJUD dalam helaian \'{target_sheet}\':\n\n"
                    f"{contoh_pendua}\n\n"
                    f"• Klik [Yes] untuk MENGEMAS KINI baris sedia ada menggunakan data daripada fail PDF terkini.\n"
                    f"• Klik [No] untuk MENGABAIKAN rekod pendua dan hanya masukkan {len(senarai_baharu)} resit baharu.\n"
                    f"• Klik [Cancel] untuk membatalkan operasi.",
                )
                if pilihan is None:
                    self.log("[DIBATALKAN] Operasi dibatalkan semasa semakan pendua.")
                    self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
                    return
                tindakan_pendua = bool(pilihan)

            yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            bil_dikemaskini = 0
            bil_ditambah = 0
            amaran_kp = []
            amaran_salah_koding = []

            def _catat_semakan_baris(row_idx, rec_item):
                digits_kp = _semak_no_kp_bukan_12_digit(rec_item.get("NO_KP"))
                if digits_kp is not None:
                    amaran_kp.append({
                        "row": row_idx,
                        "no_resit": rec_item["NO_RESIT"],
                        "tarikh": rec_item["TARIKH"],
                        "nama": rec_item["NAMA_PEMBAYAR"],
                        "kp": digits_kp,
                        "len": len(digits_kp),
                    })
                if "SALAH KODING" in (rec_item.get("CATATAN") or ""):
                    amaran_salah_koding.append({
                        "row": row_idx,
                        "no_resit": rec_item["NO_RESIT"],
                        "tarikh": rec_item["TARIKH"],
                        "nama": rec_item["NAMA_PEMBAYAR"],
                        "etb_val": rec_item["AMOUNTS_BY_COL"].get("I", 0.0),
                        "catatan": rec_item["CATATAN"],
                    })

            records_untuk_ditulis = []
            set_resit_semasa = {r["NO_RESIT"] for r in records}
            if tindakan_pendua and senarai_pendua:
                # Padam hanya baris sedia ada bagi TARIKH RESIT sasaran atau No. Resit yang dikemas kini dalam larian ini
                baris_dipadam = []
                for r_scan in range(data_start_row, next_row):
                    dt_cell = str(ws.cell(row=r_scan, column=2).value or "").strip()
                    res_cell = str(ws.cell(row=r_scan, column=3).value or "").strip()
                    if self._tarikh_sepadan(dt_cell, tahun_sasaran, target_sheet, hari_sasaran) or res_cell in set_resit_semasa:
                        baris_dipadam.append(r_scan)

                for r_del in sorted(baris_dipadam, reverse=True):
                    ws.delete_rows(r_del, 1)

                if baris_dipadam:
                    self.log(
                        f"  🗑 PADAM {len(baris_dipadam)} baris lama bagi TARIKH RESIT {tarikh_sasaran_str} "
                        f"sebelum menulis semula data baharu terformat."
                    )

                # Susun semula BIL bermula 1 secara berurutan dan kemas kini formula =SUM(G:N) bagi baris sedia ada
                next_row = data_start_row
                last_bil = DEFAULT_START_BIL - 1
                while ws.cell(row=next_row, column=2).value is not None or ws.cell(row=next_row, column=3).value is not None:
                    last_bil += 1
                    ws.cell(row=next_row, column=1, value=last_bil)
                    ws[f"O{next_row}"] = f"=SUM(G{next_row}:N{next_row})"
                    ws[f"O{next_row}"].number_format = "#,##0.00"
                    next_row += 1

                baris_rujukan_gaya = self._cari_baris_gaya_bersih(ws, next_row, min_data_row=data_start_row)
                records_untuk_ditulis = records
                bil_dikemaskini = len(senarai_pendua)
            else:
                if senarai_pendua:
                    self.log(f"  [LANGKAU] {len(senarai_pendua)} rekod pendua dikekalkan tanpa perubahan.")
                records_untuk_ditulis = senarai_baharu

            for idx, rec in enumerate(records_untuk_ditulis):
                row_num = next_row + idx
                # Sentiasa tulis nombor BIL berurutan (1, 2, 3...) dan timpa sebarang sisa BIL lama pada baris templat kosong
                bil_baru = last_bil + idx + 1
                self._tulis_baris_excel(
                    ws,
                    row_num,
                    rec,
                    yellow_fill,
                    bil_val=bil_baru,
                    template_row=baris_rujukan_gaya,
                    min_data_row=data_start_row,
                )
                _catat_semakan_baris(row_num, rec)
                is_updated_row = bool(tindakan_pendua and rec["NO_RESIT"] in sedia_ada_map)
                if not is_updated_row:
                    bil_ditambah += 1
                tag_aksi = "↻ OVERWRITE" if is_updated_row else "✔ BAHARU"
                ringkasan_kol = [
                    f"{c}:{rec['AMOUNTS_BY_COL'][c]:,.2f}"
                    for c in KOD_COLUMNS
                    if rec["AMOUNTS_BY_COL"].get(c, 0.0) > 0
                ]
                tpp_val_baris = float(rec["AMOUNTS_BY_COL"].get("G", 0.0) or 0.0)
                adalah_tpp_merah = bool(rec.get("NA_UNCERTAIN_TPP_RED")) and tpp_val_baris > 0.0
                nota_tpp_merah = f" [TPP MERAH - SILA ADJUST #N/A: RM {tpp_val_baris:,.2f}]" if adalah_tpp_merah else ""
                sub_merah = [f"G:{tpp_val_baris:,.2f}", nota_tpp_merah.strip()]
                if adalah_tpp_merah and round(float(rec["AMOUNT_TOTAL"]), 2) == round(tpp_val_baris, 2):
                    sub_merah.append(f"RM {rec['AMOUNT_TOTAL']:,.2f}")
                self.log(
                    f"  {tag_aksi} Baris {row_num} (BIL {ws[f'A{row_num}'].value}): {rec['TARIKH']} | {rec['NO_RESIT']} | "
                    f"{rec['MODE_BAYARAN']} | {rec['NAMA_PEMBAYAR']} | RM {rec['AMOUNT_TOTAL']:,.2f} "
                    f"[{' + '.join(ringkasan_kol)}]{nota_tpp_merah}",
                    subteks_merah=sub_merah if adalah_tpp_merah else None,
                )

            last_written_row = next_row + max(0, len(records_untuk_ditulis) - 1)
            # Bersihkan sisa BIL tanpa data pada baris kosong di bawah jadual supaya helaian kemas
            for r_tail in range(last_written_row + 1, ws.max_row + 1):
                if ws.cell(row=r_tail, column=2).value is None and ws.cell(row=r_tail, column=3).value is None:
                    if ws.cell(row=r_tail, column=1).value is not None:
                        ws.cell(row=r_tail, column=1).value = None

            # Auto-laras julat SUBTOTAL(109, ...) pada baris atas supaya tidak terpotong apabila rekod melebihi 185/231 baris
            self._kemaskini_julat_subtotal(ws, hdr_row, last_written_row)

            # Semak sela (gap) jujukan nombor siri resit (R302xxx) dalam helaian bulan semasa sebagai makluman audit
            senarai_siri_sheet = []
            for r_siri in range(data_start_row, ws.max_row + 1):
                nr_s = str(ws.cell(row=r_siri, column=3).value or "").strip()
                dt_s = str(ws.cell(row=r_siri, column=2).value or "").strip()
                m_siri = re.search(r"R(\d{6})$", nr_s)
                if m_siri:
                    senarai_siri_sheet.append((int(m_siri.group(1)), nr_s, dt_s))
            senarai_siri_sheet.sort(key=lambda x: x[0])
            sela_resit_dikesan = []
            for i_s in range(1, len(senarai_siri_sheet)):
                prev_no, prev_str, prev_dt = senarai_siri_sheet[i_s - 1]
                cur_no, cur_str, cur_dt = senarai_siri_sheet[i_s]
                if cur_no - prev_no > 1:
                    sela_resit_dikesan.append(
                        f"{prev_str} ({prev_dt}) -> {cur_str} ({cur_dt}) [sela {cur_no - prev_no - 1} no. resit]"
                    )
            if sela_resit_dikesan:
                self.log("\n[MAKLUMAN SELA SIRI NO. RESIT DALAM HELAIAN INI]:", "info_na")
                for s_gap in sela_resit_dikesan[:8]:
                    self.log(f"  • {s_gap}", "info_na")

            wb.save(excel_path)

            wb_check = load_workbook(excel_path, data_only=False)
            ws_check = wb_check[actual_sheet]
            tpp_terkumpul_akhir = 0.0
            na_terkumpul_akhir = 0.0
            for r_chk in range(data_start_row, ws_check.max_row + 1):
                if ws_check.cell(row=r_chk, column=2).value is not None or ws_check.cell(row=r_chk, column=3).value is not None:
                    val_g = ws_check.cell(row=r_chk, column=7).value
                    val_n = ws_check.cell(row=r_chk, column=14).value
                    if isinstance(val_g, (int, float)):
                        tpp_terkumpul_akhir = round(tpp_terkumpul_akhir + float(val_g), 2)
                    if isinstance(val_n, (int, float)):
                        na_terkumpul_akhir = round(na_terkumpul_akhir + float(val_n), 2)
            wb_check.close()

            jumlah_na_dilaras = round(sum(float(r.get("NA_APPLIED", 0.0)) for r in records), 2)
            tpp_terkumpul_asal = round(tpp_terkumpul_akhir + jumlah_na_dilaras, 2)

            for pdf_file in pdf_untuk_proses:
                full_path = os.path.join(folder_pdf, pdf_file)
                if os.path.exists(full_path):
                    st = os.stat(full_path)
                    kunci_fail = f"{tarikh_sasaran_str}|{os.path.normcase(full_path)}"
                    rekod_sejarah[kunci_fail] = {
                        "size": st.st_size,
                        "mtime": st.st_mtime,
                        "last_processed": datetime.now().isoformat(),
                    }
            simpan_rekod_fail(rekod_sejarah)

            self.root.after(0, lambda: self.progress.configure(value=100))
            self.log(f"\n[SELESAI] Tarikh {tarikh_sasaran_str}: {bil_ditambah} baharu ditambah, {bil_dikemaskini} pendua dikemas kini!")

            if notifikasi_na or jumlah_na_dilaras > 0:
                self.log("\n======================================================================", "info_na")
                self.log("NOTIFIKASI BARIS \'N/A\' & PELARASAN TERKUMPUL TPP (KOD A0452103):", "info_na")
                for n_item in notifikasi_na:
                    self.log(f"  • {n_item}", "info_na")
                self.log(
                    f"  -> Jumlah N/A Dipindahkan ke Lajur N : RM {jumlah_na_dilaras:,.2f} "
                    f"(Terkumpul Lajur N: RM {na_terkumpul_akhir:,.2f})",
                    "info_na",
                )
                self.log(
                    f"  -> Jumlah Terkumpul TPP (KOD A0452103) Asal : RM {tpp_terkumpul_asal:,.2f}",
                    "info_na",
                )
                self.log(
                    f"  -> Jumlah Terkumpul TPP (KOD A0452103) Di-Adjust: RM {tpp_terkumpul_akhir:,.2f} "
                    f"(-RM {jumlah_na_dilaras:,.2f} balancing)",
                    "info_na",
                )
                self.log("======================================================================", "info_na")

            senarai_resit_tpp_merah_popup = []
            if amaran_na_manual_semua:
                # Cari baris sebenar & amaun TPP bagi resit induk berkaitan dalam helaian Excel
                peta_resit_ke_baris = {}
                peta_resit_ke_tpp = {}
                for r_idx_excel in range(data_start_row, ws.max_row + 1):
                    nr_cell = str(ws.cell(row=r_idx_excel, column=3).value or "").strip()
                    if nr_cell:
                        peta_resit_ke_baris[nr_cell] = r_idx_excel
                        val_g_cell = ws.cell(row=r_idx_excel, column=7).value
                        if isinstance(val_g_cell, (int, float)):
                            peta_resit_ke_tpp[nr_cell] = round(float(val_g_cell), 2)

                self.log("\n======================================================================", "amaran_kuning")
                self.log(
                    f"PERHATIAN: #N/A / N/A TIDAK PASTI NILAINYA — TEKS AMAUN TPP DIMERAHKAN ({len(amaran_na_manual_semua)} JADUAL):",
                    "amaran_kuning",
                )
                ringkasan_baris_banner = []
                resit_merah_unik = []
                for item_m in amaran_na_manual_semua:
                    info_baris_excel = []
                    sub_merah_item = []
                    for nr in item_m.get("calon_resit", []):
                        tpp_semasa_nr = peta_resit_ke_tpp.get(
                            nr,
                            round(float(records_by_resit.get(nr, {}).get("AMOUNTS_BY_COL", {}).get("G", 0.0) or 0.0), 2),
                        )
                        tpp_str_nr = f"RM {tpp_semasa_nr:,.2f}"
                        sub_merah_item.append(tpp_str_nr)
                        if nr in peta_resit_ke_baris:
                            butir_nr = f"{nr} (Baris {peta_resit_ke_baris[nr]}, Lajur G TPP MERAH: {tpp_str_nr})"
                        else:
                            butir_nr = f"{nr} (Lajur G TPP MERAH: {tpp_str_nr})"
                        info_baris_excel.append(butir_nr)
                        if nr not in resit_merah_unik:
                            resit_merah_unik.append(nr)
                            senarai_resit_tpp_merah_popup.append(f"  - [TPP MERAH] Resit {butir_nr}")

                    ruj_excel_str = ", ".join(info_baris_excel) if info_baris_excel else f"Helaian {target_sheet} ({tarikh_sasaran_str})"
                    if ruj_excel_str not in ringkasan_baris_banner:
                        ringkasan_baris_banner.append(ruj_excel_str)
                    self.log(f"  ⚠ Fail PDF : {item_m['pdf']} (Hlm. {item_m['page']})", "amaran_kuning")
                    self.log(f"    Sebab    : {item_m['sebab']}", "amaran_kuning")
                    self.log(
                        f"    Tindakan : Amaun TPP pada {ruj_excel_str} telah DIMERAHKAN di Excel. "
                        f"Sila masukkan nilai #N/A di Lajur N & betulkan (adjust) nilai TPP merah di Lajur G.",
                        "amaran_kuning",
                        subteks_merah=sub_merah_item,
                    )
                self.log("======================================================================", "amaran_kuning")

                teks_banner_menu = (
                    f"⚠ #N/A TIDAK PASTI NILAINYA ({tarikh_sasaran_str} - {target_sheet}): "
                    f"Teks nilai amaun TPP telah DIMERAHKAN di Excel pada {'; '.join(ringkasan_baris_banner)}. "
                    f"Sila buka Excel, key-in nilai N/A di Lajur N & betulkan nilai TPP merah di Lajur G."
                )
                self._set_notis_na_menu_utama(teks_banner_menu)
            else:
                self._set_notis_na_menu_utama("")

            if amaran_salah_koding:
                self.log("\n======================================================================", "amaran_kuning")
                self.log(f"ALERT SALAH KODING GR (H0176103) / ETB (0181101) ({len(amaran_salah_koding)} REKOD):", "amaran_kuning")
                for item in amaran_salah_koding:
                    self.log(
                        f"  ! Baris {item['row']} | Resit: {item['no_resit']} | Tarikh: {item['tarikh']} | "
                        f"Nama: {item['nama']} | Amaun di ETB (I): RM {item['etb_val']:,.2f} (GR H=0.00)",
                        "amaran_kuning",
                    )
                self.log("======================================================================", "amaran_kuning")

            if amaran_kp:
                self.log("\n======================================================================", "amaran_merah")
                self.log(f"AMARAN NO. KAD PENGENALAN BUKAN 12 DIGIT ({len(amaran_kp)} REKOD) - SILA SEMAK:", "amaran_merah")
                for item in amaran_kp:
                    status_panjang = "KURANG" if item["len"] < 12 else "TERLEBIH"
                    self.log(
                        f"  ! Baris {item['row']} | Resit: {item['no_resit']} | Tarikh: {item['tarikh']} | "
                        f"Nama: {item['nama']} | No. KP: {item['kp']} ({item['len']} digit - {status_panjang} dari 12 digit)",
                        "amaran_merah",
                    )
                self.log("======================================================================", "amaran_merah")

            medium_terlibat = sorted({str(r.get("MODE_BAYARAN") or "").strip() for r in records if str(r.get("MODE_BAYARAN") or "").strip()})
            self.log("\n" + bina_ringkasan_3_blok(tarikh_sasaran_str, tarikh_trx_terlibat_semua, medium_terlibat), "info_na")
            jadual_ringkasan = bina_jadual_ringkasan_teks(
                tarikh_sasaran_str=tarikh_sasaran_str,
                target_sheet=target_sheet,
                tarikh_trx_senarai=tarikh_trx_terlibat_semua,
                records_list=records,
                bil_ditambah=bil_ditambah,
                bil_dikemaskini=bil_dikemaskini,
                jumlah_na_dilaras=jumlah_na_dilaras,
                tpp_terkumpul_akhir=tpp_terkumpul_akhir,
                medium_senarai=medium_terlibat,
                amaran_na_manual=amaran_na_manual_semua,
            )
            self.log("\n[JADUAL RINGKASAN KEMAS KINI MASTER LIST]\n" + jadual_ringkasan, "info_na")

            laluan_log_tersimpan = self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
            trx_ringkas_popup = ", ".join(tarikh_trx_terlibat_semua) if tarikh_trx_terlibat_semua else "-"

            butiran_merah_str = ("\n" + "\n".join(senarai_resit_tpp_merah_popup)) if senarai_resit_tpp_merah_popup else ""
            if amaran_na_manual_semua:
                info_auto_tambahan = (
                    f" (Turut dilaras auto: RM {jumlah_na_dilaras:,.2f})" if jumlah_na_dilaras > 0 else ""
                )
                baris_status_na = (
                    f"\n• ⚠ SEMAKAN MANUAL #N/A     : Nilai #N/A tidak dapat dipastikan ({len(amaran_na_manual_semua)} jadual){info_auto_tambahan}. "
                    f"Teks amaun TPP terlibat telah DIMERAHKAN di Excel untuk dibetulkan (adjust) oleh pengguna:"
                    f"{butiran_merah_str}"
                )
            elif jumlah_na_dilaras > 0:
                baris_status_na = f"\n• Notifikasi N/A Dilaras    : RM {jumlah_na_dilaras:,.2f} (TPP Di-Adjust: RM {tpp_terkumpul_akhir:,.2f})"
            else:
                baris_status_na = "\n• Status N/A                : Tiada N/A bagi resit tarikh ini (RM 0.00)"

            teks_notis_akhir = (
                f"Proses selesai bagi TARIKH RESIT '{tarikh_sasaran_str}' pada helaian '{target_sheet}':\n"
                f"• TARIKH TRANSAKSI TERLIBAT : {trx_ringkas_popup}\n"
                f"• TARIKH RESIT (ID Utama)   : {tarikh_sasaran_str}\n"
                f"• MEDIUM PEMBAYARAN         : {', '.join(medium_terlibat) if medium_terlibat else '-'}\n\n"
                f"{jadual_ringkasan}\n\n"
                f"• Rekod Baharu Ditambah     : {bil_ditambah}\n"
                f"• Rekod Pendua Dikemas Kini : {bil_dikemaskini}\n"
                f"• Halaman Tarikh Lain Diabai: {bil_dilangkau_tarikh}"
                + baris_status_na
                + (f"\n• ALERT SALAH KODING (GR/ETB): {len(amaran_salah_koding)} baris kuning" if amaran_salah_koding else "")
                + (f"\n• AMARAN No. KP Bukan 12 Digit: {len(amaran_kp)} rekod (semak teks merah di Log)" if amaran_kp else "")
                + (f"\n• Fail Log Disimpan         : {os.path.basename(laluan_log_tersimpan)}" if laluan_log_tersimpan else "")
            )
            teks_log_semasa = ""
            if laluan_log_tersimpan and os.path.exists(laluan_log_tersimpan):
                try:
                    with open(laluan_log_tersimpan, "r", encoding="utf-8") as f_lg:
                        teks_log_semasa = f_lg.read()
                except Exception:
                    teks_log_semasa = ""

            self._tunjuk_notis_eksport_berjaya(
                "Eksport Berjaya",
                teks_notis_akhir,
                tarikh_resit=tarikh_sasaran_str,
                helaian=target_sheet,
                teks_log_penuh=teks_log_semasa,
            )

        except Exception as e:
            self.log(f"\n[RALAT SISTEM] {str(e)}", "amaran_merah")
            self.simpan_log_ke_fail(target_sheet, tarikh_sasaran_str)
            self.root.after(0, lambda: messagebox.showerror("Ralat", f"Ralat berlaku:\n{str(e)}"))
        finally:
            self._henti_animasi_beruang("Selesai")
            self.root.after(0, lambda: self.btn_mula.configure(state="normal"))


if __name__ == "__main__":
    root = tk.Tk()
    app = ResitKerajaanApp(root)
    root.mainloop()
