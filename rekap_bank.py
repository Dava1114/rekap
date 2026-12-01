#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
REKAP BANK  -  PDF mutasi rekening  ->  Excel rekap

Bank yang punya pembaca khusus (terdeteksi otomatis dari isi PDF; hasilnya dicocokkan dengan angka di PDF):
  * BNI   : Laporan Mutasi Rekening Taplus, dan Rekening Koran format lama (CR60PR)
  * BCA   : Rekening Giro / e-Statement (termasuk saldo minus)
  * BRI   : IBIZ - Laporan Transaksi Finansial
  * MEGA  : Laporan Transaksi CMS Bank Mega
  * MANDIRI : Kopra Account Statement, Livin' e-Statement, dan tabel mutasi berupa FOTO/scan (OCR)

Format BANK LAIN / belum dikenal:
  * PDF teks  -> dibaca OTOMATIS (pembaca umum): kolom nominal/saldo dan arah masuk/keluar ditentukan oleh rantai saldo.
  * PDF foto/scan -> OCR umum (butuh Tesseract) dengan koreksi memakai rantai saldo; ditolak bila fotonya terlalu buram.
  Hasil pembacaan otomatis SELALU ditandai "PERIKSA": cocokkan beberapa baris dengan PDF; baris yang rantai saldonya
  putus diberi warna KUNING di kolom URAIAN. Pola yang berhasil dipelajari disimpan di bank_templates.json
  (folder data pengguna: %APPDATA%\\RekapBank di Windows) dan selalu diverifikasi ulang, bukan dipercaya buta.

Semua proses berjalan LOKAL di komputer Anda. Tidak ada file/data yang dikirim ke server atau internet.

Cara pakai:
  python rekap_bank.py            (tanpa argumen: muncul jendela pilih file)
  pip install -r requirements.txt
  python rekap_bank.py file1.pdf [file2.pdf ...] [-o folder_output]
  python rekap_bank.py --folder folder_berisi_pdf

Beberapa PDF dari bank + rekening yang SAMA (mis. 12 bulan dalam setahun) otomatis digabung jadi SATU file Excel:
  semua bulan digabung berurutan dalam SATU sheet (tidak dipisah per bulan), saldo mengalir dari saldo awal bulan pertama.

Aturan kolom di Excel (sama dengan contoh rekap Bank Mega):
  DEBET  = uang MASUK ke rekening   (Kredit di PDF Mega / CR di BCA / nominal + di BNI)
  KREDIT = uang KELUAR dari rekening (Debit  di PDF Mega / DB di BCA / nominal - di BNI)
  SALDO  = saldo sebelumnya + DEBET - KREDIT   (rumus Excel, bukan angka mati)
Kolom NO.AKUN dan KETERANGAN dibiarkan kosong untuk diisi manual seperti contoh.
"""
import argparse
import base64
import copy
import io
import math
import json
import datetime as dt
import os
import re
import sys
from collections import defaultdict
from decimal import Decimal

import pdfplumber
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BULAN = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "mei": 5, "may": 5, "jun": 6, "jul": 7,
    "agu": 8, "aug": 8, "agt": 8, "sep": 9, "okt": 10, "oct": 10, "nov": 11, "des": 12, "dec": 12,
}
NAMA_BULAN = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
              "Agustus", "September", "Oktober", "November", "Desember"]
BULAN_PENUH = {n.lower(): i for i, n in enumerate(NAMA_BULAN) if n}


def dec(s):
    """'1,234,567.00' -> Decimal('1234567.00'); '-148,811,200' -> Decimal('-148811200')"""
    return Decimal(s.replace(",", "").replace("+", ""))


def baris_kata(page, toleransi=3):
    """Kelompokkan kata per baris (berdasarkan posisi vertikal)."""
    kata = page.extract_words(keep_blank_chars=False, use_text_flow=False)
    # kosongkan cache halaman ini supaya RAM tidak menumpuk (PDF ratusan halaman)
    for fn in ("flush_cache", "close"):
        try:
            getattr(page, fn)()
        except Exception:  # noqa
            pass
    kata.sort(key=lambda w: (round(w["top"]), w["x0"]))
    hasil, cur, top = [], [], None
    for w in kata:
        if top is None or abs(w["top"] - top) <= toleransi:
            cur.append(w)
            top = w["top"] if top is None else top
        else:
            hasil.append(sorted(cur, key=lambda x: x["x0"]))
            cur, top = [w], w["top"]
    if cur:
        hasil.append(sorted(cur, key=lambda x: x["x0"]))
    return hasil


def gabung(kata, x_min=None, x_max=None):
    return " ".join(w["text"] for w in kata
                    if (x_min is None or w["x0"] >= x_min) and (x_max is None or w["x0"] < x_max))


class Rekap:
    """Hasil baca satu PDF."""
    def __init__(self):
        self.bank = ""
        self.nama = ""          # nama pemilik rekening
        self.no_rek = ""
        self.periode_awal = None
        self.periode_akhir = None
        self.saldo_awal = Decimal(0)
        self.saldo_akhir_pdf = None
        self.total_masuk_pdf = None
        self.total_keluar_pdf = None
        self.jml_masuk_pdf = None
        self.jml_keluar_pdf = None
        self.transaksi = []     # urut kronologis: dict(tgl, uraian, masuk, keluar, saldo_pdf)
        self.catatan = []
        self.catatan_info = []   # info untuk pengguna (hasil OCR, koreksi otomatis, dll.)
        self.perlu_cek = False   # True bila ada baris yang tidak bisa diverifikasi


# ----------------------------------------------------------------------------- BNI
def baca_bni(pdf):
    r = Rekap()
    r.bank = "BNI"
    semua = []
    for p in pdf.pages:
        semua.extend(baris_kata(p))
    teks = [gabung(b) for b in semua]

    for i, t in enumerate(teks):
        m = re.search(r"TAPLUS\s*-\s*(\d+)", t)
        if m:
            r.no_rek = m.group(1)
            r.nama = teks[i - 1].strip() if i else ""
            # nama ada di baris yang sama (kolom kiri)
            r.nama = gabung(semua[i], x_max=300).strip()
        m = re.search(r"Periode:\s*(\d+)\s*-\s*(\d+)\s+(\w+)\s+(\d{4})", t)
        if m:
            bln = BULAN_PENUH.get(m.group(3).lower(), BULAN.get(m.group(3)[:3].lower()))
            r.periode_awal = dt.date(int(m.group(4)), bln, int(m.group(1)))
            r.periode_akhir = dt.date(int(m.group(4)), bln, int(m.group(2)))

    # ringkasan (4 angka di bawah judul Saldo Awal / Total Pemasukan / Total Pengeluaran / Saldo Akhir)
    for b in semua:
        angka = [w["text"] for w in b if re.fullmatch(r"[+-]?[\d,]+", w["text"]) and w["top"] < 200]
        if len(angka) == 4 and semua.index(b) > 0 and "Saldo" not in gabung(b):
            r.saldo_awal, r.total_masuk_pdf, r.total_keluar_pdf, r.saldo_akhir_pdf = [dec(a) for a in angka]
            r.total_keluar_pdf = abs(r.total_keluar_pdf)
            break

    # transaksi: tiap transaksi = baris tgl ("12 Aug 2026 Transfer ... nominal saldo"),
    # baris berikut (jam + sisa uraian)
    i = 0
    tgl_re = re.compile(r"^\d{1,2}$")
    while i < len(semua):
        b = semua[i]
        tk = [w["text"] for w in b]
        if len(tk) >= 3 and tgl_re.match(tk[0]) and tk[1][:3].lower() in BULAN and re.fullmatch(r"\d{4}", tk[2]):
            tgl = dt.date(int(tk[2]), BULAN[tk[1][:3].lower()], int(tk[0]))
            # nominal & saldo = dua angka paling kanan pada baris ini ATAU baris atasnya/bawahnya (y berbeda sedikit)
            baris_gab = list(b)
            j = i + 1
            # baris nominal/saldo bisa terpisah tipis secara vertikal (tetap dianggap baris berikutnya)
            while j < len(semua) and j <= i + 4:
                tj = [w["text"] for w in semua[j]]
                if len(tj) >= 3 and tgl_re.match(tj[0]) and tj[1][:3].lower() in BULAN:
                    break
                if gabung(semua[j]).startswith("Saldo Akhir"):
                    break
                baris_gab.extend(semua[j])
                j += 1
            angka = [w for w in baris_gab if re.fullmatch(r"[+-][\d,]+|[\d,]{4,}", w["text"]) and w["x0"] > 340]
            nominal = next((w for w in angka if w["x0"] < 480), None)
            saldo = next((w for w in angka if w["x0"] >= 480), None)
            uraian_kata = [w for w in baris_gab
                           if 100 <= w["x0"] < 340 and not re.fullmatch(r"\d{2}:\d{2}:\d{2}|WIB", w["text"])]
            # urutkan per baris lalu per x
            uraian_kata.sort(key=lambda w: (round(w["top"] / 4), w["x0"]))
            uraian = " ".join(w["text"] for w in uraian_kata)
            nom = dec(nominal["text"])
            r.transaksi.append(dict(tgl=tgl, uraian=uraian, masuk=nom if nom > 0 else Decimal(0),
                                    keluar=-nom if nom < 0 else Decimal(0),
                                    saldo_pdf=dec(saldo["text"]) if saldo else None))
            i = j
        else:
            i += 1
    return r


# ----------------------------------------------------------------------------- BCA
def baca_bca(pdf):
    r = Rekap()
    r.bank = "BCA"
    tahun = bulan = None
    blok = []   # baris-baris kata; penanda halaman baru disisipkan sebagai None
    for p in pdf.pages:
        blok.append(None)
        blok.extend(baris_kata(p))
    teks_all = [gabung(b) if b else '' for b in blok]
    for i, t in enumerate(teks_all[:40]):
        if blok[i] is None:
            continue
        m = re.search(r"NO\. REKENING\s*:\s*(\d+)", t)
        if m and not r.no_rek:
            r.no_rek = m.group(1)
            r.nama = gabung(blok[i], x_max=320).strip()
        m = re.search(r"PERIODE\s*:\s*(\w+)\s+(\d{4})", t)
        if m and not tahun:
            bulan = BULAN_PENUH[m.group(1).lower()]
            tahun = int(m.group(2))
    r.periode_awal = dt.date(tahun, bulan, 1)
    nxt = dt.date(tahun + (bulan == 12), bulan % 12 + 1, 1)
    r.periode_akhir = nxt - dt.timedelta(days=1)

    KOLOM_TGL, KOLOM_KET, KOLOM_CBG, KOLOM_MUT, KOLOM_SALDO = 30, 130, 300, 340, 495
    mulai = False
    cur = None
    for b in blok:
        if b is None:          # halaman baru: abaikan kop halaman sampai judul kolom muncul
            mulai = False
            continue
        t = gabung(b)
        if t.startswith("TANGGAL KETERANGAN"):
            mulai = True
            continue
        if not mulai:
            continue
        if t.startswith("Bersambung"):
            continue
        # ringkasan akhir
        if t.startswith("SALDO AWAL :"):
            r.saldo_awal_pdf = dec(re.findall(r"-?[\d,]+\.\d{2}", t)[0])
            continue
        m = re.match(r"MUTASI (CR|DB)\s*:\s*([\d,]+\.\d{2})\s+(\d+)", t)
        if m:
            if m.group(1) == "CR":
                r.total_masuk_pdf, r.jml_masuk_pdf = dec(m.group(2)), int(m.group(3))
            else:
                r.total_keluar_pdf, r.jml_keluar_pdf = dec(m.group(2)), int(m.group(3))
            continue
        if t.startswith("SALDO AKHIR :"):
            r.saldo_akhir_pdf = dec(re.findall(r"-?[\d,]+\.\d{2}", t)[0])
            continue

        awal_tgl = [w for w in b if w["x0"] < KOLOM_KET - 20 and re.fullmatch(r"\d{2}/\d{2}", w["text"])]
        if awal_tgl:
            # baris awal transaksi baru (atau SALDO AWAL)
            d, mth = map(int, awal_tgl[0]["text"].split("/"))
            tgl = dt.date(tahun, mth, d)
            ket = gabung(b, KOLOM_KET - 45, KOLOM_CBG - 10)
            if ket.startswith("SALDO AWAL"):
                r.saldo_awal = dec(gabung(b, KOLOM_SALDO))
                cur = None
                continue
            cur = dict(tgl=tgl, kol1=[], kol2=[], cbg="", masuk=Decimal(0), keluar=Decimal(0), saldo_pdf=None)
            r.transaksi.append(cur)
        elif cur is None:
            continue
        # isi baris (awal maupun lanjutan)
        k1 = gabung(b, 80, 190)          # jenis transaksi: "TRSF E-BANKING DB", "BI-FAST DB", "BIAYA ADM"
        k2 = gabung(b, 190, KOLOM_CBG - 10)   # detail
        cbg = gabung(b, KOLOM_CBG - 10, KOLOM_MUT + 5)
        mut = [w for w in b if KOLOM_MUT + 5 <= w["x0"] < 440 and re.fullmatch(r"[\d,]+\.\d{2}", w["text"])]
        arah = [w["text"] for w in b if 430 <= w["x0"] < 480 and w["text"] == "DB"]
        sal = [w for w in b if w["x0"] >= KOLOM_SALDO - 10 and re.fullmatch(r"-?[\d,]+\.\d{2}", w["text"])]
        if k1:
            cur["kol1"].append(k1)
        if k2:
            cur["kol2"].append(k2)
        if cbg and re.fullmatch(r"\d{4}", cbg):
            cur["cbg"] = cbg
        if mut:
            nilai = dec(mut[0]["text"])
            if arah:
                cur["keluar"] = nilai
            else:
                cur["masuk"] = nilai
        if sal:
            cur["saldo_pdf"] = dec(sal[0]["text"])

    for t in r.transaksi:
        # uraian sama dengan susunan di PDF: jenis transaksi + detail
        t["uraian"] = " ".join(t.pop("kol1") + t.pop("kol2")).strip()
        t.pop("cbg", None)
    return r


# ----------------------------------------------------------------------------- MEGA
def baca_mega(pdf):
    r = Rekap()
    r.bank = "Mega"
    hdr = {}
    trx = []
    cur = None
    # posisi kolom (halaman landscape 842pt)
    X_TGLTRX, X_TGLCAT, X_CAB, X_REF, X_DESK, X_DEB, X_KRE, X_SAL = 40, 140, 235, 330, 425, 540, 640, 740
    for p in pdf.pages:
        for b in baris_kata(p):
            t = gabung(b)
            if p.page_number == 1:
                for kunci in ("Nomor Rekening", "Nama Perusahaan", "Tanggal"):
                    if t.startswith(kunci) and ":" in t and kunci not in hdr:
                        hdr[kunci] = t.split(":", 1)[1].strip()
            if t.startswith(("Dihasilkan", "Tanggal Transaksi", "Halaman", "QUEEN COSMETICS Dihasilkan")):
                continue
            aw = b[0]
            if (aw["x0"] < 70 and re.fullmatch(r"\d{2}", aw["text"]) and len(b) > 8
                    and b[1]["text"][:3].lower() in BULAN):
                tk = [w["text"] for w in b]
                tgl = dt.date(int(tk[2]), BULAN[tk[1][:3].lower()], int(tk[0]))
                nums = [w for w in b if re.fullmatch(r"[\d,]+\.\d{2}", w["text"])]
                deb, kre, sal = (dec(w["text"]) for w in nums[-3:])
                desk = gabung([w for w in b if X_DESK <= w["x0"] < X_DEB - 20
                               and not re.fullmatch(r"[\d,]+\.\d{2}", w["text"])])
                cur = dict(tgl=tgl, jam=tk[3], desk=[desk] if desk else [], keluar=deb, masuk=kre, saldo_pdf=sal)
                trx.append(cur)
            elif cur is not None and aw["x0"] >= X_DESK - 5:
                cur["desk"].append(gabung(b))
    # PDF Mega urut terbaru -> terlama; balik supaya kronologis (urutan detik yang sama ikut terbalik)
    trx.reverse()
    for t in trx:
        t["uraian"] = "  ".join(x for x in t.pop("desk") if x).strip()
        t.pop("jam")
    r.transaksi = trx
    r.no_rek = hdr.get("Nomor Rekening", "")
    r.nama = hdr.get("Nama Perusahaan", "")
    m = re.match(r"(\d{2}) (\w{3}) (\d{4}) - (\d{2}) (\w{3}) (\d{4})", hdr.get("Tanggal", ""))
    if m:
        r.periode_awal = dt.date(int(m.group(3)), BULAN[m.group(2).lower()], int(m.group(1)))
        r.periode_akhir = dt.date(int(m.group(6)), BULAN[m.group(5).lower()], int(m.group(4)))
    if trx:
        t0 = trx[0]
        r.saldo_awal = t0["saldo_pdf"] - t0["masuk"] + t0["keluar"]
        r.saldo_akhir_pdf = trx[-1]["saldo_pdf"]
    return r


# ----------------------------------------------------------------------------- MANDIRI (Kopra by Mandiri - Account Statement)
def baca_mandiri(pdf):
    r = Rekap()
    r.bank = "Mandiri"
    RE_ANGKA = re.compile(r"[\d,]+\.\d{2}")
    RE_TGL = re.compile(r"(\d{2}) (\w{3}) (\d{4}),")

    def kolom_angka(w):
        x1 = w["x1"]
        if not RE_ANGKA.fullmatch(w["text"]):
            return None
        if 375 <= x1 <= 396:
            return "debit"
        if 465 <= x1 <= 486:
            return "kredit"
        if 550 <= x1 <= 575:
            return "saldo"
        return None

    transaksi = []
    lead = []   # baris remark di ujung bawah halaman sebelumnya yang milik transaksi berikutnya
    for p in pdf.pages:
        kata = p.extract_words(keep_blank_chars=False, use_text_flow=False)
        for fn in ("flush_cache",):
            try:
                getattr(p, fn)()
            except Exception:  # noqa
                pass
        head = next((w for w in kata if w["text"] == "Posting" and w["x0"] < 60), None)
        if p.page_number == 1:
            # ringkasan rekening di atas tabel
            garis = defaultdict(list)
            for w in kata:
                if head is None or w["top"] < head["top"] - 2:
                    garis[round(w["top"] / 3)].append(w)
            garis = [sorted(v, key=lambda w: w["x0"]) for _, v in sorted(garis.items())]
            teks = [" ".join(w["text"] for w in g) for g in garis]
            for i, t in enumerate(teks):
                nxt = garis[i + 1] if i + 1 < len(garis) else []
                if t.startswith("Account No."):
                    r.no_rek = nxt[0]["text"]
                    r.nama = " ".join(w["text"] for w in nxt if 200 <= w["x0"] < 390)
                elif t.startswith("Period"):
                    m = re.match(r"(\d{2}) (\w{3}) (\d{4}) - (\d{2}) (\w{3}) (\d{4})", " ".join(w["text"] for w in nxt))
                    if m:
                        r.periode_awal = dt.date(int(m[3]), BULAN[m[2].lower()], int(m[1]))
                        r.periode_akhir = dt.date(int(m[6]), BULAN[m[5].lower()], int(m[4]))
                elif t.startswith("Opening Balance"):
                    r.saldo_awal = dec(next(w["text"] for w in nxt if w["x0"] < 100))
                    r.jml_keluar_pdf = int(next(w["text"] for w in nxt if 200 <= w["x0"] < 390))
                    r.total_keluar_pdf = dec(next(w["text"] for w in nxt if w["x0"] >= 390))
                elif t.startswith("Closing Balance"):
                    r.saldo_akhir_pdf = dec(next(w["text"] for w in nxt if w["x0"] < 100))
                    r.jml_masuk_pdf = int(next(w["text"] for w in nxt if 200 <= w["x0"] < 390))
                    r.total_masuk_pdf = dec(next(w["text"] for w in nxt if w["x0"] >= 390))
        if head is None:
            continue
        # kata di atas judul tabel (halaman lanjutan) = sambungan remark transaksi terakhir halaman sebelumnya
        badan = [w for w in kata if w["top"] > head["top"] + 6 and w["top"] < 790]
        atas = [w for w in kata if 50 < w["top"] < head["top"] - 3] if p.page_number > 1 else []
        if atas and transaksi:
            for w in sorted(atas, key=lambda w: (round(w["top"]), w["x0"])):
                if 100 <= w["x0"] < 236:
                    transaksi[-1]["remark"].append(w["text"])

        # kelompokkan per transaksi berdasarkan jarak vertikal (jarak antar transaksi jauh lebih besar dari antar baris)
        tops = sorted({round(w["top"], 1) for w in badan})
        blok, cur = [], []
        for t in tops:
            if cur and t - cur[-1] > 20:
                blok.append(cur); cur = []
            cur.append(t)
        if cur:
            blok.append(cur)
        for tb in blok:
            lo, hi = tb[0] - 0.05, tb[-1] + 0.05
            ws = [w for w in badan if lo <= round(w["top"], 1) <= hi]
            angka = {}
            for w in ws:
                k = kolom_angka(w)
                if k:
                    angka[k] = dec(w["text"])
            # baris remark (kolom 100-236) urut dari atas ke bawah
            rem = [w for w in ws if 100 <= w["x0"] < 236]
            rem.sort(key=lambda w: (round(w["top"] / 2), w["x0"]))
            baris_rem, kunci = [], None
            for w in rem:
                k = round(w["top"] / 2)
                if k != kunci:
                    baris_rem.append([]); kunci = k
                baris_rem[-1].append(w["text"])
            baris_rem = [" ".join(b) for b in baris_rem]
            ref = "".join(w["text"] for w in sorted((w for w in ws if 236 <= w["x0"] < 336 and not kolom_angka(w)),
                                                   key=lambda w: (round(w["top"]), w["x0"])))
            if "saldo" not in angka:        # blok tanpa angka = baris lanjutan / awalan
                lead.extend(baris_rem)
                continue
            tgl_m = None
            for w in sorted((w for w in ws if w["x0"] < 100), key=lambda w: (w["top"], w["x0"])):
                pass
            teks_kiri = " ".join(w["text"] for w in sorted((w for w in ws if w["x0"] < 100), key=lambda w: (round(w["top"]), w["x0"])))
            tgl_m = RE_TGL.search(teks_kiri)
            tgl = dt.date(int(tgl_m[3]), BULAN[tgl_m[2].lower()], int(tgl_m[1]))
            transaksi.append(dict(tgl=tgl, remark=lead + baris_rem, ref="" if ref in ("", "-") else ref.lstrip("-"),
                                  masuk=angka.get("kredit", Decimal(0)), keluar=angka.get("debit", Decimal(0)),
                                  saldo_pdf=angka["saldo"]))
            lead = []
    for t in transaksi:
        u = " ".join(t.pop("remark")).strip()
        ref = t.pop("ref")
        if ref:
            u = f"{u} Ref: {ref}".strip()
        t["uraian"] = u
    r.transaksi = transaksi
    return r


# ----------------------------------------------------------------------------- MANDIRI SCAN (PDF berupa foto/gambar tabel)
# PDF hasil foto/scan tidak punya teks, jadi dibaca dengan OCR (Tesseract). Butuh paket tambahan:
#   pip install opencv-python-headless numpy pytesseract pypdfium2   dan   Tesseract-OCR terpasang di komputer
# Ketepatan angka diverifikasi dengan saldo berjalan (saldo = saldo sebelumnya +/- nominal); teks Remark hasil OCR
# tidak bisa diverifikasi otomatis sehingga baris yang meragukan ditandai untuk dicek manual.
KODE_BANK_REF = ["BMRIIDJA", "BRINIDJA", "CENAIDJA", "BNINIDJA", "SMDIDJA1", "PDJGIDJ1", "BDINIDJA", "BBBAIDJA",
                 "BMRIIDJ1", "CENAIDJ1"]
SCAN_KET_UMUM = ["MCM InhouseTrf CS-CS", "BIFAST Out CS-GL", "BIFAST Inc GL-CS", "NIB Split Fee Prima",
                 "Biaya Administrasi", "Biaya saldo minimal", "Bunga Rekening", "Pajak", "MCM CASA UBP Pym 1L",
                 "ATM-MP SA IssDes XMD", "SA Monthly Fee", "SA Cash Dep NoBook"]
SCAN_KOLOM = ["Cifno", "Nama", "NoRek", "Tgl", "Ket", "Jenis", "Remark", "Amount", "Saldo"]
SCAN_CFG = {
    "Tgl": "--psm 6 -c tessedit_char_whitelist=0123456789-",
    "Jenis": "--psm 6 -c tessedit_char_whitelist=DC",
    "Amount": "--psm 6 -c tessedit_char_whitelist=0123456789,.",
    "Saldo": "--psm 6 -c tessedit_char_whitelist=0123456789,.",
    "NoRek": "--psm 6 -c tessedit_char_whitelist=0123456789",
    "Ket": "--psm 6", "Remark": "--psm 6", "Nama": "--psm 6",
}


def _cari_tesseract():
    import shutil
    kandidat = [os.environ.get("TESSERACT_CMD"), shutil.which("tesseract"),
                r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
                os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe"),
                os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "Tesseract-OCR", "tesseract.exe")]
    for k in kandidat:
        if k and os.path.exists(k):
            return k
    raise RuntimeError("PDF ini berupa FOTO/scan dan perlu OCR, tetapi Tesseract-OCR belum terpasang. "
                       "Pasang dari https://github.com/UB-Mannheim/tesseract/wiki (default C:\\Program Files\\Tesseract-OCR), "
                       "lalu jalankan lagi.")


_PROGRESS = lambda m: None          # diisi oleh proses() agar jendela menampilkan kemajuan OCR   # noqa: E731


def _scan_impor():
    try:
        import cv2
        import numpy as np
        import pytesseract
        import pypdfium2 as pdfium
    except ImportError as e:
        raise RuntimeError("PDF foto butuh paket tambahan: pip install opencv-python-headless numpy pytesseract pypdfium2 "
                           f"({e})")
    pytesseract.pytesseract.tesseract_cmd = _cari_tesseract()
    return cv2, np, pytesseract, pdfium


def _scan_vlines(cv2, np, bw):
    h, w = bw.shape
    v = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, int(h * 0.12))))
    cs = (v > 0).sum(axis=0)
    xs = [x for x in range(w) if cs[x] > h * 0.1]
    g = []
    for x in xs:
        if g and x - g[-1][-1] <= 60:
            g[-1].append(x)
        else:
            g.append([x])
    xs = [float(np.mean(a)) for a in g]
    if len(xs) == 9:
        xs.append(min(w - 1, xs[-1] + (xs[-1] - xs[-2])))
    return xs


def _scan_hlines(cv2, np, bw, x0, x1):
    strip = bw[:, int(x0) + 6:int(x1) - 6]
    hh = cv2.morphologyEx(strip, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (int(strip.shape[1] * 0.5), 1)))
    prof = (hh > 0).sum(axis=1)
    ys = [y for y in range(len(prof)) if prof[y] > strip.shape[1] * 0.35]
    g = []
    for y in ys:
        if g and y - g[-1][-1] <= 8:
            g[-1].append(y)
        else:
            g.append([y])
    return [float(np.mean(a)) for a in g]


def _scan_baris(cv2, np, im, bw, xs):
    """Garis baris global + offset tiap kolom (foto miring/perspektif)."""
    L = [_scan_hlines(cv2, np, bw, xs[i], xs[i + 1]) for i in range(9)]
    ref = L[3]
    pitch = float(np.median(np.diff(ref)))
    offs = []
    for c in range(9):
        ds = []
        for y in L[c]:
            j = int(np.argmin([abs(y - r) for r in ref]))
            if abs(y - ref[j]) < pitch / 2:
                ds.append(y - ref[j])
        offs.append(float(np.median(ds)) if ds else 0.0)
    pts = sorted(y - offs[c] for c in range(9) for y in L[c])
    G = []
    for y in pts:
        if G and y - G[-1][-1] < pitch * 0.4:
            G[-1].append(y)
        else:
            G.append([y])
    G = [float(np.mean(g)) for g in G]
    out = [G[0]]
    for y in G[1:]:
        gap = y - out[-1]
        n = max(1, int(round(gap / pitch)))
        for k in range(1, n):
            out.append(out[-1] + gap / n)
        out.append(y)
    h = im.shape[0]
    bands = []
    if out[0] > pitch * 0.45:
        bands.append((0.0, out[0]))
    bands += list(zip(out[:-1], out[1:]))
    if h - out[-1] > pitch * 0.45:
        bands.append((out[-1], float(h)))
    return bands, offs, pitch


def _scan_off(offs, c, i):
    o = offs[c]
    return o[i] if isinstance(o, (list, tuple)) else o


def _scan_pusat_teks(np, im, xs, c, pitch):
    """Pusat vertikal tiap baris TEKS pada kolom c (profil proyeksi gambar yang garis tabelnya sudah dihapus)."""
    xl, xr = int(xs[c]) + 6, int(xs[c + 1]) - 6
    if xr - xl < 10:
        return []
    prof = (im[:, xl:xr] < 140).sum(axis=1).astype(float)
    k = max(3, int(pitch * 0.18))
    prof = np.convolve(prof, np.ones(k) / k, mode="same")
    if prof.max() <= 0:
        return []
    pk = []
    for y in range(1, len(prof) - 1):
        if prof[y] >= 0.25 * prof.max() and prof[y] >= prof[y - 1] and prof[y] > prof[y + 1]:
            if pk and y - pk[-1] < pitch * 0.55:
                if prof[y] > prof[pk[-1]]:
                    pk[-1] = y
            else:
                pk.append(y)
    return pk


def _scan_offs_baris(np, im, xs, bands, offs, pitch):
    """Offset per baris untuk kolom angka: sel diselaraskan ke garis teksnya sendiri (foto miring/perspektif).
    Garis teks kolom Saldo (paling lengkap) dipasangkan dengan pita baris berdasarkan URUTAN (bukan jarak);
    kolom Amount & Jenis memakai pemasangan yang sama, jadi tidak meleset satu baris walau foto miring."""
    if len(bands) <= 4:
        return offs
    real = list(range(2, len(bands) - 2))                 # 2 pita cadangan di atas & di bawah dilewati
    cs = SCAN_KOLOM.index("Saldo")
    pk = _scan_pusat_teks(np, im, xs, cs, pitch)
    if not pk:
        pk = _scan_pusat_teks(np, im, xs, SCAN_KOLOM.index("Amount"), pitch)
    nb, npk = len(real), len(pk)
    if npk == 0 or abs(npk - nb) > 2:
        return offs
    o0 = _scan_off(offs, cs, 0)
    pusat = [(bands[i][0] + bands[i][1]) / 2 + o0 for i in real]
    ts = list(range(min(0, npk - nb), max(0, npk - nb) + 1))

    def biaya(t):
        d = [abs(pk[k + t] - pusat[k]) for k in range(nb) if 0 <= k + t < npk]
        return (sum(d) / len(d)) if d else 1e9
    t = min(ts, key=biaya)
    delta, terakhir = [0.0] * len(bands), 0.0
    for k, i in enumerate(real):
        if 0 <= k + t < npk:
            terakhir = pk[k + t] - pusat[k]
        delta[i] = terakhir
    for nm in ("Amount", "Saldo"):
        c = SCAN_KOLOM.index(nm)
        dasar = _scan_off(offs, c, 0)
        offs[c] = [dasar + d for d in delta]
    # kolom Jenis (huruf C/D kecil): pakai garis teksnya sendiri bila jumlahnya masuk akal, kalau tidak ikut Saldo
    cj = SCAN_KOLOM.index("Jenis")
    pj = _scan_pusat_teks(np, im, xs, cj, pitch)
    dj0 = _scan_off(offs, cj, 0)
    if pj and abs(len(pj) - nb) <= 2:
        pusat_j = [(bands[i][0] + bands[i][1]) / 2 + dj0 for i in real]
        tj = min(range(min(0, len(pj) - nb), max(0, len(pj) - nb) + 1),
                 key=lambda t: (sum(abs(pj[k + t] - pusat_j[k]) for k in range(nb) if 0 <= k + t < len(pj))
                                / max(1, sum(1 for k in range(nb) if 0 <= k + t < len(pj)))))
        dl, last = [0.0] * len(bands), 0.0
        for k, i in enumerate(real):
            if 0 <= k + tj < len(pj):
                last = pj[k + tj] - pusat_j[k]
            dl[i] = last
        offs[cj] = [dj0 + d for d in dl]
    else:
        offs[cj] = [dj0 + d for d in delta]
    return offs


def _scan_sel(np, im, vm, xs, c, a, b, offs, pitch, i=0):
    """Potongan gambar satu sel (kolom c, pita a..b) -- dipakai untuk membaca ulang sel yang meragukan."""
    h, w = im.shape

    def lokal(x_nom, y0, y1):
        lo, hi = max(0, int(x_nom) - 45), min(w, int(x_nom) + 45)
        seg = (vm[max(0, int(y0)):int(y1), lo:hi] > 0).sum(axis=0)
        if seg.size and seg.max() >= 0.5 * max(1, (y1 - y0)):
            return lo + int(np.argmax(seg))
        return int(x_nom)
    o = _scan_off(offs, c, i)
    y0 = max(0, int(a + o + 4))
    y1 = min(h, int(b + o - 3))
    if y1 - y0 < pitch * 0.3:
        return None
    xl = lokal(xs[c], y0, y1) + 4
    xr = lokal(xs[c + 1], y0, y1) - 3
    return im[y0:y1, xl:xr].copy() if xr - xl > 10 else None


def _scan_ocr_kolom(np, pytesseract, im, vm, xs, c, bands, offs, pitch):
    h, w = im.shape

    def lokal(x_nom, a, b):
        lo, hi = max(0, int(x_nom) - 45), min(w, int(x_nom) + 45)
        seg = (vm[max(0, int(a)):int(b), lo:hi] > 0).sum(axis=0)
        if seg.size and seg.max() >= 0.5 * max(1, (b - a)):
            return lo + int(np.argmax(seg))
        return int(x_nom)

    cells = []
    for bi, (a, b) in enumerate(bands):
        o = _scan_off(offs, c, bi)
        y0 = max(0, int(a + o + 4))
        y1 = min(h, int(b + o - 3))
        if y1 - y0 < pitch * 0.3:
            cells.append(None)
            continue
        xl = lokal(xs[c], y0, y1) + 4
        xr = lokal(xs[c + 1], y0, y1) - 3
        cells.append(im[y0:y1, xl:xr] if xr - xl > 10 else None)
    H = int(pitch) + 8
    Wd = max([cl.shape[1] for cl in cells if cl is not None] or [50])
    PAD = 36
    stack = np.full((len(bands) * (H + PAD) + PAD, Wd + 40), 255, np.uint8)
    for i, cl in enumerate(cells):
        if cl is None:
            continue
        ty = PAD + i * (H + PAD)
        ch = min(cl.shape[0], H)
        stack[ty:ty + ch, 20:20 + cl.shape[1]] = cl[:ch]
    d = pytesseract.image_to_data(stack, config=SCAN_CFG[SCAN_KOLOM[c]], output_type=pytesseract.Output.DICT)
    res = [[] for _ in bands]
    for k, t in enumerate(d["text"]):
        if not t.strip():
            continue
        yc = d["top"][k] + d["height"][k] / 2
        i = int((yc - PAD / 2) // (H + PAD))
        if 0 <= i < len(bands):
            res[i].append((d["left"][k], t, float(d["conf"][k])))
    out = []
    for r in res:
        r.sort()
        out.append((" ".join(t for _, t, _ in r), min([cf for _, _, cf in r] or [100.0])))
    return out


def _scan_halaman(arr, kolom_ocr):
    """OCR satu halaman -> list baris dict(tgl, ket, jenis, remark, amount, saldo, conf_remark)."""
    cv2, np, pytesseract, _ = _scan_impor()
    from concurrent.futures import ThreadPoolExecutor
    im = arr
    bw = cv2.adaptiveThreshold(im, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 61, 14)
    xs = _scan_vlines(cv2, np, bw)
    if len(xs) != 10:
        raise RuntimeError(f"Struktur tabel tidak dikenali (terdeteksi {len(xs)} garis kolom, seharusnya 10).")
    bands, offs, pitch = _scan_baris(cv2, np, im, bw, xs)
    h, w = bw.shape
    vm = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, int(h * 0.03))))
    # hapus garis tabel dari gambar
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (int(w * 0.03), 1))
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, int(h * 0.05)))
    m = cv2.bitwise_or(cv2.morphologyEx(bw, cv2.MORPH_OPEN, vk), cv2.morphologyEx(bw, cv2.MORPH_OPEN, hk))
    m = cv2.dilate(m, np.ones((5, 5), np.uint8))
    im = im.copy()
    im[m > 0] = 255
    keep = []
    for (a, b) in bands:                      # buang pita judul (hitam) dan pita kosong
        cell = im[int(a) + 4:int(b) - 3, int(xs[3]) + 10:int(xs[4]) - 10]
        if cell.size == 0 or cell.mean() < 150 or (cell < 140).mean() < 0.01:
            continue
        keep.append((a, b))
    if keep:                                  # pita cadangan: kolom angka bisa bergeser 1-2 baris dari kolom kiri
        p = pitch
        a0, b1 = keep[0][0], keep[-1][1]
        keep = [(a0 - 2 * p, a0 - p), (a0 - p, a0)] + keep + [(b1, b1 + p), (b1 + p, b1 + 2 * p)]
    bands = keep
    offs = _scan_offs_baris(np, im, xs, bands, list(offs), pitch)
    kolom = list(kolom_ocr)
    with ThreadPoolExecutor(max_workers=max(1, min(len(kolom), os.cpu_count() or 1))) as ex:
        futs = {c: ex.submit(_scan_ocr_kolom, np, pytesseract, im, vm, xs, SCAN_KOLOM.index(c), bands, offs, pitch)
                for c in kolom}
        data = {c: f.result() for c, f in futs.items()}
    sel = {}
    for nm in ("Jenis", "Amount", "Saldo"):
        c = SCAN_KOLOM.index(nm)
        sel[nm] = [_scan_sel(np, im, vm, xs, c, a, b, offs, pitch, k) for k, (a, b) in enumerate(bands)]
    return bands, data, sel


def _scan_angka(t):
    """'1,944,000,00' / '155.600.00' / ' 47,684,813,29' -> Decimal; None bila tak terbaca.
    Pemisah ribuan boleh koma atau titik (OCR sering tertukar); dua digit terakhir selalu sen."""
    s = re.sub(r"[^\d,.]", "", t or "").strip(",.")
    if len(s) < 4 or not re.search(r"[,.]\d{2}$", s):
        return None
    s = re.sub(r"[,.]", "", s[:-3]) + "." + s[-2:]
    if not re.fullmatch(r"\d+\.\d{2}", s):
        return None
    try:
        return Decimal(s)
    except Exception:  # noqa
        return None


def _scan_fix_ref(t):
    """Rapikan referensi transaksi Mandiri (YYYYMMDD+BIC8+010O0+9 digit) yang sering salah baca O/0, I/1, S/5, B/8."""
    s = re.sub(r"\s+", "", t or "")
    if len(s) != 30:
        return t
    A2D, D2A = str.maketrans("OoIlSBZ", "0011582"), str.maketrans("0158", "OISB")
    f = (s[:8].translate(A2D) + s[8:15].translate(D2A) + s[15] + s[16:19].translate(A2D) + "O"
         + s[20].translate(A2D) + s[21:].translate(A2D))
    if sum(1 for a, b in zip(s, f) if a != b) <= 6 and f[:8].isdigit() and f[21:].isdigit():
        return f
    return t


def _scan_fix_ref2(t, tgl=None):
    """Susun ulang referensi BIFAST/Mandiri: YYYYMMDD + BIC (BMRIIDJA, BRINIDJA, ...) + 010O0 + 9 digit.
    Huruf/angka yang mirip (O/0, I/1/l/|/!, S/5, B/8, Z/2) dan sisipan karakter asing diperbaiki."""
    import difflib
    x = re.sub(r"\s+", "", t or "")
    x = re.sub(r"^[^A-Za-z0-9]+|[^A-Za-z0-9]+$", "", x)
    if len(x) < 24 or len(x) > 34:
        return t
    mirip = str.maketrans("OoIl|!SBZQD", "00111158200")
    ekor = x[-9:].translate(mirip)
    if not ekor.isdigit():
        return t
    tgl8 = x[:8].translate(mirip)
    if not tgl8.isdigit():
        return t
    if tgl is not None:
        ref8 = tgl.strftime("%Y%m%d")
        if sum(1 for a, b in zip(tgl8, ref8) if a != b) <= 2:
            tgl8 = ref8
    mid = x[8:-9]
    kand = [b + "010O0" for b in KODE_BANK_REF]
    m = difflib.get_close_matches(mid.upper().replace("!", "I").replace("|", "I").replace("/", "I"), kand, n=1, cutoff=0.7)
    if not m:
        return t
    return tgl8 + m[0] + ekor


def _scan_tanggal(teks, tahun):
    out = []
    for t in teks:
        m = re.search(r"(\d{2})-(\d{2})$", t or "")
        d = None
        if m:
            try:
                d = dt.date(tahun, int(m.group(1)), int(m.group(2)))
            except ValueError:
                d = None
        out.append(d)
    # tanggal harus tidak menurun: ambil rangkaian naik terpanjang, sisanya (salah baca) diisi tetangga terdekat
    n = len(out)
    idx = [i for i in range(n) if out[i]]
    best, prev = {}, {}
    for a, i in enumerate(idx):
        best[i], prev[i] = 1, None
        for j in idx[:a]:
            if out[j] <= out[i] and best[j] + 1 > best[i]:
                best[i], prev[i] = best[j] + 1, j
    if not idx:
        return out
    k = max(idx, key=lambda i: best[i])
    ok = set()
    while k is not None:
        ok.add(k)
        k = prev[k]
    hasil, last = [], None
    for i in range(n):
        if i in ok:
            last = out[i]
        hasil.append(out[i] if i in ok else last)
    nxt = None
    for i in range(n - 1, -1, -1):
        if hasil[i] is None:
            hasil[i] = nxt
        else:
            nxt = hasil[i]
    return hasil


def _scan_jenis_ket(ket):
    """Jenis (C/D) yang pasti dari nama kode transaksi; None bila ambigu (mis. MCM InhouseTrf)."""
    k = re.sub(r"\s+", " ", (ket or "").upper())
    for kw, j in (("BIFAST OUT", "D"), ("BIFAST INC", "C"), ("SPLIT FEE", "D"), ("BIAYA", "D"), ("BUNGA", "C"),
                  ("PAJAK", "D"), ("UBP", "D"), ("MONTHLY", "D"), ("CASH DEP", "C"), ("ATM-MP", "C")):
        if kw in k:
            return j
    return None


def _scan_selaras(pb):
    """Kolom angka (Amount/Saldo) bisa bergeser 1-2 baris terhadap kolom kiri (teks Tgl/Ket/Jenis/Remark).
    Cari pergeseran yang membuat rantai saldo (|selisih saldo| = nominal) dan jenis C/D saling cocok."""
    n = len(pb)
    A = [b["amount"] for b in pb]
    S = [b["saldo"] for b in pb]
    SA = [b["sel"].get("Amount") for b in pb]
    SS = [b["sel"].get("Saldo") for b in pb]
    J = []
    for b in pb:
        j = (b["jenis"] or "").strip()[:1]
        J.append(j if j in ("C", "D") else _scan_jenis_ket(b.get("ket")))
    at = lambda L, i: L[i] if 0 <= i < n else None                          # noqa: E731
    pergeseran = range(-3, 4)
    # 1) Amount relatif terhadap Saldo
    da = max(pergeseran, key=lambda d: (sum(1 for i in range(1, n) if S[i] is not None and S[i - 1] is not None
                                           and at(A, i + d) is not None and abs(S[i] - S[i - 1]) == at(A, i + d)), -abs(d)))
    # 2) kolom kiri (jenis C/D) relatif terhadap pasangan Amount/Saldo
    def skor_j(d):
        sc = 0
        for i in range(1, n):
            if S[i] is None or S[i - 1] is None or S[i] == S[i - 1]:
                continue
            j = at(J, i + d)
            if j and j == ("C" if S[i] > S[i - 1] else "D"):
                sc += 1
        return sc
    dj = max(pergeseran, key=lambda d: (skor_j(d), -abs(d)))
    # baris kiri j berpasangan dengan baris kanan i = j - dj
    for j, b in enumerate(pb):
        i = j - dj
        b["amount"] = at(A, i + da)
        b["saldo"] = at(S, i)
        b["sel"] = dict(b["sel"], Amount=at(SA, i + da), Saldo=at(SS, i))
    return da, dj


def _scan_alt(b, field):
    """Baca ulang sel Amount/Saldo dengan beberapa variasi skala/ambang; hanya dipanggil untuk baris yang meragukan."""
    cache = b.setdefault("_alt", {})
    if field in cache:
        return cache[field]
    cell = (b.get("sel") or {}).get("Amount" if field == "amount" else "Saldo")
    hasil = []
    if cell is not None and cell.size:
        cv2, np, pyt, _ = _scan_impor()
        for sk in (0.8, 1.0, 1.25, 1.6):
            g = cv2.resize(cell, None, fx=sk, fy=sk, interpolation=cv2.INTER_CUBIC) if sk != 1.0 else cell
            for biner in (False, True):
                gg = cv2.threshold(g, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1] if biner else g
                gg = cv2.copyMakeBorder(gg, 12, 12, 24, 24, cv2.BORDER_CONSTANT, value=255)
                try:
                    t = pyt.image_to_string(gg, config="--psm 7 -c tessedit_char_whitelist=0123456789,.")
                except Exception:  # noqa
                    continue
                v = _scan_angka(t)
                if v is not None and v not in hasil:
                    hasil.append(v)
    cache[field] = hasil
    return hasil


def _scan_rekonsiliasi(baris, catatan, alt=None):
    """Cocokkan jenis (D/C), nominal dan saldo dengan rantai saldo (saldo = saldo sebelumnya +/- nominal).
    Nilai OCR yang salah diganti nilai yang membuat rantai cocok persis; baris yang tetap meragukan diberi cek=True.
    Kembalikan saldo awal (diturunkan dari baris pertama)."""
    n = len(baris)
    sgn = lambda j: 1 if j == "C" else -1                                   # noqa: E731

    def jenis_opsi(b):
        # jenis dari nama transaksi (BIFAST Out, Pajak, ...) pasti; selain itu huruf C/D hasil OCR boleh salah baca,
        # jadi kedua kemungkinan dicoba dan rantai saldo yang menentukan
        jk = _scan_jenis_ket(b.get("ket"))
        return [jk] if jk else ["C", "D"]

    def himpunan(b, f, pakai_alt):
        v = [b[f]] if b[f] is not None else []
        if pakai_alt and alt:
            v += [x for x in alt(b, "amount" if f == "amount" else "saldo") if x not in v]
        return v

    def jenis_ef(b):
        if b["jenis"] in ("C", "D"):
            return b["jenis"]
        return _scan_jenis_ket(b.get("ket"))

    def konsisten(prev, b):
        j = jenis_ef(b)
        return (prev is not None and j in ("C", "D") and b["amount"] is not None
                and b["saldo"] is not None and prev + sgn(j) * b["amount"] == b["saldo"])

    def tanpa_sen(b):
        k = re.sub(r"\s+", " ", (b.get("ket") or "").upper())
        return any(x in k for x in ("BIFAST", "MCM", "SPLIT FEE", "BIAYA", "UBP", "CASH DEP", "ATM-MP", "MONTHLY"))

    def kandidat(prev, b, pakai_alt):
        A, S, J = himpunan(b, "amount", pakai_alt), himpunan(b, "saldo", pakai_alt), jenis_opsi(b)
        out = {}
        for j in J:
            for a in A:
                sc = prev + sgn(j) * a
                if sc in S:
                    out[(j, a, sc)] = 3                                       # nominal & saldo cocok satu sama lain
                else:
                    out.setdefault((j, a, sc), 1.5 if S else 1)               # saldo salah/tak terbaca -> dihitung dari nominal
        for sv in S:
            d = sv - prev
            if d != 0 and ("C" if d > 0 else "D") in J:
                key = ("C" if d > 0 else "D", abs(d), sv)
                out[key] = max(out.get(key, 0), 2 if (b["amount"] is not None and abs(d) != b["amount"]) or not A else 3)
        return out

    def pilih(prev, b, nxt, pakai_alt):
        kd = kandidat(prev, b, pakai_alt)
        if not kd:
            return None
        def skor(it):
            (j, a, sv), nilai = it
            lanjut = 0
            if nxt is not None:
                if konsisten(sv, nxt):
                    lanjut = 2
                elif nxt["saldo"] is not None and nxt["amount"] is not None:
                    lanjut = 0
                else:
                    lanjut = 1
            asli = (b["amount"] == a) + (b["saldo"] == sv) + (b["jenis"] == j)
            sen = 0.3 if b["jenis"] == j else 0.0
            if tanpa_sen(b):
                sen += 0.5 if a % 1 == 0 else -1.0                          # transfer/biaya lazimnya kelipatan .00
            return (nilai + lanjut + sen, asli)
        (j, a, sv), nilai = max(kd.items(), key=skor)
        return j, a, sv, nilai, skor(((j, a, sv), nilai))[0]

    prev, awal, pending = None, None, []
    for i, b in enumerate(baris):
        nxt = baris[i + 1] if i + 1 < n else None
        if prev is None:                                  # baris pertama: saldo awal diturunkan dari baris ini
            for pakai_alt in (False, True):
                ops = []
                for sv in himpunan(b, "saldo", pakai_alt):
                    for a in himpunan(b, "amount", pakai_alt):
                        for j in jenis_opsi(b):
                            ok = nxt is not None and konsisten(sv, nxt)
                            ops.append((ok, sv, a, j))
                if ops:
                    ops.sort(key=lambda x: (not x[0], x[3] != b["jenis"]))      # utamakan yang nyambung ke baris berikut, lalu jenis hasil baca
                    ok, sv, a, j = ops[0]
                    if ok or pakai_alt or b["jenis"] in ("C", "D") and b["amount"] is not None and b["saldo"] is not None:
                        awal = sv - sgn(j) * a
                        b.update(jenis=j, amount=a, saldo=sv)
                        prev = sv
                        break
            if prev is None:
                b["cek"] = True
                catatan.append(f"Baris {i + 1}: nominal/saldo tidak terbaca")
            continue
        if not pending and konsisten(prev, b):
            b["jenis"] = jenis_ef(b)
            prev = b["saldo"]
            continue
        # ada baris sebelumnya yang hilang total: selisihnya dibebankan ke baris hilang itu
        if pending:
            hasil = None
            for pakai_alt in (False, True):
                for sv in himpunan(b, "saldo", pakai_alt):
                    for a in himpunan(b, "amount", pakai_alt):
                        for j in jenis_opsi(b):
                            x = sv - prev - sgn(j) * a
                            if x != 0 and len(pending) == 1:
                                hasil = (j, a, sv, x)
                                break
                        if hasil: break
                    if hasil: break
                if hasil: break
            if hasil:
                j, a, sv, x = hasil
                pb = pending[0]
                pb.update(jenis="C" if x > 0 else "D", amount=abs(x), saldo=prev + x, cek=True, koreksi=("hilang",))
                b.update(jenis=j, amount=a, saldo=sv)
                prev = sv
                pending = []
                continue
            for pb in pending:
                pb["cek"] = True
                catatan.append(f"Baris {baris.index(pb) + 1}: tidak terbaca sama sekali dan tidak bisa dihitung")
            pending = []
        c = pilih(prev, b, nxt, False)
        lanjut_putus = (c is not None and nxt is not None and nxt["amount"] is not None
                        and nxt["saldo"] is not None and not konsisten(c[2], nxt))
        if c is None or c[3] < 3 or lanjut_putus:
            c2 = pilih(prev, b, nxt, True)
            if c2 is not None and (c is None or c2[4] > c[4]):
                c = c2
        if c is None:
            pending.append(b)
            continue
        j, a, sv, nilai, tot = c
        asal = (b["jenis"], b["amount"], b["saldo"])
        b.update(jenis=j, amount=a, saldo=sv)
        if asal != (j, a, sv):
            b["koreksi"] = asal
        if nilai < 3 and tot < 4:
            b["cek"] = True
        prev = sv
    for pb in pending:
        pb["cek"] = True
        catatan.append(f"Baris {baris.index(pb) + 1}: tidak terbaca sama sekali, dilewati")
    return awal


def baca_mandiri_scan(path):
    cv2, np, pytesseract, pdfium = _scan_impor()
    r = Rekap()
    r.bank = "Mandiri"
    doc = pdfium.PdfDocument(path)
    baris = []
    sampel_nama, sampel_rek = [], []
    for ip in range(len(doc)):
        pg = doc[ip]
        arr = None
        try:        # ambil gambar aslinya langsung (resolusi asli, tanpa margin halaman)
            objs = list(pg.get_objects(filter=[pdfium.raw.FPDF_PAGEOBJ_IMAGE]))
            if objs:
                a = max((o.get_bitmap(render=False).to_numpy() for o in objs), key=lambda x: x.shape[0] * x.shape[1])
                arr = cv2.cvtColor(a, cv2.COLOR_BGR2GRAY) if a.ndim == 3 and a.shape[2] >= 3 else (a[:, :, 0] if a.ndim == 3 else a)
        except Exception:  # noqa
            arr = None
        if arr is None:
            arr = np.array(pg.render(scale=2.0, grayscale=True).to_pil().convert("L"))
        arr = cv2.resize(arr, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
        kolom = ["Tgl", "Ket", "Jenis", "Remark", "Amount", "Saldo"] + (["Nama", "NoRek"] if ip == 0 else [])
        _PROGRESS(f"  OCR foto halaman {ip + 1} dari {len(doc)} ... (butuh sekitar 20-60 detik per halaman)")
        bands, data, sel = _scan_halaman(arr, kolom)
        pb = []
        for i in range(len(bands)):
            pb.append(dict(
                hal=ip + 1, no=i + 1, tgl_t=data["Tgl"][i][0], ket=data["Ket"][i][0],
                jenis=(data["Jenis"][i][0].strip()[:1] or None), remark=data["Remark"][i][0],
                conf=data["Remark"][i][1], amount=_scan_angka(data["Amount"][i][0]),
                saldo=_scan_angka(data["Saldo"][i][0]),
                sel={k: v[i] for k, v in sel.items()}))
        _scan_selaras(pb)
        for k, b in enumerate(pb):
            padding = k < 2 or k >= len(pb) - 2
            ada_tgl = bool(re.search(r"\d{4}-\d{2}-\d{2}", b["tgl_t"] or ""))
            judul = bool(re.search(r"(?i)ket\.?\s*kode|kode\s*trans|tanggal|jenis\s*trans|cifno", (b["ket"] or "") + " " + (b["tgl_t"] or "")))
            if judul and not ada_tgl:                      # baris judul kolom (Cifno, Nama, ...) bukan transaksi
                continue
            if not ada_tgl and b["amount"] is None and b["saldo"] is None:     # derau / judul yang terbaca kacau
                continue
            if padding and not ada_tgl and len((b["ket"] or "").strip()) < 3:
                continue
            baris.append(b)
        if ip == 0:
            sampel_nama = [data["Nama"][i][0] for i in range(len(bands))]
            sampel_rek = [data["NoRek"][i][0] for i in range(len(bands))]
        del arr, sel
        pg.close()
    doc.close()
    if not baris:
        raise RuntimeError("Tidak ada baris transaksi yang terbaca dari PDF foto.")

    from collections import Counter

    def suara(daftar, panjang_min):
        daftar = [re.sub(r"\s+", " ", x).strip() for x in daftar if x and len(x.strip()) >= panjang_min]
        if not daftar:
            return ""
        pj = Counter(len(x) for x in daftar).most_common(1)[0][0]
        daftar = [x for x in daftar if len(x) == pj]
        return "".join(Counter(x[k] for x in daftar).most_common(1)[0][0] for k in range(pj))

    r.no_rek = suara([re.sub(r"\D", "", x) for x in sampel_rek], 10)
    r.nama = suara([x.upper() for x in sampel_nama], 3)
    tahun_c = Counter(int(m.group(1)) for b in baris for m in [re.search(r"(20\d{2})-\d{2}-\d{2}", b["tgl_t"])] if m)
    tahun = tahun_c.most_common(1)[0][0] if tahun_c else dt.date.today().year
    tgl = _scan_tanggal([b["tgl_t"] for b in baris], tahun)
    for b, t in zip(baris, tgl):
        b["tgl"] = t
    # kode transaksi: samakan penulisan dengan yang paling sering muncul
    import difflib
    norm = lambda x: re.sub(r"[^a-z0-9]", "", x.lower())
    cnt = Counter(re.sub(r"\s+", " ", b["ket"]).strip() for b in baris)
    kanon = [k for k, v in cnt.items() if v >= 3]
    kamus = list(dict.fromkeys(kanon + SCAN_KET_UMUM))
    for b in baris:
        k = re.sub(r"\s+", " ", b["ket"]).strip()
        if k not in kamus:
            m = difflib.get_close_matches(norm(k), [norm(x) for x in kamus], n=1, cutoff=0.5)
            if m:
                k = kamus[[norm(x) for x in kamus].index(m[0])]
        b["ket"] = k
    if not any(("MCM" in b["ket"].upper() or "CS-CS" in b["ket"].upper() or "CS-GL" in b["ket"].upper()) for b in baris):
        raise RuntimeError("Format PDF foto ini tidak dikenali (bukan tabel mutasi Mandiri).")
    # referensi transaksi
    for b in baris:
        b["remark"] = _scan_fix_ref(b["remark"])
        if "BIFAST" in b["ket"].upper() or "NIB" in b["ket"].upper() or "CASA" in b["ket"].upper():
            b["remark"] = _scan_fix_ref2(b["remark"], b.get("tgl")) if "BIFAST" in b["ket"].upper() else b["remark"]
    pola_pasang = re.compile(r"^\d{8}[A-Z0-9]{8}010O0\d{9}$")
    for i in range(len(baris) - 1):                       # pasangan BIFAST: salin referensi utuh ke pasangannya
        a, c = baris[i], baris[i + 1]
        if "BIFAST" in a["ket"].upper() and a["ket"] == c["ket"]:
            oa, oc = bool(pola_pasang.match(a["remark"] or "")), bool(pola_pasang.match(c["remark"] or ""))
            if oa != oc:
                import difflib as _dl
                if _dl.SequenceMatcher(None, a["remark"] or "", c["remark"] or "").ratio() >= 0.5:
                    if oa:
                        c["remark"] = a["remark"]
                    else:
                        a["remark"] = c["remark"]
    for i in range(len(baris) - 1):                       # pasangan BIFAST (transfer + biaya) memakai referensi sama
        a, c = baris[i], baris[i + 1]
        if "BIFAST" in a["ket"].upper() and a["ket"] == c["ket"] and a["remark"] != c["remark"] and len(a["remark"]) == 30 == len(c["remark"]):
            if sum(1 for x, y in zip(a["remark"], c["remark"]) if x != y) <= 4:
                pilih = a["remark"] if a["conf"] >= c["conf"] else c["remark"]
                a["remark"] = c["remark"] = pilih
    catatan = []
    awal = _scan_rekonsiliasi(baris, catatan, _scan_alt)
    # saldo baris terakhir yang terpotong di foto: sudah diisi dari rekonsiliasi (saldo = sebelumnya +/- nominal)
    r.catatan = catatan
    r.perlu_cek = bool(catatan) or any(b.get("cek") for b in baris)
    perbaikan = [b for b in baris if b.get("koreksi")]
    r.catatan_info = [f"Saldo awal ({awal:,.2f}) dihitung dari saldo baris pertama karena tidak tercetak di PDF"] if awal is not None else []
    if perbaikan:
        r.catatan_info.append(f"{len(perbaikan)} baris angkanya diperbaiki otomatis dari saldo berjalan (salah baca OCR): "
                              + ", ".join(f"hal {b['hal']} no {b['no']}" for b in perbaikan[:15]) + (" ..." if len(perbaikan) > 15 else ""))
    rendah = [b for b in baris if b["remark"] and b["conf"] < 55]
    if rendah:
        r.catatan_info.append(f"{len(rendah)} teks Remark kurang yakin (OCR); periksa manual: "
                              + ", ".join(f"hal {b['hal']} no {b['no']}" for b in rendah[:20]) + (" ..." if len(rendah) > 20 else ""))
    r.saldo_awal = awal if awal is not None else Decimal(0)
    pola_ref = re.compile(r"^\d{8}[A-Z0-9]{8}010O0\d{9}$")
    n_teks = 0
    for b in baris:
        k = (b["ket"] or "").upper()
        if ("BIFAST" in k) and not pola_ref.match(re.sub(r"\s+", "", b["remark"] or "")):
            b["cek_teks"] = True
            b["cek"] = True
            n_teks += 1
    if n_teks:
        r.catatan_info.append(f"{n_teks} baris BIFAST nomor referensinya tidak terbaca utuh (ditandai kuning); angkanya tetap aman karena dijaga saldo, tapi teks referensi perlu dicek/diketik ulang")
    for b in baris:
        if b["amount"] is None or b["jenis"] not in ("C", "D"):
            continue
        r.transaksi.append(dict(tgl=b["tgl"], uraian=(b["ket"] + (" " + b["remark"] if b["remark"] else "")).strip(),
                                masuk=b["amount"] if b["jenis"] == "C" else Decimal(0),
                                keluar=b["amount"] if b["jenis"] == "D" else Decimal(0), saldo_pdf=b["saldo"],
                                periksa=bool(b.get("cek"))))
    r.perlu_cek = any(t.get("periksa") for t in r.transaksi) or bool(r.catatan)
    ts = [t["tgl"] for t in r.transaksi if t["tgl"]]
    first, last = min(ts), max(ts)
    r.periode_awal = dt.date(first.year, first.month, 1)
    nxt = dt.date(last.year + (last.month == 12), last.month % 12 + 1, 1)
    r.periode_akhir = nxt - dt.timedelta(days=1)
    return r


# ----------------------------------------------------------------------------- MANDIRI Livin' (e-Statement tabungan, PDF teks)
def baca_mandiri_livin(pdf):
    """e-Statement dari aplikasi Livin' by Mandiri: No | Tanggal+jam | Keterangan | Nominal (+/-) | Saldo. Angka format 1.234.567,89."""
    r = Rekap()
    r.bank = "Mandiri"
    RE_RP = re.compile(r"[+-]?\d{1,3}(?:\.\d{3})*,\d{2}")

    def rp(t):
        return Decimal(t.replace("+", "").replace(".", "").replace(",", "."))

    transaksi = []
    for p in pdf.pages:
        kata = p.extract_words(keep_blank_chars=False, use_text_flow=False)
        try:
            p.flush_cache()
        except Exception:  # noqa
            pass
        if p.page_number == 1:
            def baris_label(awal):
                lb = next((w for w in kata if w["text"].startswith(awal) and w["x0"] < 320), None)
                return lb
            for w in kata:
                if w["text"] == "Nama/Name":
                    r.nama = " ".join(x["text"] for x in sorted(kata, key=lambda x: x["x0"])
                                      if abs(x["top"] - w["top"]) < 3 and 120 < x["x0"] < 230)
                elif w["text"] == "Periode/Period":
                    teks = " ".join(x["text"] for x in sorted(kata, key=lambda x: x["x0"])
                                    if abs(x["top"] - w["top"]) < 3 and x["x0"] > 330)
                    m = re.match(r"(\d{2}) (\w{3}) (\d{4}) - (\d{2}) (\w{3}) (\d{4})", teks)
                    if m:
                        r.periode_awal = dt.date(int(m[3]), BULAN[m[2].lower()], int(m[1]))
                        r.periode_akhir = dt.date(int(m[6]), BULAN[m[5].lower()], int(m[4]))
                elif w["text"].startswith("Rekening/Account"):
                    cand = [x for x in kata if re.fullmatch(r"\d{8,}", x["text"]) and 150 < x["x0"] < 300
                            and abs(x["top"] - w["top"]) < 8]
                    if cand:
                        r.no_rek = cand[0]["text"]
                elif w["text"] in ("Awal/Initial", "Masuk/Incoming", "Keluar/Outgoing", "Akhir/Closing") and w["x0"] > 290:
                    nilai = [x for x in kata if abs(x["top"] - w["top"]) < 4 and x["x0"] > 495 and RE_RP.fullmatch(x["text"])]
                    if nilai:
                        v = rp(nilai[0]["text"])
                        if w["text"].startswith("Awal"):
                            r.saldo_awal = v
                        elif w["text"].startswith("Masuk"):
                            r.total_masuk_pdf = v
                        elif w["text"].startswith("Keluar"):
                            r.total_keluar_pdf = v
                        else:
                            r.saldo_akhir_pdf = v
        head = next((w for w in kata if w["text"] == "Remarks" and w["x0"] > 100), None)
        if head is None:
            continue
        badan = [w for w in kata if w["top"] > head["top"] + 8 and w["top"] < 800]
        tops = sorted({round(w["top"], 1) for w in badan})
        blok, cur = [], []
        for t in tops:
            if cur and t - cur[-1] > 18:
                blok.append(cur); cur = []
            cur.append(t)
        if cur:
            blok.append(cur)
        for tb in blok:
            ws = [w for w in badan if tb[0] - 0.05 <= round(w["top"], 1) <= tb[-1] + 0.05]
            no = next((w for w in ws if w["x0"] < 40 and re.fullmatch(r"\d{1,5}", w["text"])), None)
            nom = next((w for w in ws if 370 <= w["x1"] <= 445 and RE_RP.fullmatch(w["text"])), None)
            sal = next((w for w in ws if w["x1"] > 540 and RE_RP.fullmatch(w["text"])), None)
            if no is None or nom is None or sal is None:
                continue
            kiri = " ".join(w["text"] for w in sorted((w for w in ws if 45 <= w["x0"] < 110), key=lambda w: (round(w["top"]), w["x0"])))
            m = re.search(r"(\d{1,2}) (\w{3}) (\d{4})", kiri)
            tgl = dt.date(int(m[3]), BULAN[m[2].lower()], int(m[1]))
            rem = sorted((w for w in ws if 118 <= w["x0"] < 375 and not RE_RP.fullmatch(w["text"])),
                         key=lambda w: (round(w["top"] / 2), w["x0"]))
            baris, kunci = [], None
            for w in rem:
                k = round(w["top"] / 2)
                if k != kunci:
                    baris.append([]); kunci = k
                baris[-1].append(w["text"])
            nilai = rp(nom["text"])
            transaksi.append(dict(no=int(no["text"]), tgl=tgl, uraian=" ".join(" ".join(b) for b in baris).strip(),
                                  masuk=nilai if nilai > 0 else Decimal(0), keluar=-nilai if nilai < 0 else Decimal(0),
                                  saldo_pdf=rp(sal["text"])))
    r.transaksi = transaksi
    for a, b in zip(transaksi, transaksi[1:]):
        if b["no"] != a["no"] + 1:
            r.catatan.append(f"Nomor urut transaksi loncat dari {a['no']} ke {b['no']} (ada baris yang tidak terbaca?)")
    if transaksi and transaksi[0]["no"] != 1:
        r.catatan.append(f"Nomor urut transaksi mulai dari {transaksi[0]['no']}, bukan 1")
    r.catatan_info.append(f"Jumlah transaksi sesuai nomor urut terakhir di PDF: {transaksi[-1]['no'] if transaksi else 0}")
    return r


# ----------------------------------------------------------------------------- BRI (IBIZ - Laporan Transaksi Finansial)
def baca_bri(pdf):
    """BRI IBIZ 'Laporan Transaksi Finansial': Tanggal+jam | Uraian (1-3 baris) | Teller | Debet | Kredit | Saldo."""
    r = Rekap()
    r.bank = "BRI"
    RE_AMT = re.compile(r"[\d,]+\.\d{2}")
    RE_TGL = re.compile(r"\d{2}/\d{2}/\d{2}")
    transaksi, cur, tops_prev = [], None, None
    for p in pdf.pages:
        kata = p.extract_words(keep_blank_chars=False, use_text_flow=False)
        try:
            p.flush_cache()
        except Exception:  # noqa
            pass
        kata.sort(key=lambda w: (round(w["top"]), w["x0"]))
        if p.page_number == 1:
            for w in kata:
                if w["text"] == "Kepada" and not r.nama:
                    ys = [x for x in kata if 120 < x["top"] < 145 and x["x0"] < 300]
                    r.nama = " ".join(x["text"] for x in sorted(ys, key=lambda x: x["x0"])).strip()
                elif re.fullmatch(r"\d{12,16}", w["text"]) and w["x0"] < 200 and 200 < w["top"] < 230 and not r.no_rek:
                    r.no_rek = w["text"]
                elif w["text"] == "Periode" and w["x0"] > 300:
                    t = " ".join(x["text"] for x in sorted((x for x in kata if abs(x["top"] - w["top"]) < 3 and x["x0"] > 420), key=lambda x: x["x0"]))
                    m = re.match(r"(\d{2})/(\d{2})/(\d{2}) - (\d{2})/(\d{2})/(\d{2})", t)
                    if m:
                        r.periode_awal = dt.date(2000 + int(m[3]), int(m[2]), int(m[1]))
                        r.periode_akhir = dt.date(2000 + int(m[6]), int(m[5]), int(m[4]))
        head = next((w for w in kata if w["text"] == "Uraian" and w["x0"] > 100), None)
        if head is None:
            continue
        # ringkasan di halaman terakhir
        aw = next((w for w in kata if w["text"] == "Opening" and w["x0"] < 120), None)
        batas = aw["top"] - 20 if aw else 790
        for lab in [w for w in kata if w["text"] == "Opening" and w["x0"] < 120]:
            ang = sorted((x for x in kata if RE_AMT.fullmatch(x["text"]) and lab["top"] + 8 < x["top"] < lab["top"] + 30), key=lambda x: x["x0"])
            if len(ang) >= 4:
                nilai = [Decimal(a["text"].replace(",", "")) for a in ang[:4]]
                r.saldo_awal, r.total_keluar_pdf, r.total_masuk_pdf, r.saldo_akhir_pdf = nilai
        badan = [w for w in kata if w["top"] > head["top"] + 18 and w["top"] < min(batas, 790)]
        baris = {}
        for w in badan:
            baris.setdefault(round(w["top"]), []).append(w)
        tops_prev = None
        for top in sorted(baris):
            ws = sorted(baris[top], key=lambda w: w["x0"])
            mulai = [w for w in ws if w["x0"] < 45 and RE_TGL.fullmatch(w["text"])]
            if mulai:
                d, m_, y = (int(x) for x in mulai[0]["text"].split("/"))
                tgl = dt.date(2000 + y, m_, d)
                desk = [w["text"] for w in ws if 105 <= w["x0"] < 296 and not RE_AMT.fullmatch(w["text"])]
                amt = [w for w in ws if RE_AMT.fullmatch(w["text"]) and w["x0"] > 330]
                deb = next((Decimal(w["text"].replace(",", "")) for w in amt if w["x1"] <= 450), Decimal(0))
                kre = next((Decimal(w["text"].replace(",", "")) for w in amt if 450 < w["x1"] <= 548), Decimal(0))
                sal = next((Decimal(w["text"].replace(",", "")) for w in amt if w["x1"] > 548), None)
                cur = dict(tgl=tgl, desk=[" ".join(desk)], masuk=kre, keluar=deb, saldo_pdf=sal)
                transaksi.append(cur)
            elif cur is not None and tops_prev is not None and top - tops_prev <= 14:
                t = " ".join(w["text"] for w in ws if 105 <= w["x0"] < 296)
                if t:
                    cur["desk"].append(t)
            tops_prev = top
    for t in transaksi:
        t["uraian"] = " ".join(x for x in t.pop("desk") if x).strip()
    r.transaksi = transaksi
    return r


# ----------------------------------------------------------------------------- BNI REKENING KORAN (CR60PR, format lama)
def baca_bni_koran(pdf):
    """BNI 'REKENING KORAN' (CR60PR): TGL.TRANS | TGL.VALUTA | NO.DOKUMEN | URAIAN (1 baris utama + baris rincian) | MUTASI D/K | SALDO.
    Semua baris rincian di bawah baris utama (TO ACCT, FROM ACCT, nomor referensi, DARI CAB ...) dimasukkan ke URAIAN.
    Baris rincian di puncak halaman (sebelum transaksi pertama) adalah lanjutan transaksi terakhir halaman sebelumnya."""
    r = Rekap()
    r.bank = "BNI"
    RE_TGL = re.compile(r"\d{2}/\d{2}/\d{4}")
    RE_AMT = re.compile(r"[\d,]+\.\d{2}")
    transaksi = []
    for p in pdf.pages:
        kata = p.extract_words(keep_blank_chars=False, use_text_flow=False)
        try:
            p.flush_cache()
        except Exception:  # noqa
            pass
        if p.page_number == 1 or not r.no_rek:
            for w in kata:
                if w["text"] == "REKENING" and w["x0"] > 390 and w["x0"] < 410:
                    nx = [x for x in kata if abs(x["top"] - w["top"]) < 3 and x["x0"] > 440 and re.fullmatch(r"\d{6,}", x["text"])]
                    if nx and not r.no_rek:
                        r.no_rek = nx[0]["text"]
                if w["text"] == "YTH" and not r.nama:
                    ys = [x for x in kata if w["top"] + 4 < x["top"] < w["top"] + 14 and x["x0"] < 300]
                    nm = " ".join(x["text"] for x in sorted(ys, key=lambda x: x["x0"]))
                    r.nama = re.sub(r"^(Ibu|Bapak|Bpk|Sdr|Sdri|Tuan|Nyonya|Tn|Ny)\.?\s+", "", nm, flags=re.I).strip()
        garis = next((w for w in kata if re.fullmatch(r"=+", w["text"])), None)
        if garis is None:
            continue
        foot = [w["top"] for w in kata if w["text"] == "-" and w["x0"] < 45 and w["top"] > garis["top"] + 40]
        batas = min(foot) - 2 if foot else 790
        baris = {}
        for w in kata:
            if garis["top"] + 3 < w["top"] < batas:
                baris.setdefault(round(w["top"] / 2), []).append(w)
        ada_utama = False
        for k in sorted(baris):
            ws = sorted(baris[k], key=lambda w: w["x0"])
            tk = [w["text"] for w in ws]
            if len(ws) >= 5 and ws[0]["x0"] < 60 and RE_TGL.fullmatch(tk[0]) and RE_TGL.fullmatch(tk[1]):
                ada_utama = True
                d, m_, y = (int(x) for x in tk[0].split("/"))
                dok = tk[2]
                # cari angka mutasi (diikuti D/K) dan saldo
                idx = next((i for i, w in enumerate(ws) if i >= 3 and RE_AMT.fullmatch(w["text"]) and i + 1 < len(ws) and ws[i + 1]["text"] in ("D", "K")), None)
                if idx is None:
                    raise ValueError(f"Baris transaksi tidak punya nominal D/K: {' '.join(tk)}")
                nominal = Decimal(ws[idx]["text"].replace(",", ""))
                dk = ws[idx + 1]["text"]
                saldo = next((Decimal(w["text"].replace(",", "")) for w in ws[idx + 2:] if RE_AMT.fullmatch(w["text"])), None)
                utama = " ".join(w["text"] for w in ws[3:idx])
                transaksi.append(dict(tgl=dt.date(y, m_, d), dok=dok, utama=utama, rincian=[],
                                      masuk=nominal if dk == "K" else Decimal(0), keluar=nominal if dk == "D" else Decimal(0),
                                      saldo_pdf=saldo))
            else:
                teks = " ".join(w["text"] for w in ws).strip()
                if teks and transaksi:
                    transaksi[-1]["rincian"].append(teks)      # termasuk lanjutan di puncak halaman berikutnya
    for t in transaksi:
        # format: NO.DOKUMEN + URAIAN MUTASI + semua baris rincian (TO/FROM ACCT, referensi, DARI CAB ...); tanggal valuta tidak dimasukkan
        t["uraian"] = " ".join([t.pop("dok"), t.pop("utama")] + t.pop("rincian")).strip()
    r.transaksi = transaksi
    if transaksi and transaksi[0].get("saldo_pdf") is not None:
        t0 = transaksi[0]
        r.saldo_awal = t0["saldo_pdf"] - t0["masuk"] + t0["keluar"]      # saldo sebelum transaksi pertama di PDF
        r.catatan_info.append("Saldo awal dihitung dari saldo transaksi pertama (tidak tercetak di rekening koran)")
    return r


# ----------------------------------------------------------------------------- PEMBACA UMUM (format bank belum dikenal)
# Dipakai bila PDF tidak cocok dengan pembaca khusus mana pun. Bekerja untuk PDF teks MAUPUN PDF foto/scan (OCR):
#  1. kata dikelompokkan jadi baris, baris jadi blok transaksi (rincian di atas/bawah baris utama ikut terbawa),
#  2. kolom angka (nominal & saldo) dicari dari posisi kanan angka, lalu arah masuk/keluar ditentukan oleh
#     RANTAI SALDO (saldo = saldo sebelumnya + masuk - keluar): beberapa hipotesis diuji, yang paling cocok dipilih,
#  3. hasil SELALU ditandai "perlu dicek"; baris yang rantai saldonya putus diberi warna kuning di kolom URAIAN.
RE_AMT_U = re.compile(r"^([+\-]?\(?(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}\)?-?)(D|DB|DR|K|CR|C)?$", re.I)
RE_INT_U = re.compile(r"^((?:[+\-]?\d{1,3}(?:[.,]\d{3})+)|(?:[+\-]\d{1,3}))(D|DB|DR|K|CR|C)?$", re.I)
RE_JAM_U = re.compile(r"^\d{1,2}:\d{2}(:\d{2})?$")
SUF_KELUAR_U = {"D", "DB", "DR"}
SUF_MASUK_U = {"K", "CR", "C"}
KATA_JUDUL_U = {"TANGGAL", "TGL", "DATE", "KETERANGAN", "URAIAN", "REMARKS", "REMARK", "DESCRIPTION", "DEBET", "DEBIT",
                "KREDIT", "CREDIT", "SALDO", "BALANCE", "MUTASI", "NOMINAL", "AMOUNT", "TELLER", "CBG", "DOKUMEN",
                "VALUTA", "TRANSAKSI", "KODE", "TRANSACTION", "USER", "NO", "JENIS", "CIFNO", "POSTING", "REFERENCE"}
KATA_FOOTER_U = re.compile(r"(?i)halaman|page\s*\d|bersambung|created by|apabila|catatan|dicetak|terbilang|disclaimer|"
                           r"saldo awal|saldo akhir|opening balance|closing balance|total |jumlah |mutasi (cr|db)")
BANK_U = [("BANK CENTRAL ASIA", "BCA"), ("BCA", "BCA"), ("BANK NEGARA INDONESIA", "BNI"), ("BNI", "BNI"),
          ("BANK RAKYAT INDONESIA", "BRI"), ("BRI", "BRI"), ("BANK MANDIRI", "MANDIRI"), ("MANDIRI", "MANDIRI"),
          ("CIMB", "CIMB NIAGA"), ("DANAMON", "DANAMON"), ("PERMATA", "PERMATA"), ("TABUNGAN NEGARA", "BTN"),
          ("BTN", "BTN"), ("SYARIAH INDONESIA", "BSI"), ("BSI", "BSI"), ("MEGA", "MEGA"), ("JAGO", "JAGO"),
          ("OCBC", "OCBC"), ("PANIN", "PANIN"), ("MAYBANK", "MAYBANK"), ("BUKOPIN", "BUKOPIN"), ("JATENG", "BPD JATENG"),
          ("BANK DKI", "DKI"), ("SEABANK", "SEABANK"), ("MUAMALAT", "MUAMALAT"), ("UOB", "UOB"), ("HSBC", "HSBC"),
          ("BANK NEO", "NEO COMMERCE"), ("BLU", "BLU")]


def _dir_memori():
    """Folder yang bisa ditulis untuk menyimpan pola format yang sudah dipelajari (bukan folder program yang bisa read-only)."""
    kandidat = []
    if os.name == "nt":
        kandidat.append(os.path.join(os.environ.get("APPDATA", ""), "RekapBank"))
    elif sys.platform == "darwin":
        kandidat.append(os.path.expanduser("~/Library/Application Support/RekapBank"))
    else:
        kandidat.append(os.path.expanduser("~/.local/share/RekapBank"))
    kandidat.append(os.path.join(os.path.dirname(os.path.abspath(sys.argv[0] if sys.argv and sys.argv[0] else __file__)), "pola_bank"))
    for d in kandidat:
        try:
            if d:
                os.makedirs(d, exist_ok=True)
                return d
        except OSError:
            continue
    return None


def _memori_baca():
    d = _dir_memori()
    try:
        with open(os.path.join(d, "bank_templates.json"), encoding="utf-8") as f:
            return json.load(f)
    except Exception:  # noqa
        return {}


def _memori_simpan(kunci, nilai):
    d = _dir_memori()
    if not d:
        return False
    try:
        data = _memori_baca()
        data[kunci] = nilai
        with open(os.path.join(d, "bank_templates.json"), "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        return True
    except Exception:  # noqa
        return False


def _u_kata_teks(pdf):
    halaman = []
    for p in pdf.pages:
        ws = p.extract_words(keep_blank_chars=False, use_text_flow=False)
        halaman.append(dict(no=p.page_number, W=float(p.width), H=float(p.height),
                            words=[dict(t=w["text"], x0=w["x0"], x1=w["x1"], top=w["top"], bot=w["bottom"]) for w in ws]))
        try:
            p.flush_cache()
        except Exception:  # noqa
            pass
    return halaman


def _u_baris(words):
    if not words:
        return []
    hs = sorted(w["bot"] - w["top"] for w in words)
    h = hs[len(hs) // 2] or 8.0
    tol = max(1.5, 0.45 * h)
    ws = sorted(words, key=lambda w: ((w["top"] + w["bot"]) / 2, w["x0"]))
    baris, cur, cy = [], [], None
    for w in ws:
        y = (w["top"] + w["bot"]) / 2
        if cur and abs(y - cy) <= tol:
            cur.append(w)
            cy = sum((x["top"] + x["bot"]) / 2 for x in cur) / len(cur)
        else:
            if cur:
                baris.append(cur)
            cur, cy = [w], y
    if cur:
        baris.append(cur)
    out = []
    for b in baris:
        b.sort(key=lambda w: w["x0"])
        out.append(dict(y=sum((w["top"] + w["bot"]) / 2 for w in b) / len(b), ws=b))
    return out


def _u_angka(tok, gaya):
    """Token angka -> (Decimal bertanda, sufiks D/K) atau None. gaya 'id' = 1.234,56 ; 'en' = 1,234.56."""
    m = RE_AMT_U.match(tok) or RE_INT_U.match(tok)
    if not m:
        return None
    t, suf = m.group(1), (m.group(2) or "").upper()
    neg = t.startswith("-") or t.endswith("-") or ((t.startswith("(") or t.startswith("+(") or t.startswith("-(")) and t.endswith(")"))
    t = re.sub(r"[+\-()]", "", t)
    if re.search(r"[.,]\d{2}$", t):
        if gaya == "id":
            t = t.replace(".", "").replace(",", ".")
        else:
            t = t.replace(",", "")
    else:                                   # bilangan bulat berpemisah ribuan
        t = re.sub(r"[.,]", "", t)
    try:
        v = Decimal(t)
    except Exception:  # noqa
        return None
    return (-v if neg else v), suf


def _u_gaya(halaman):
    id_, en = 0, 0
    for h in halaman:
        for w in h["words"]:
            t = w["t"]
            if re.search(r"\d,\d{2}$", t) and not re.search(r"\d\.\d{2}$", t):
                id_ += 1
            elif re.search(r"\d\.\d{2}$", t):
                en += 1
    return "id" if id_ > en else "en"


def _u_fix_digit(t):
    """Perbaiki salah baca OCR pada token yang jelas berupa angka (O->0, l/I/|->1, S/s/$/§->5, B->8)."""
    if len(t) < 4 or sum(c.isdigit() for c in t) < 0.5 * len(t):
        return t
    if re.fullmatch(r"[0-9OoQDlI|!SsBZ§$.,+\-()]+", t):
        return t.translate(str.maketrans("OoQDlI|!SsBZ§$", "00001111558255"))
    return t


def _u_norm_pemisah(t, gaya):
    """OCR sering menukar titik/koma: samakan pemisah ribuan & desimal dengan gaya angka dokumen."""
    m = re.match(r"^([+\-(]?)([\d.,]+?)([.,])(\d{2})(\)?-?(?:D|DB|CR|K)?)$", t, re.I)
    if not m or len(m.group(2)) < 1:
        return t
    pre, body, _, sen, suf = m.groups()
    if gaya == "en":
        return pre + re.sub(r"[.,]", ",", body) + "." + sen + suf
    return pre + re.sub(r"[.,]", ".", body) + "," + sen + suf


def _u_ulang_tanggal(cv2, np, pyt, g, ws):
    """Kolom tanggal dibaca ulang sendiri (whitelist angka) bila hasil OCR halaman penuh tidak berpola tanggal."""
    H, W = g.shape
    judul = [w for w in ws if w["t"].strip(":.").lower() in ("tanggal", "tgl", "date", "posting") and w["x0"] < 0.5 * W and w["top"] < 0.6 * H]
    if not judul or len(ws) < 10:
        return ws
    dl = min(w["x0"] for w in judul)
    x0, x1 = max(0, int(dl - 0.02 * W)), min(W, int(dl + 0.12 * W))
    tinggi = sorted(w["bot"] - w["top"] for w in ws)[len(ws) // 2]
    y_top = int(min(w["bot"] for w in judul))
    crop = g[y_top:, x0:x1]
    if crop.size == 0:
        return ws
    sc = 2.0
    c = cv2.resize(crop, None, fx=sc, fy=sc, interpolation=cv2.INTER_CUBIC)
    c = cv2.copyMakeBorder(c, 30, 30, 60, 60, cv2.BORDER_CONSTANT, value=255)
    try:
        d = pyt.image_to_data(c, config="--psm 6 -c tessedit_char_whitelist=0123456789/-.:", output_type=pyt.Output.DICT)
    except Exception:  # noqa
        return ws
    pola = re.compile(r"^\d{1,2}[/\-.]\d{1,2}([/\-.]\d{2,4})?$|^\d{4}[/\-.]\d{1,2}[/\-.]\d{1,2}$")
    for i in range(len(d["text"])):
        t = (d["text"][i] or "").strip().strip(":.-")
        if not t or not pola.match(t):
            continue
        nx0 = x0 + (d["left"][i] - 60) / sc
        nb = dict(t=t, x0=nx0, x1=nx0 + d["width"][i] / sc, top=y_top + (d["top"][i] - 30) / sc,
                  bot=y_top + (d["top"][i] - 30 + d["height"][i]) / sc)
        cy = (nb["top"] + nb["bot"]) / 2
        dekat = [w for w in ws if abs((w["top"] + w["bot"]) / 2 - cy) < 0.6 * tinggi and x0 <= (w["x0"] + w["x1"]) / 2 <= x1]
        if any(pola.match(w["t"].strip(",.;:")) for w in dekat):
            continue
        ws = [w for w in ws if not any(w is dd for dd in dekat)]
        ws.append(nb)
    return ws


def _u_gabung_potongan(words):
    """OCR kadang memecah satu angka jadi dua kata ("18,481" + ",819.00"); gabungkan bila berdekatan di baris yang sama."""
    ws = sorted(words, key=lambda w: ((w["top"] + w["bot"]) / 2, w["x0"]))
    out = []
    for w in ws:
        if out:
            p = out[-1]
            h = max(1.0, p["bot"] - p["top"])
            sejajar = abs((p["top"] + p["bot"]) / 2 - (w["top"] + w["bot"]) / 2) < 0.5 * h
            dekat = -0.2 * h <= w["x0"] - p["x1"] <= 0.8 * h
            if (sejajar and dekat and re.fullmatch(r"[+\-(]?[\d.,]+", p["t"]) and re.fullmatch(r"[\d.,)]+(?:D|DB|CR|K)?", w["t"], re.I)
                    and (w["t"][0] in ",." or p["t"][-1] in ",.") and re.search(r"\d", p["t"]) and re.search(r"\d", w["t"])):
                out[-1] = dict(t=p["t"] + w["t"], x0=p["x0"], x1=w["x1"], top=min(p["top"], w["top"]), bot=max(p["bot"], w["bot"]))
                continue
        out.append(w)
    return out


def _u_tanggal(ws, W, thn):
    """Cari tanggal pada baris (kata-kata di separuh kiri). Kembalikan (date, i0, i1) atau None."""
    n = len(ws)
    for i in range(n):
        if ws[i]["x0"] > 0.5 * W:
            break
        t = ws[i]["t"].strip(",.;:")
        d = None
        m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4}|\d{2})$", t)
        if m:
            y = int(m[3]) + (2000 if len(m[3]) == 2 else 0)
            d = (y, int(m[2]), int(m[1]))
        if not d:
            m = re.match(r"^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})$", t)
            if m:
                d = (int(m[1]), int(m[2]), int(m[3]))
        if not d:
            m = re.match(r"^(\d{1,2})[/\-](\d{1,2})$", t)
            if m and thn:
                d = (thn, int(m[2]), int(m[1]))
        if d:
            try:
                return dt.date(*d), i, i
            except ValueError:
                pass
        if i + 2 < n and re.fullmatch(r"\d{1,2}", t):
            bl = ws[i + 1]["t"].strip(",.")[:3].lower()
            ty = ws[i + 2]["t"].strip(",.")
            if bl in BULAN and re.fullmatch(r"\d{4}|\d{2}", ty):
                try:
                    y = int(ty) + (2000 if len(ty) == 2 else 0)
                    return dt.date(y, BULAN[bl], int(t)), i, i + 2
                except ValueError:
                    pass
    return None


def _u_semua_tanggal(ws, W, thn):
    """Semua tanggal pada baris (kolom tanggal transaksi, tanggal valuta, dst.). List (date, i, j, x0_relatif)."""
    hasil, mulai = [], 0
    while mulai < len(ws):
        r = _u_tanggal(ws[mulai:], W, thn)
        if not r:
            break
        d, i, j = r
        hasil.append((d, mulai + i, mulai + j, ws[mulai + i]["x0"] / W))
        mulai += j + 1
    return hasil


def _u_identitas(halaman, nama_file):
    """Bank, nomor rekening, nama pemilik dan tahun dari kop halaman pertama."""
    h = halaman[0]
    baris = _u_baris(h["words"])
    idx = next((i for i, b in enumerate(baris) if _u_tanggal(b["ws"], h["W"], None)), None)
    zona = baris[:idx] if idx else baris[:15]
    if len(zona) < 3:
        zona = baris
    teks_baris = [" ".join(w["t"] for w in b["ws"]) for b in zona]
    teks = "\n".join(teks_baris)
    atas = teks.upper()

    def cari_bank(t):
        hit = {}
        for kunci, label in BANK_U:
            for m in re.finditer(r"(?<![A-Z])" + re.escape(kunci) + r"(?![A-Z])", t):
                n, p = hit.get(label, (0, m.start()))
                bobot = 0.4 if kunci in ("JATENG", "BLU", "BANK NEO", "UOB", "MEGA", "BANK DKI", "HSBC") else 1.0
                hit[label] = (n + bobot, min(p, m.start()))
        if not hit:
            return None
        return max(hit.items(), key=lambda kv: (kv[1][0], -kv[1][1]))[0]
    bank = cari_bank(atas)
    if not bank:                                  # kop hanya logo gambar -> cari di footer halaman terakhir
        hl = halaman[-1]
        bl = _u_baris(hl["words"])
        ix = [i for i, b in enumerate(bl) if _u_tanggal(b["ws"], hl["W"], None)]
        tail = bl[(max(ix) + 1):] if ix else []
        bank = cari_bank(" ".join(w["t"] for b in tail for w in b["ws"]).upper())
    bank = bank or "LAINNYA"
    no = ""
    m = re.search(r"(?i)(?:no\.?\s*rek(?:ening)?\.?|nomor\s*rekening|account\s*(?:no\.?|number)|rekening)\s*[:\-/]?\s*(?:account\s*no\.?\s*)?[:\-]?\s*(\d[\d\- ]{6,22}\d)", teks)
    if m:
        no = re.sub(r"\D", "", m.group(1))
    if not (8 <= len(no) <= 18):
        m2 = re.search(r"(?i)(?:taplus|giro|tabungan|tahapan|deposito|rkn)\s*-?\s*(\d{8,16})", teks)
        if m2:
            no = m2.group(1)
    if not (8 <= len(no) <= 18):
        c = re.findall(r"(?<!\d)(\d{10,16})(?!\d)", teks)
        no = c[0] if c else ""
    nama = ""
    bukan = re.compile(r"(?i)date|statement|product|produk|laporan|periode|currency|branch|cabang|alamat|address|unit|rekening|account")

    def potong(c):
        c = re.split(r"\s{2,}", c.strip())[0]
        c = re.sub(r"(?i)\s+(?:periode|tanggal|no\.?|nomor|cabang|branch|npwp|mata\s*uang)\b.*$", "", c)
        return c.strip(" :-/")
    for i, t in enumerate(teks_baris):
        if re.search(r"(?i)kepada\s*yth", t):
            for x in [x for x in teks_baris[i + 1:i + 3] if re.search(r"[A-Za-z]{3}", x)][:1]:
                cand = potong(x)
                if cand and not bukan.search(cand):
                    nama = cand
            if nama:
                break
    if not nama:
        for t in teks_baris:
            m = re.match(r"(?i)\s*(?:nama(?:\s*(?:nasabah|pemilik|rekening))?|name|atas\s*nama|account\s*name|customer\s*name)\b[\s/A-Za-z]*?[:\-]\s*([A-Za-z][A-Za-z .,'&-]{2,80})", t)
            if m:
                cand = potong(m.group(1))
                if cand and not bukan.search(cand):
                    nama = cand
                    break
    if not nama:
        for i, t in enumerate(teks_baris):
            if re.match(r"(?i)\s*(?:KCU|KCP|KC|KK)\s+\w+", t) and i + 1 < len(teks_baris):
                cand = potong(teks_baris[i + 1])
                if cand and re.fullmatch(r"[A-Za-z .,'&-]{3,60}", cand) and not bukan.search(cand):
                    nama = cand
                    break
            m3 = re.match(r"(?i)\s*(.+?)\s+(?:taplus|giro|tabungan|tahapan)\s*-", t)
            if m3 and re.fullmatch(r"[A-Za-z .,'&-]{3,60}", m3.group(1)) and not bukan.search(m3.group(1)):
                nama = m3.group(1).strip()
                break
    nama = re.sub(r"^(Ibu|Bapak|Bpk|Sdr|Sdri|Tuan|Nyonya|Tn|Ny)\.?\s+", "", nama, flags=re.I).strip(" :-")
    nama = re.sub(r"(?i)\s+(periode|tanggal|no\.?|nomor|cabang|branch).*$", "", nama).strip()
    if re.search(r"\d{4,}", nama):
        nama = ""
    th = [int(x) for x in re.findall(r"(?<!\d)(20\d{2})(?!\d)", teks)]
    if not th:
        th = [int(x) for x in re.findall(r"(?<!\d)(20\d{2})(?!\d)", nama_file)]
    thn = max(set(th), key=th.count) if th else dt.date.today().year
    return bank, no, nama, thn


def _u_cluster(nilai, tol):
    """Kelompokkan angka yang berdekatan; kembalikan list [(pusat, jumlah)] urut naik."""
    hasil = []
    for v in sorted(nilai):
        if hasil and v - hasil[-1][-1] <= tol:
            hasil[-1].append(v)
        else:
            hasil.append([v])
    return [(sum(g) / len(g), len(g)) for g in hasil]


def _u_ringkasan(halaman, gaya):
    """Cari saldo awal/akhir dan total debet/kredit bila dicetak di PDF (supaya hasil bisa dicocokkan)."""
    out = {}
    pola = [("awal", r"(?i)saldo\s*awal|opening\s*balance|initial\s*balance|beginning\s*balance"),
            ("akhir", r"(?i)saldo\s*akhir|closing\s*balance|ending\s*balance"),
            ("keluar", r"(?i)total\s*(?:transaksi\s*)?debet|total\s*debit|mutasi\s*db|dana\s*keluar|outgoing|total\s*pengeluaran"),
            ("masuk", r"(?i)total\s*(?:transaksi\s*)?kredit|total\s*credit|mutasi\s*cr|dana\s*masuk|incoming|total\s*pemasukan")]
    for h in halaman:
        for b in _u_baris(h["words"]):
            t = " ".join(w["t"] for w in b["ws"])
            ang = [a[0] for a in (_u_angka(w["t"], gaya) for w in b["ws"]) if a]
            for kunci, rx in pola:
                if kunci not in out and len(ang) == 1 and re.search(rx, t):
                    out[kunci] = ang[0]
    return out


def _u_proses(halaman, nama_file, ocr=False):
    """Inti pembaca umum. Kembalikan Rekap (transaksi kronologis + penanda periksa)."""
    gaya = _u_gaya(halaman)
    bank, no_rek, nama, thn = _u_identitas(halaman, nama_file)
    if ocr:
        for h in halaman:
            for w in h["words"]:
                w["t"] = _u_fix_digit(w["t"])
            h["words"] = _u_gabung_potongan(h["words"])
        gaya = _u_gaya(halaman)
        for h in halaman:
            for w in h["words"]:
                w["t"] = _u_norm_pemisah(w["t"], gaya)
    # ---- 1. kolom tanggal transaksi = kelompok x0 paling kiri yang cukup banyak; kolom lain (valuta) dibuang dari uraian
    semua_tgl = []
    for h in halaman:
        for b in _u_baris(h["words"]):
            for (_, _, _, xr) in _u_semua_tanggal(b["ws"], h["W"], thn):
                semua_tgl.append(xr)
    if len(semua_tgl) < 3:
        raise ValueError("pola tabel tidak ditemukan: tidak ada kolom tanggal yang jelas")
    kl = _u_cluster(semua_tgl, 0.02)
    maks = max(n for _, n in kl)
    kol_tgl = [x for x, n in kl if n >= 0.4 * maks]
    x_tgl = min(kol_tgl)
    # ---- 2. baris per halaman -> blok transaksi
    baris_tx = []
    terakhir = None
    semua_kluster = []
    for h in halaman:
        W = h["W"]
        baris = [b for b in _u_baris(h["words"]) if not re.fullmatch(r"[=\-_.\s]{6,}", "".join(w["t"] for w in b["ws"]))]
        if not baris:
            continue
        for b in baris:
            ms = _u_semua_tanggal(b["ws"], W, thn)
            b["skip"] = set()
            for (_, i, j, xr) in ms:
                if any(abs(xr - kx) <= 0.03 for kx in kol_tgl):
                    b["skip"].update(range(i, j + 1))
            utama = next(((d, i, j) for (d, i, j, xr) in ms if abs(xr - x_tgl) <= 0.03), None)
            b["tgl"] = utama[0] if utama else None
        ys = [b["y"] for b in baris]
        jarak = sorted(ys[i + 1] - ys[i] for i in range(len(ys) - 1))
        pitch = jarak[len(jarak) // 2] if jarak else 10.0

        def n_judul(b):
            return len({re.sub(r"[^A-Z]", "", w["t"].upper()) for w in b["ws"]} & KATA_JUDUL_U)

        def n_angka(i):
            n = 0
            for bb in baris[max(0, i - 3):i + 4]:
                n += sum(1 for w in bb["ws"] if w["x0"] / W > 0.3 and _u_angka(w["t"], gaya))
            return n
        idx_mulai = [i for i, b in enumerate(baris) if b["tgl"] and n_angka(i) >= 2]
        if not idx_mulai:
            continue
        i0 = idx_mulai[0]
        kop = [i for i in range(i0) if n_judul(baris[i]) >= 3]
        if kop:
            mulai_tubuh = max(kop) + 1
        else:                                          # tanpa baris judul: tarik mundur baris yang satu blok dengan transaksi pertama
            mulai_tubuh = i0
            thr0 = 1.75 * pitch
            while (mulai_tubuh > 0 and i0 - mulai_tubuh < 6 and baris[mulai_tubuh]["y"] - baris[mulai_tubuh - 1]["y"] <= thr0
                   and n_judul(baris[mulai_tubuh - 1]) < 2 and not baris[mulai_tubuh - 1]["tgl"]):
                mulai_tubuh -= 1
        tubuh = baris[mulai_tubuh:]
        idx_akhir = max(i for i, b in enumerate(tubuh) if b["tgl"])
        keep = tubuh[:idx_akhir + 1]
        prev_y = tubuh[idx_akhir]["y"]
        for b in tubuh[idx_akhir + 1:]:
            tb = " ".join(w["t"] for w in b["ws"])
            if b["y"] - prev_y > 1.8 * pitch or KATA_FOOTER_U.search(tb):
                break
            keep.append(b)
            prev_y = b["y"]
        tubuh = keep
        thr = 1.75 * pitch
        kluster, cur = [], [tubuh[0]]
        for a_, b_ in zip(tubuh, tubuh[1:]):
            if b_["y"] - a_["y"] > thr:
                kluster.append(cur)
                cur = []
            cur.append(b_)
        kluster.append(cur)
        semua_kluster.append((h["no"], W, kluster))
    # mode: bila hampir semua blok punya baris di ATAS tanggal (Kopra/Livin) maka baris itu milik transaksi tsb;
    # bila jarang (BNI/BCA/BRI) maka baris di atas tanggal hanyalah lanjutan transaksi sebelumnya (mis. pindah halaman)
    n_tot = n_atas = 0
    for _, _, kls_list in semua_kluster:
        for kls in kls_list:
            st = [i for i, b_ in enumerate(kls) if b_["tgl"]]
            if len(st) == 1:
                n_tot += 1
                if st[0] > 0:
                    n_atas += 1
    mode_atas = (n_atas / max(1, n_tot)) >= 0.5
    for no, W, kluster in semua_kluster:
        for kls in kluster:
            starter = [b_ for b_ in kls if b_["tgl"]]
            if not starter:
                if terakhir is not None:               # yatim -> lanjutan transaksi sebelumnya
                    terakhir["lines"].extend(kls)
                continue
            if len(starter) == 1:                      # satu blok = satu transaksi
                i = kls.index(starter[0])
                if i > 0 and not mode_atas:
                    if terakhir is not None:
                        terakhir["lines"].extend(kls[:i])
                    kls = kls[i:]
                terakhir = dict(tgl=starter[0]["tgl"], lines=list(kls), hal=no, W=W)
                baris_tx.append(terakhir)
            else:                                      # banyak transaksi rapat: rincian menempel di baris utama sebelumnya
                for b_ in kls:
                    if b_["tgl"]:
                        terakhir = dict(tgl=b_["tgl"], lines=[b_], hal=no, W=W)
                        baris_tx.append(terakhir)
                    elif terakhir is not None:
                        terakhir["lines"].append(b_)
    if len(baris_tx) < 2:
        raise ValueError("pola tabel tidak ditemukan: transaksi terlalu sedikit")
    # ---- 3. kolom angka
    tokx = []
    for tx in baris_tx:
        for b in tx["lines"]:
            for w in b["ws"]:
                if w["x0"] / tx["W"] > 0.3 and _u_angka(w["t"], gaya):
                    tokx.append(w["x1"] / tx["W"])
    kolom = [(x, n) for x, n in _u_cluster(tokx, 0.012) if n >= max(3, 0.06 * len(baris_tx))]
    if not kolom:
        raise ValueError("pola tabel tidak ditemukan: kolom angka tidak ada")
    for tx in baris_tx:
        toks = []
        for b in tx["lines"]:
            ws = b["ws"]
            for i, w in enumerate(ws):
                a = _u_angka(w["t"], gaya)
                if not a:
                    continue
                suf = a[1]
                if not suf and i + 1 < len(ws) and ws[i + 1]["x0"] - w["x1"] < 0.03 * tx["W"] and ws[i + 1]["t"].upper() in (SUF_KELUAR_U | SUF_MASUK_U):
                    suf = ws[i + 1]["t"].upper()
                    ws[i + 1]["_suf"] = True
                toks.append(dict(x1=w["x1"] / tx["W"], v=a[0], suf=suf, w=w))
        tx["toks"] = toks

    def kol_idx(x):
        j = min(range(len(kolom)), key=lambda k: abs(kolom[k][0] - x))
        return j if abs(kolom[j][0] - x) <= 0.02 else None
    for tx in baris_tx:
        for t in tx["toks"]:
            t["k"] = kol_idx(t["x1"])
    # ---- 4. hipotesis (kolom saldo/nominal, arah, urutan) diuji dengan rantai saldo
    n_k = len(kolom)
    kombinasi = []
    if n_k >= 2:
        s = n_k - 1
        kombinasi.append((s, [s - 1]))
        if n_k >= 3:
            kombinasi.append((s, [s - 2, s - 1]))
    kombinasi.append((None, [n_k - 1]))
    if n_k >= 2:
        kombinasi.append((None, [n_k - 2, n_k - 1]))
    arah_opsi = ["tanda", "suf_keluar", "suf_masuk", "delta", "kiri_keluar", "kiri_masuk"]

    def hitung(urut_balik, saldo_k, nom_k, arah):
        rows = list(reversed(baris_tx)) if urut_balik else list(baris_tx)
        s_run, ok, tot, terisi = None, 0, 0, 0
        hasil = []
        for tx in rows:
            nom = [t for t in tx["toks"] if t["k"] in nom_k]
            sv = next((t["v"] for t in tx["toks"] if saldo_k is not None and t["k"] == saldo_k), None)
            masuk = keluar = Decimal(0)
            ada = False
            if arah in ("kiri_keluar", "kiri_masuk"):
                if len(nom_k) != 2:
                    return None
                kiri, kanan = nom_k
                a_kiri = next((abs(t["v"]) for t in nom if t["k"] == kiri), Decimal(0))
                a_kanan = next((abs(t["v"]) for t in nom if t["k"] == kanan), Decimal(0))
                if arah == "kiri_keluar":
                    keluar, masuk = a_kiri, a_kanan
                else:
                    masuk, keluar = a_kiri, a_kanan
                ada = bool(nom)
            else:
                if len(nom_k) != 1:
                    return None
                if nom:
                    t = nom[0]
                    v = abs(t["v"])
                    ada = True
                    if arah == "tanda":
                        if t["v"] < 0 or t["suf"] in SUF_KELUAR_U:
                            keluar = v
                        else:
                            masuk = v
                    elif arah == "suf_keluar":
                        if t["suf"] in SUF_KELUAR_U or t["v"] < 0:
                            keluar = v
                        else:
                            masuk = v
                    elif arah == "suf_masuk":
                        if t["suf"] in SUF_MASUK_U:
                            masuk = v
                        else:
                            keluar = v
                    elif arah == "delta":
                        if sv is not None and s_run is not None and sv - s_run < 0:
                            keluar = v
                        else:
                            masuk = v
            if ada:
                terisi += 1
            if sv is not None:
                if s_run is not None:
                    tot += 1
                    if s_run + masuk - keluar == sv:
                        ok += 1
                s_run = sv
            elif s_run is not None:
                s_run = s_run + masuk - keluar
            hasil.append((tx, masuk, keluar, sv, ada))
        skor = (ok / tot) if tot else 0.0
        return dict(skor=skor, ok=ok, tot=tot, terisi=terisi / max(1, len(rows)), hasil=hasil)

    tg = [x["tgl"] for x in baris_tx]
    naik = tg[0] <= tg[-1]
    calon = []
    for balik in (False, True):
        for saldo_k, nom_k in kombinasi:
            for arah in arah_opsi:
                h = hitung(balik, saldo_k, nom_k, arah)
                if h is None or h["terisi"] < 0.85:
                    continue
                if saldo_k is not None and h["tot"] < 3:
                    continue
                pref = {"kiri_keluar": 2, "kiri_masuk": 2, "suf_keluar": 1, "suf_masuk": 1, "tanda": 1, "delta": 0}[arah]
                balik_ok = 1 if (balik == (not naik)) else 0
                calon.append((h["skor"] if saldo_k is not None else 0.0, balik_ok, pref, saldo_k is not None, h, balik, saldo_k, nom_k, arah))
    if not calon:
        raise ValueError("pola tabel tidak ditemukan: kolom nominal/saldo tidak dapat dipasangkan")
    mem = _memori_baca()
    kunci_mem = f"{bank}|{n_k}"
    pri = mem.get(kunci_mem)

    def kunci_urut(c):
        bonus = 0.004 if (pri and pri.get("balik") == c[5] and pri.get("arah") == c[8] and pri.get("nom") == len(c[7])) else 0.0
        return (round(c[0] + bonus, 4), c[3], c[1], c[2])
    terbaik = max(calon, key=kunci_urut)
    _, _, _, punya_saldo, H, balik, saldo_k, nom_k, arah = terbaik
    batas_min = 0.5 if ocr else 0.8
    if punya_saldo and H["skor"] < batas_min:
        top = sorted(calon, key=kunci_urut, reverse=True)[:3]
        ring = "; ".join(f"{c[8]}/{'balik' if c[5] else 'asli'}/{len(c[7])} kolom={c[0]:.0%}" for c in top)
        raise ValueError(f"pola tabel tidak dapat dipastikan (hanya {H['skor']:.0%} titik saldo cocok; kandidat: {ring}; "
                         f"{len(kolom)} kolom angka, {len(baris_tx)} transaksi)")
    # ---- 5. susun transaksi
    r = Rekap()
    r.bank, r.no_rek, r.nama = bank, no_rek, nama
    trans, salah = [], []
    s_run, awal_tercatat = None, None
    kolom_dipakai = set(nom_k + ([saldo_k] if saldo_k is not None else []))
    for (tx, masuk, keluar, sv, ada) in H["hasil"]:
        kata = []
        for b in tx["lines"]:
            for i, w in enumerate(b["ws"]):
                if i in b.get("skip", ()):
                    continue
                if RE_JAM_U.match(w["t"]):
                    continue
                if w["t"].upper() in ("WIB", "WITA", "WIT") and i > 0 and RE_JAM_U.match(b["ws"][i - 1]["t"]):
                    continue
                if w.get("_suf"):
                    continue
                if w["x0"] / tx["W"] < x_tgl - 0.02:
                    continue
                a = _u_angka(w["t"], gaya)
                if a and kol_idx(w["x1"] / tx["W"]) in kolom_dipakai:
                    continue
                if a and kol_idx(w["x1"] / tx["W"]) is not None and a[0] == 0:
                    continue
                kata.append(w["t"])
        uraian = " ".join(kata).strip()
        if not ada:
            if sv is not None and not trans and re.search(r"(?i)saldo|balance", uraian):
                awal_tercatat = sv
                s_run = sv
            continue
        t = dict(tgl=tx["tgl"], uraian=uraian, masuk=masuk, keluar=keluar, saldo_pdf=sv, periksa=False)
        if sv is not None and s_run is not None and s_run + masuk - keluar != sv:
            t["periksa"] = True
            salah.append(len(trans) + 1)
        if sv is not None:
            s_run = sv
        elif s_run is not None:
            s_run = s_run + masuk - keluar
        trans.append(t)
    if len(trans) < 2:
        raise ValueError("pola tabel tidak ditemukan: transaksi tidak terbentuk")
    # ---- 6. OCR: rapikan angka yang salah baca memakai rantai saldo (sama seperti pembaca foto Mandiri)
    if ocr:
        rec = []
        for t in trans:
            a = max(t["masuk"], t["keluar"])
            rec.append(dict(hal=0, no=len(rec) + 1, tgl_t="", ket="", jenis=("C" if t["masuk"] > 0 else "D"),
                            amount=(a if a > 0 else None), saldo=t["saldo_pdf"], _t=t))
        catatan_rec = []
        awal_rec = _scan_rekonsiliasi(rec, catatan_rec, None)
        trans = []
        for b in rec:
            if b["amount"] is None or b["jenis"] not in ("C", "D"):
                continue
            t = b["_t"]
            t["masuk"] = b["amount"] if b["jenis"] == "C" else Decimal(0)
            t["keluar"] = b["amount"] if b["jenis"] == "D" else Decimal(0)
            t["saldo_pdf"] = b["saldo"]
            t["periksa"] = bool(b.get("cek") or b.get("koreksi") or t["periksa"])
            trans.append(t)
        salah = [i + 1 for i, t in enumerate(trans) if t["periksa"]]
        if len(trans) < 2 or len(salah) > 0.4 * len(trans):
            raise ValueError(f"kualitas foto/scan terlalu rendah: {len(salah)} dari {len(trans)} baris tidak bisa dipastikan angkanya "
                             f"(tanggal/angka tidak terbaca jelas). Pindai ulang dengan resolusi minimal 200 dpi, atau pakai PDF aslinya")
        if awal_rec is not None and awal_tercatat is None:
            awal_tercatat = awal_rec
            trans[0]["periksa"] = True            # arah & saldo awal baris pertama diturunkan, bukan dibaca langsung
            salah = sorted(set(salah) | {1})
            r.catatan_info.append("Saldo awal tidak tercetak di foto; dihitung dari baris pertama (baris 1 ditandai, periksa arah masuk/keluar)")
        for c in catatan_rec:
            r.catatan.append("" + c)
    # saldo awal
    if awal_tercatat is not None:
        r.saldo_awal = awal_tercatat
    else:
        k = next((i for i, t in enumerate(trans) if t["saldo_pdf"] is not None), None)
        if k is not None:
            r.saldo_awal = trans[k]["saldo_pdf"] - sum(t["masuk"] - t["keluar"] for t in trans[:k + 1])
        else:
            r.saldo_awal = Decimal(0)
            r.catatan_info.append("PDF tidak mencetak saldo berjalan; saldo awal diisi 0, periksa")
    r.transaksi = trans
    ring = _u_ringkasan(halaman, gaya)
    if "awal" in ring and ring["awal"] != r.saldo_awal:
        r.catatan.append(f"Saldo awal di PDF {ring['awal']:,.2f} berbeda dengan hasil hitung {r.saldo_awal:,.2f}")
    if "akhir" in ring:
        r.saldo_akhir_pdf = ring["akhir"]
    if "masuk" in ring:
        r.total_masuk_pdf = ring["masuk"]
    if "keluar" in ring:
        r.total_keluar_pdf = ring["keluar"]
    persen = f"{H['skor']:.1%} titik saldo cocok" if punya_saldo else "tanpa saldo berjalan"
    r.perlu_cek = True
    r.catatan_info.append(f"Format {bank} belum punya pembaca khusus: dibaca otomatis ({'OCR foto' if ocr else 'teks PDF'}); "
                          f"{len(trans)} transaksi, {persen}. Periksa hasil dengan PDF.")
    r.catatan_info.append(f"Pola dipakai: urutan {'dibalik' if balik else 'sesuai PDF'}, kolom nominal {len(nom_k)}, arah '{arah}'")
    if salah:
        r.catatan.append("" + str(len(salah)) + " baris perlu dicek (ditandai kuning): no " + ", ".join(map(str, salah[:30])))
    if not punya_saldo:
        r.catatan.append("Arah masuk/keluar tidak bisa diverifikasi dengan saldo (PDF tanpa saldo berjalan)")
    _memori_simpan(kunci_mem, dict(balik=balik, arah=arah, nom=len(nom_k), contoh=os.path.basename(nama_file)))
    ts = [t["tgl"] for t in trans]
    a, z = min(ts), max(ts)
    r.periode_awal = a.replace(day=1)
    r.periode_akhir = dt.date(z.year + (z.month == 12), z.month % 12 + 1, 1) - dt.timedelta(days=1)
    return r


def baca_auto(pdf, path=""):
    return _u_proses(_u_kata_teks(pdf), path, ocr=False)


# ----------------------------------------------------------------------------- PDF FOTO/SCAN: pembaca umum (OCR)
def _u_gambar_halaman(cv2, np, pdfium, pg):
    """Gambar asli terbesar pada halaman (resolusi asli); bila tidak ada, render halaman. Hasil: array abu-abu."""
    arr = None
    try:
        objs = list(pg.get_objects(filter=[pdfium.raw.FPDF_PAGEOBJ_IMAGE]))
        if objs:
            a = max((o.get_bitmap(render=False).to_numpy() for o in objs), key=lambda x: x.shape[0] * x.shape[1])
            arr = cv2.cvtColor(a, cv2.COLOR_BGR2GRAY) if a.ndim == 3 and a.shape[2] >= 3 else (a[:, :, 0] if a.ndim == 3 else a)
    except Exception:  # noqa
        arr = None
    if arr is None:
        arr = np.array(pg.render(scale=2.5, grayscale=True).to_pil().convert("L"))
    return arr


def _u_miring(cv2, np, g):
    """Perkiraan sudut kemiringan (derajat) dari garis tabel horizontal; bila tak ada garis, dari profil proyeksi teks."""
    h, w = g.shape
    bw = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 31, 12)
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(15, int(w * 0.06)), 1))
    hl = cv2.morphologyEx(bw, cv2.MORPH_OPEN, hk)
    ls = cv2.HoughLinesP(hl, 1, np.pi / 1440, threshold=100, minLineLength=int(w * 0.2), maxLineGap=20)
    sud = []
    if ls is not None:
        for x1, y1, x2, y2 in ls[:, 0]:
            a = math.degrees(math.atan2(y2 - y1, x2 - x1))
            if abs(a) < 6:
                sud.append((a, math.hypot(x2 - x1, y2 - y1)))
    if len(sud) >= 3:
        return float(np.average([a for a, _ in sud], weights=[l for _, l in sud]))
    kecil = cv2.resize(bw, None, fx=0.5, fy=0.5, interpolation=cv2.INTER_AREA)
    best, ang = -1.0, 0.0
    for a in np.arange(-3.0, 3.01, 0.25):
        M = cv2.getRotationMatrix2D((kecil.shape[1] / 2, kecil.shape[0] / 2), a, 1.0)
        r = cv2.warpAffine(kecil, M, (kecil.shape[1], kecil.shape[0]), flags=cv2.INTER_NEAREST)
        v = float(np.var(np.diff(r.sum(axis=1).astype(np.float64))))
        if v > best:
            best, ang = v, float(a)
    return -ang


def _u_kata_ocr(path):
    """OCR seluruh halaman dengan Tesseract; kembalikan daftar halaman (kata + koordinat piksel)."""
    cv2, np, pyt, pdfium = _scan_impor()
    doc = pdfium.PdfDocument(path)
    halaman = []
    for ip in range(len(doc)):
        _PROGRESS(f"  OCR foto halaman {ip + 1} dari {len(doc)} ... (sekitar 5-30 detik per halaman)")
        g = _u_gambar_halaman(cv2, np, pdfium, doc[ip])
        if g.shape[1] < 1800:
            f = 2200.0 / g.shape[1]
            g = cv2.resize(g, None, fx=f, fy=f, interpolation=cv2.INTER_CUBIC)
        g = cv2.normalize(g, None, 0, 255, cv2.NORM_MINMAX)
        a = _u_miring(cv2, np, g)
        if abs(a) > 0.15:
            M = cv2.getRotationMatrix2D((g.shape[1] / 2, g.shape[0] / 2), a, 1.0)
            g = cv2.warpAffine(g, M, (g.shape[1], g.shape[0]), flags=cv2.INTER_CUBIC, borderValue=255)
        d = pyt.image_to_data(g, config="--psm 6", output_type=pyt.Output.DICT)
        ws = []
        for i in range(len(d["text"])):
            t = (d["text"][i] or "").strip()
            try:
                conf = float(d["conf"][i])
            except (ValueError, TypeError):
                conf = -1
            if t and conf >= 5:
                ws.append(dict(t=t, x0=float(d["left"][i]), x1=float(d["left"][i] + d["width"][i]),
                               top=float(d["top"][i]), bot=float(d["top"][i] + d["height"][i])))
        ws = _u_ulang_tanggal(cv2, np, pyt, g, ws)
        halaman.append(dict(no=ip + 1, W=float(g.shape[1]), H=float(g.shape[0]), words=ws))
        del g
    return halaman


def baca_scan_umum(path):
    return _u_proses(_u_kata_ocr(path), path, ocr=True)


def _scan_mirip_mandiri(path):
    """True bila 1-3 halaman pertama PDF foto berisi judul tabel Mandiri (Cifno / Jenis Trans / Ket. Kode Transaksi)."""
    cv2, np, pyt, pdfium = _scan_impor()
    doc = pdfium.PdfDocument(path)
    for ip in range(min(3, len(doc))):
        g = _u_gambar_halaman(cv2, np, pdfium, doc[ip])
        atas = g[:max(1, int(g.shape[0] * 0.3)), :]
        if atas.shape[1] < 1600:
            f = 1800.0 / atas.shape[1]
            atas = cv2.resize(atas, None, fx=f, fy=f, interpolation=cv2.INTER_CUBIC)
        try:
            t = pyt.image_to_string(atas, config="--psm 6")
        except Exception:  # noqa
            continue
        if re.search(r"(?i)cifno|jenis\s*trans|ket\.?\s*kode\s*trans", t):
            return True
    return False


def _baca_scan(path):
    """PDF foto: pembaca khusus tabel Mandiri bila cocok, selain itu pembaca umum (OCR + rantai saldo)."""
    if _scan_mirip_mandiri(path):
        try:
            return baca_mandiri_scan(path)
        except (RuntimeError, ValueError, IndexError, KeyError) as e:
            if "Tesseract" in str(e) or "pip install" in str(e):
                raise
            _PROGRESS(f"  Pembaca khusus Mandiri gagal ({e}); beralih ke pembaca umum")
    return baca_scan_umum(path)


# ----------------------------------------------------------------------------- deteksi & validasi
def deteksi_bank(pdf):
    penuh = (pdf.pages[0].extract_text() or "").upper()
    teks = penuh[:1500]
    # BCA lebih dulu & dengan penanda khas: kata "BNI" bisa muncul di isi transaksi BCA (mis. LLG-BNI, BNINIDJA)
    if "BCA BERHAK" in penuh or "REKENING GIRO" in penuh or "REKENING TAHAPAN" in penuh:
        return "BCA"
    if "REKENING KORAN" in penuh and ("BANK NEGARA" in penuh or "BANKNEGARA" in penuh or "BNI" in penuh) and "TGL.TRANS" in penuh:
        return "BNI_KORAN"
    if "LAPORAN MUTASI REKENING" in penuh and ("TAPLUS" in penuh or "PT BANK NEGARA INDONESIA" in penuh or "BNI" in teks):
        return "BNI"
    if "ACCOUNT STATEMENT SUMMARY" in penuh and ("MANDIRI" in penuh or "KOPRA" in penuh):
        return "MANDIRI"
    if "E-STATEMENT" in penuh and "INITIAL BALANCE" in penuh and "MANDIRI" in penuh:
        return "MANDIRI_LIVIN"
    if "LAPORAN TRANSAKSI FINANSIAL" in penuh and ("BRI" in penuh or "IBBIZ" in penuh or "TELLER" in penuh):
        return "BRI"
    if "LAPORAN TRANSAKSI" in teks or "QUEENCOS" in teks or "ID PERUSAHAAN" in teks:
        return "MEGA"
    return "AUTO"                      # format belum dikenal -> pembaca umum (rantai saldo), hasil ditandai perlu dicek


def _lengkapi(r, path):
    """Lengkapi data yang gagal dibaca dari kop PDF: periode (dari tanggal transaksi) dan no. rekening (dari nama file)."""
    ts = [t["tgl"] for t in r.transaksi if t.get("tgl")]
    if not ts:
        raise ValueError("tidak ada satu pun transaksi yang terbaca; kemungkinan format PDF ini berbeda dari contoh yang sudah didukung")
    if r.periode_awal is None or r.periode_akhir is None:
        a, z = min(ts), max(ts)
        r.periode_awal = a.replace(day=1)
        r.periode_akhir = dt.date(z.year + (z.month == 12), z.month % 12 + 1, 1) - dt.timedelta(days=1)
        r.catatan_info.append("Periode tidak tertulis jelas di PDF; diambil dari tanggal transaksi pertama dan terakhir")
    if not r.no_rek:
        m = re.findall(r"\d{8,18}", os.path.basename(path))
        r.no_rek = m[0] if m else "TANPA-NOREK"
        r.catatan_info.append("Nomor rekening tidak terbaca dari isi PDF; diambil dari nama file (periksa)")
    if not r.nama:
        r.nama = ""
    return r


def baca_pdf(path):
    bank = "FOTO"
    with pdfplumber.open(path) as pdf:
        if not pdf.pages:
            raise ValueError("PDF kosong (tidak ada halaman)")
        p0 = pdf.pages[0]
        if not p0.extract_words() and p0.images:       # PDF berupa foto/scan -> OCR
            scan = True
        else:
            scan = False
            bank = deteksi_bank(pdf)
    try:
        if scan:
            r = _baca_scan(path)
        else:
            with pdfplumber.open(path) as pdf:
                if bank == "AUTO":
                    _PROGRESS("  Format bank belum dikenal; dicoba dibaca otomatis (hasil perlu dicek)")
                    r = baca_auto(pdf, path)
                else:
                    r = {"BNI": baca_bni, "BCA": baca_bca, "MEGA": baca_mega, "MANDIRI": baca_mandiri,
                         "MANDIRI_LIVIN": baca_mandiri_livin, "BRI": baca_bri,
                         "BNI_KORAN": baca_bni_koran}[bank](pdf)
        return _lengkapi(r, path)
    except (AttributeError, TypeError, IndexError, KeyError, StopIteration) as e:
        import traceback
        fr = traceback.extract_tb(e.__traceback__)[-1]
        raise ValueError(f"PDF dikenali sebagai format {bank}, tetapi isinya tidak sesuai pola yang diharapkan "
                         f"({type(e).__name__}: {e}; baris {fr.lineno} fungsi {fr.name}). "
                         f"Kirim contoh PDF ini agar formatnya bisa ditambahkan") from e
    except ValueError as e:
        if bank == "AUTO" or scan:
            raise ValueError(f"Format PDF belum dikenal dan tidak bisa dibaca otomatis: {e}. "
                             f"Kirim contoh PDF ini agar formatnya bisa ditambahkan") from e
        raise


def validasi(r):
    """Cocokkan hasil baca dengan angka di PDF. Kembalikan (daftar pesan, ok)."""
    msg, ok = [], True
    masuk = sum(t["masuk"] for t in r.transaksi)
    keluar = sum(t["keluar"] for t in r.transaksi)
    saldo = r.saldo_awal + masuk - keluar
    msg.append(f"  Jumlah transaksi : {len(r.transaksi)}")
    msg.append(f"  Saldo awal       : {r.saldo_awal:,.2f}")
    msg.append(f"  Total masuk      : {masuk:,.2f}" + (f"   (PDF: {r.total_masuk_pdf:,.2f})" if r.total_masuk_pdf is not None else ""))
    msg.append(f"  Total keluar     : {keluar:,.2f}" + (f"   (PDF: {r.total_keluar_pdf:,.2f})" if r.total_keluar_pdf is not None else ""))
    msg.append(f"  Saldo akhir      : {saldo:,.2f}" + (f"   (PDF: {r.saldo_akhir_pdf:,.2f})" if r.saldo_akhir_pdf is not None else ""))
    if r.total_masuk_pdf is not None and masuk != r.total_masuk_pdf:
        ok = False; msg.append("  !! Total masuk TIDAK cocok dengan PDF")
    if r.total_keluar_pdf is not None and keluar != r.total_keluar_pdf:
        ok = False; msg.append("  !! Total keluar TIDAK cocok dengan PDF")
    if r.saldo_akhir_pdf is not None and saldo != r.saldo_akhir_pdf:
        ok = False; msg.append("  !! Saldo akhir TIDAK cocok dengan PDF")
    if r.jml_masuk_pdf is not None:
        jm = sum(1 for t in r.transaksi if t["masuk"] > 0)
        jk = sum(1 for t in r.transaksi if t["keluar"] > 0)
        if jm != r.jml_masuk_pdf or jk != r.jml_keluar_pdf:
            ok = False; msg.append(f"  !! Jumlah transaksi tidak cocok (baca CR {jm}/DB {jk}, PDF CR {r.jml_masuk_pdf}/DB {r.jml_keluar_pdf})")
    # cek saldo berjalan pada setiap saldo yang dicetak di PDF
    s, salah = r.saldo_awal, 0
    for t in r.transaksi:
        s += t["masuk"] - t["keluar"]
        if t["saldo_pdf"] is not None and s != t["saldo_pdf"]:
            salah += 1
    if salah:
        ok = False; msg.append(f"  !! {salah} titik saldo berjalan tidak cocok dengan saldo yang tercetak di PDF")
    else:
        msg.append("  Saldo berjalan cocok di semua titik saldo yang tercetak di PDF")
    for c in r.catatan:
        msg.append("  !! " + c)
    if r.perlu_cek:
        ok = False
    for c in r.catatan_info:
        msg.append("  Catatan: " + c)
    n_kuning = sum(1 for t in r.transaksi if t.get("periksa"))
    if ok:
        hasil = "OK - semua angka cocok dengan PDF"
    elif r.perlu_cek and not salah and not any("TIDAK cocok" in m for m in msg):
        if n_kuning == 0:
            hasil = "PERIKSA - angka cocok dengan rantai saldo, tetapi format ini dibaca otomatis: cocokkan beberapa baris dengan PDF"
        else:
            hasil = "PERIKSA - angka sudah cocok dengan rantai saldo; baris berwarna KUNING di kolom URAIAN perlu dicek dengan PDF"
    else:
        hasil = "PERIKSA - ada selisih dengan PDF"
    msg.append("  HASIL: " + hasil)
    return msg, ok


# ----------------------------------------------------------------------------- template Excel
# Template tabel (sheet COA/"NERACA LAJUR" + gaya sheet bank) diambil PERSIS dari file contoh
# Rekap_Bank_BCA_NUR_HIDAYAT_2025 dan disimpan di dalam program ini (tidak perlu file terpisah).
# Baris template: 6=judul kolom, 7=saldo awal, 8=baris data, 9=Total Mutasi, 13-70=daftar akun, 71=jumlah, 72=selisih
TEMPLATE_B64 = (
    "UEsDBBQAAAAIAGcxPl1Gx01IlQAAAM0AAAAQAAAAZG9jUHJvcHMvYXBwLnhtbE3PTQvCMAwG4L9SdreZih6kDkQ9ip68zy51hbYp"
    "bYT67+0EP255ecgboi6JIia2mEXxLuRtMzLHDUDWI/o+y8qhiqHke64x3YGMsRoPpB8eA8OibdeAhTEMOMzit7Dp1C5GZ3XPlkJ3"
    "sjpRJsPiWDQ6sScfq9wcChDneiU+ixNLOZcrBf+LU8sVU57mym/8ZAW/B7oXUEsDBBQAAAAIAGcxPl0t/SBBMgEAAMMCAAARAAAA"
    "ZG9jUHJvcHMvY29yZS54bWzFkkFrwzAMhf9KyT2xk9CWmdSHrQwGKwzasbGbcNTWLHaM7Tbtfv0cr01XtstOO0p679NDqBKGidbi"
    "k20NWi/RjQ6q0Y4JM0u23htGiBNbVOCyoNBhuG6tAh9KuyEGxDtskBSUTohCDzV4ID0wNQMx4VUtmLAIvrUnfC0GvNnZJsJqQbBB"
    "hdo7kmc5SfjOoa3IxRxBDejNLiz9Ewl1+ryMqLO9Z3m0yn3BsR54sfsrNE5IclIenBxUXddlXRl14RY5eV08LuPZUqmdBy0wuJxk"
    "/mhwlpw3v5R389V9wgtaFCmdpgVd0SkrCzbO3/qwV/kugVVby7X878STlN6kZUg8YXnO8vG3xOeAvArv1YDzi1Pj9sjnsIfRwx60"
    "hg+oyE9B77G4l062mtOoGMpYXf8r/wRQSwMEFAAAAAgAZzE+XTaInk3gAgAAUAwAABMAAAB4bC90aGVtZS90aGVtZTEueG1szVbJ"
    "btswEL0X6D8QvCfUastG5CBWbPRQoECTfgAtUUtCUYLIZvn7jihbi+W4NuoA1UEih49vyDecEW9u33KOXlgls0L42Lw2MGIiLKJM"
    "JD7+9bi+8jCSioqI8kIwH78ziW8XX7/c0LlKWc4QzBdyTn2cKlXOCZEhmKm8LkomYCwuqpwq6FYJiSr6Crw5J5ZhTEhOM4GRoDnQ"
    "/ojjLGToUVPC6BRdwcc08GLnaMXhJZSsDSGvHkINHczenxc9m/VHVskm4BV6odzHhn4wWdyQFsDVGLfWzxa3BUTP1ghnrp3Z9L7l"
    "sxq+MW61WgUrs+XTABqGsKOxb2ftmcsdZw/UNMfcgeEazhDf47dH+NlyuXRnA7zd4Z0R3jMmzp01wDsd3h2vf3kXBJMB3u3wk7HW"
    "09nEGeI1KOWZeD4YwTYyLSQu+LeDcA/g3i7gHYr0TlEzX6hTzlROn4pqDWAdaKoygdR7yWIawpyA5psqo7UzOme0N9KYQrlnInuE"
    "eSaOsfMM6M9j7whJf5N6y3m/k3H+oN45+y61c1nwLFqDUXc0rJW0TKG5dTDAJRXt2nLLlEhUFhLihj+k0kmeCdXY3F6GtnDdS2Sf"
    "0K6Bp5La09NIzaY+nMhqusdYSU8FOHWI1jXVnFiNCyRDylkEliZ8KuPsJwtVwzaQ8h9klSmN2FZX8zQJvL8r0GOd2ZcTtk/rXEBZ"
    "47iyZHzsuRj20CssxbVcjEJa+jiGnIRmXgK5FAlGlCfw2wxVs/6ykuqeyrTZgk6NXcUXHZ/lOvUiL0doe+ZlCMm+ACyOQbcPLF0X"
    "xhqSg6OXB5NDK9sk6/+nhjkn1jDnnGrj7KrNMFNmn5KA1tEd9BOwpCpF9QuOWVaFnOHdD+WxqNMOtTUdKR9fNeUFVa1xA2vzet5q"
    "qs8riJ2c3okxOlM4+5OEcw/o5p4hGxmnCBlcAsiBm3axeQKqe7hU/OZKNjePN1XRYHd3ahNUT138AVBLAwQUAAAACABnMT5dz0x+"
    "TwEQAACDbQAAGAAAAHhsL3dvcmtzaGVldHMvc2hlZXQxLnhtbKVdbXOjOBL+K1Sq7mq29jYGvQFzM6nCSSbJxeO47GT29qMmIQkb"
    "2/gwnuzsr7+WbRDGsiSjLwk2eh51S/SjphHlT+958bZ8TdPS+2s2nS8/n7yW5eJjr7d8fE1nfHmaL9I5nHnOixkv4WPx0lsuipQ/"
    "rUGzaQ/5PuvNeDY/Ofu0/m5UnH3KV+U0m6ejwluuZjNe/Oyn0/z980lwUn0xzl5eS/FF7+zTgr+kk7R8WIwK+NSrWZ6yWTpfZvnc"
    "K9LnzydJ8PEqjAVg3eJblr4vG8fe8jV/vyqypwH0DI74J16ZLwbpc3meTqcAx9D733k+mzzyafr5JPIbH4fCv+nmSzEk3/P8TZDe"
    "PAki6CWdpo+lMIXDvx/phvKWIHDof2vrxHFtvYA2jys7v6yHEYblO1+m5/n09+ypfIVeT7yn9JmvpqX8Lq6/G+fv1+l2uMgpFb08"
    "5tPl+q/3vmkdoFPEYooDRE+8x9WyzGdbHjHk5U/hMAPfZtl8/dWM/7Ud/F2SEDHKbDjQlgO1OOLDULqF4i2UtqAkPiVbD76ny/JL"
    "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"
    "/pQW4hNcM895XlYfevVPkq0WXl5kYt+O+O2vzyeiVlPwrDzxFnyRFpPs73Q9buuRg5Z/59B0erHIxBOMmMQsROKC/JHCHeTj9sT6"
    "Jape/btrZ/8HUEsDBBQAAAAIAGcxPl29vdMqmwwAAGxVAAAYAAAAeGwvd29ya3NoZWV0cy9zaGVldDIueG1sjZxrT+NIFob/ihX1"
    "h1lNN8R1s4NoJKcDCcNVEHa0n1YFGHCT2Fnbgen+9esbqQBVPq8004Dt89r12Inr8aX2X7P8uXiK49L7Z7lIi++Dp7Jc7e3uFndP"
    "8VIXO9kqTqs5D1m+1GX1Z/64W6zyWN83RcvFLhsO1e5SJ+ngYL+Zdpkf7GfrcpGk8WXuFevlUue/xvEie/0+8AdvE66Sx6eynrB7"
    "sL/Sj/F1XN6sLvPqr91Nyn2yjNMiyVIvjx++DyJ/bxawuqBZ4t9J/Fps/e4VT9nrNE/uT6s1Vw0ZDrxS317Hi/iujO+bdf/OsuX1"
    "nV7E3weSb/15XrduUS0yrIpqIrdZ9lxnHt/XOdVKmpR6S1Y6rapvs7LMlqfxQznwdDXjJf4RL6qASFYN/F+7tXKwaUwdtf3722Yf"
    "NVQrSre6iH9ki7+T+/Lp+yAcePfxg14vyq1pO4qz0GdyM+8qe53FHUWx06ztLlsUzb/ea1uldqRgIxUGVdnduqi2uYurYCyTtP2p"
    "/+n2w1ahL3f4ZoXWStZVso+Vvr/jB33r5F0l/1g5dBSIrkB8KBD+TugrMVTOjZRdpfxQyXxHgeoKwmbntTybXTXRpT7Yz7NXL6+X"
    "rtLqX6KqruKfpPXRfl3m1fSkqigPzm+uvNnxJPpPNN/fLauoevLuXfV/FbHJYZucimbRbIU97fLvy54YvonhvTFjnT574x/Rf70h"
    "90dqpHzGe2LFJlb0xs710zr12JDJnjA5+DBBbdJVk85cbb94n9rUjNuawLlJ0fl0Gp1aKn+0lcJReHMVHUfnlrpJWyedW7kTndzY"
    "Cg/bQuUoPDmcH15VW2td6VHXTBebyeH4cG6pm3Z13LXSq8PJsa1w1hW68FxHp5OLnr0cbHZq0B4ywyaoPje8HPj7uy/b+7BdJJBb"
    "iwipZPh+sR9dkotBs0le9Ld1b0+6Yr5Zh9kv3SzxedZRt2Xq86xpNyv4PGvWzQq32hMK6Qe+HO0IuWnVO2DhBlj4Buxg/+EgCv6s"
    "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"
    "AADxLgAAAAA="
)
LEBAR_KOLOM = {"A": 6.54296875, "B": 15.36328125, "C": 111.1796875, "D": 10.0, "E": 41.81640625,
               "F": 21.0, "G": 21.0, "H": 21.0}


def muat_template():
    wb = load_workbook(io.BytesIO(base64.b64decode("".join(TEMPLATE_B64))), keep_links=False)
    # Buang semua "nama terdefinisi" sisa template lama (BULAN, DINO, money, so ...). Nama-nama itu menunjuk ke
    # workbook lain yang tidak ada dan itulah yang membuat Excel menampilkan "menemukan masalah pada isi".
    for n in list(wb.defined_names):
        del wb.defined_names[n]
    for sh in wb.worksheets:
        for n in list(sh.defined_names):
            del sh.defined_names[n]
    return wb


def gaya(dst, src):
    dst._style = copy.copy(src._style)


def judul_periode(r):
    pa, pk = r.periode_awal, r.periode_akhir
    if pa.year == pk.year and pa.month == 1 and pk.month == 12:
        return f"Tahun {pa.year}"
    if (pa.year, pa.month) == (pk.year, pk.month):
        return f"Bulan {NAMA_BULAN[pa.month]} Tahun {pa.year}"
    if pa.year == pk.year:
        return f"Bulan {NAMA_BULAN[pa.month]} - {NAMA_BULAN[pk.month]} Tahun {pa.year}"
    return f"Periode {NAMA_BULAN[pa.month]} {pa.year} - {NAMA_BULAN[pk.month]} {pk.year}"


def tulis_sheet(wb, r, nama_sheet, nama_perusahaan=None):
    """Tulis sheet bank memakai gaya template. Mengembalikan nomor baris 'Total Mutasi'."""
    tpl = wb["_tpl"]
    ws = wb.create_sheet(nama_sheet)
    ws.sheet_view.showGridLines = False

    # kop
    kop = {1: nama_perusahaan or r.nama, 2: "NPWP", 3: f"Bank {r.bank}_ {r.no_rek}", 4: judul_periode(r)}
    for baris, teks in kop.items():
        c = ws.cell(baris, 1, teks)
        gaya(c, tpl.cell(baris, 1))

    # judul kolom, saldo awal
    for c in range(1, 9):
        x = ws.cell(6, c, tpl.cell(6, c).value)
        gaya(x, tpl.cell(6, c))
        gaya(ws.cell(7, c), tpl.cell(7, c))
    ws["A7"] = 1
    ws["B7"] = r.periode_awal
    ws["C7"] = "SALDO AWAL"
    ws["H7"] = float(r.saldo_awal)

    # baris data
    awal = 8
    n = len(r.transaksi)
    akhir = awal + n - 1
    for i, t in enumerate(r.transaksi):
        row = awal + i
        for c in range(1, 9):
            gaya(ws.cell(row, c), tpl.cell(8, c))
        ws.cell(row, 1).value = f"=A{row-1}+1"
        ws.cell(row, 2).value = t["tgl"]
        ws.cell(row, 3).value = t["uraian"]
        if t.get("periksa"):                                        # hasil OCR yang perlu dicek manual
            ws.cell(row, 3).fill = PatternFill("solid", fgColor="FFFF00")
        if isinstance(t["uraian"], str) and t["uraian"][:1] in "=+-@":
            ws.cell(row, 3).data_type = "s"     # uraian yang diawali '=' jangan dibaca Excel sebagai rumus
        if t["masuk"]:
            ws.cell(row, 6).value = float(t["masuk"])
        if t["keluar"]:
            ws.cell(row, 7).value = float(t["keluar"])
        ws.cell(row, 8).value = f"=H{row-1}+F{row}-G{row}"

    # bagian bawah: baris template 9..72 digeser ke bawah data
    geser = akhir + 1 - 9
    for t_row in range(9, 73):
        for c in range(1, 9):
            gaya(ws.cell(t_row + geser, c), tpl.cell(t_row, c))
    tot = 9 + geser
    ws.cell(tot, 3).value = "Total Mutasi"
    ws.cell(tot, 6).value = f"=SUM(F{awal}:F{akhir})"
    ws.cell(tot, 7).value = f"=SUM(G{awal}:G{akhir})"
    ws.cell(tot, 8).value = f"=H7+F{tot}-G{tot}"
    a0, a1 = 13 + geser, 70 + geser
    for t_row in range(13, 71):
        row = t_row + geser
        ws.cell(row, 4).value = tpl.cell(t_row, 4).value
        ws.cell(row, 5).value = tpl.cell(t_row, 5).value
        ws.cell(row, 6).value = f"=SUMIF($D${awal}:$D${akhir},D{row},$F${awal}:$F${akhir})"
        ws.cell(row, 7).value = f"=SUMIF($D${awal}:$D${akhir},D{row},$G${awal}:$G${akhir})"
    ws.cell(71 + geser, 6).value = f"=SUM(F{a0}:F{a1})"
    ws.cell(71 + geser, 7).value = f"=SUM(G{a0}:G{a1})"
    ws.cell(72 + geser, 6).value = f"=F{71 + geser}-F{tot}"
    ws.cell(72 + geser, 7).value = f"=G{71 + geser}-G{tot}"

    for kol, lebar in LEBAR_KOLOM.items():
        ws.column_dimensions[kol].width = lebar
    ws.freeze_panes = "A7"
    ws.auto_filter.ref = f"A6:H{akhir}"
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "portrait"
    return tot


def gabung_rekap(daftar):
    """Gabung beberapa bulan (bank + rekening sama) menjadi satu Rekap kronologis."""
    g = Rekap()
    p = daftar[0]
    g.bank, g.nama, g.no_rek = p.bank, p.nama, p.no_rek
    g.periode_awal, g.periode_akhir = daftar[0].periode_awal, daftar[-1].periode_akhir
    g.saldo_awal = daftar[0].saldo_awal
    for r in daftar:
        g.transaksi.extend(r.transaksi)
    return g


def nama_sheet_gabungan(daftar):
    r0, r1 = daftar[0], daftar[-1]
    pa, pk = r0.periode_awal, r1.periode_akhir
    if (pa.year, pa.month) == (pk.year, pk.month):
        akhir = NAMA_BULAN[pa.month]
    elif pa.year == pk.year:
        akhir = str(pa.year)
    else:
        akhir = f"{pa.year}-{pk.year}"
    nama = f"{r0.bank}_ {r0.no_rek}_{akhir}"
    if len(nama) > 31 and akhir in NAMA_BULAN:                 # nama bulan panjang (mis. September) -> singkat 3 huruf
        nama = f"{r0.bank}_ {r0.no_rek}_{akhir[:3]}{pa.year % 100:02d}"
    return nama[:31]


def tulis_excel(daftar, path_out, nama_perusahaan=None):
    """daftar = beberapa Rekap dari bank+rekening yang sama (mis. 12 bulan).
    Semua digabung berurutan waktu dalam SATU sheet, saldo mengalir dari saldo awal bulan pertama."""
    daftar = sorted(daftar, key=lambda x: x.periode_awal)
    semua_ok, semua_pesan, prev = True, [], None
    for r in daftar:
        pesan, ok = validasi(r)
        if prev is not None:
            saldo_prev = prev.saldo_awal + sum(t["masuk"] - t["keluar"] for t in prev.transaksi)
            berurutan = (prev.periode_akhir + dt.timedelta(days=1)) == r.periode_awal
            if not berurutan:
                ok = False
                pesan.append(f"  !! Bulan tidak berurutan: sebelumnya s/d {prev.periode_akhir}, ini mulai {r.periode_awal} (ada bulan yang hilang / PDF ganda?)")
            elif saldo_prev != r.saldo_awal:
                ok = False
                pesan.append(f"  !! Saldo awal PDF {r.saldo_awal:,.2f} tidak sama dengan saldo akhir bulan sebelumnya {saldo_prev:,.2f}")
        prev = r
        semua_ok &= ok
        semua_pesan.append((f"[{judul_periode(r).replace('Bulan ', '').replace('Periode ', '')}]", pesan, ok))
    wb = muat_template()          # berisi sheet COA (NERACA LAJUR) + gaya tabel bank
    tulis_sheet(wb, gabung_rekap(daftar), nama_sheet_gabungan(daftar), nama_perusahaan)
    del wb["_tpl"]
    for sh in wb.worksheets:
        sh.sheet_view.tabSelected = False
    wb.active = len(wb.worksheets) - 1
    wb.worksheets[-1].sheet_view.tabSelected = True
    wb.save(path_out)
    return semua_ok, semua_pesan


def nama_file_out(daftar, perusahaan=None):
    """Format: REKAP BANK <BANK> <NAMA PERUSAHAAN/ORANG>_<TAHUN/BULAN> (<NO REKENING>).xlsx
    contoh: REKAP BANK BCA NUR HIDAYAT_2025 (0319696123).xlsx"""
    if not isinstance(daftar, list):
        daftar = [daftar]
    daftar = sorted(daftar, key=lambda x: x.periode_awal)
    r0, r1 = daftar[0], daftar[-1]
    pa, pk = r0.periode_awal, r1.periode_akhir
    if pa.year == pk.year and pa.month == 1 and pk.month == 12:
        per = f"{pa.year}"
    elif pa.year != pk.year:
        per = f"{pa.year}-{pk.year}"
    elif pa.month == pk.month:
        per = f"{NAMA_BULAN[pa.month].upper()} {pa.year}"
    else:
        per = f"{NAMA_BULAN[pa.month].upper()}-{NAMA_BULAN[pk.month].upper()} {pa.year}"
    nama = (perusahaan or r0.nama or "").strip().upper()
    nama = re.sub(r'[\\/:*?"<>|]', " ", nama)
    nama = re.sub(r"\s+", " ", nama).strip()
    kepala = f"{r0.bank.upper()} {nama}".strip()
    return f"REKAP BANK {kepala}_{per} ({r0.no_rek}).xlsx"


def proses(files, folder_out, perusahaan=None, cetak=print):
    """Baca semua PDF, kelompokkan per (bank, no. rekening), tiap kelompok jadi SATU file Excel."""
    global _PROGRESS
    _PROGRESS = cetak
    os.makedirs(folder_out, exist_ok=True)
    kelompok, gagal = defaultdict(list), []
    for f in files:
        try:
            cetak(f"Membaca {os.path.basename(f)} ...")
            r = baca_pdf(f)
            r.sumber = os.path.basename(f)
            cetak(f"Dibaca : {r.sumber}  ({r.bank} {r.no_rek}, {NAMA_BULAN[r.periode_awal.month]} {r.periode_awal.year}, {len(r.transaksi)} transaksi)")
            for c in r.catatan_info:
                if "diambil dari" in c or "dibaca otomatis" in c:
                    cetak("  ! " + c)
            kelompok[(r.bank, r.no_rek)].append(r)
        except Exception as e:  # noqa
            gagal.append(f"GAGAL {os.path.basename(f)}: {e}")
            cetak(gagal[-1])
    hasil = []
    for (bank, no), daftar in kelompok.items():
        # PDF ganda untuk bulan yang sama -> pakai satu saja
        uniq = {}
        for r in daftar:
            k = (r.periode_awal, r.periode_akhir)
            if k in uniq:
                cetak(f"  ! {r.sumber} sama periodenya dengan {uniq[k].sumber}, dilewati")
            else:
                uniq[k] = r
        daftar = list(uniq.values())
        out = os.path.join(folder_out, nama_file_out(daftar, perusahaan))
        ok, pesan = tulis_excel(daftar, out, perusahaan)
        cetak(f"\n== {bank} {no}  ({len(daftar)} file/bulan jadi 1 Excel, 1 sheet)")
        for judul, ps, o in pesan:
            cetak(f" {judul}")
            cetak("\n".join(ps))
        cetak(f"  -> {out}")
        hasil.append(("OK    " if ok else "CEK   ") + f"{os.path.basename(out)}  ({len(daftar)} file)")
    return hasil + gagal


def _tulis_log_error():
    """Simpan jejak error ke file supaya bisa dikirim/diperiksa (aplikasi tanpa jendela hitam)."""
    import tempfile
    import traceback
    try:
        path = os.path.join(tempfile.gettempdir(), "rekap_bank_error.log")
        with open(path, "w", encoding="utf-8") as f:
            f.write(traceback.format_exc())
        return path
    except Exception:  # noqa
        return ""


def jalankan_gui():
    """Jendela lokal (tkinter): pilih PDF -> pilih folder hasil -> proses dengan log berjalan -> otomatis tertutup.
    Semua berjalan di komputer sendiri; pemrosesan di thread terpisah agar jendela tidak 'not responding'."""
    import queue
    import threading
    import tkinter as tk
    from tkinter import filedialog, messagebox

    antrian = queue.Queue()
    root = tk.Tk()
    root.title("Rekap Bank  -  PDF ke Excel")
    root.geometry("760x430")
    root.attributes("-topmost", True)                       # jangan sampai tersembunyi di belakang jendela lain
    root.after(600, lambda: root.attributes("-topmost", False))
    status = tk.Label(root, text="Pilih file PDF mutasi bank...", anchor="w", font=("Segoe UI", 10, "bold"))
    status.pack(fill="x", padx=10, pady=(10, 4))
    kotak = tk.Text(root, wrap="none", font=("Consolas", 9))
    kotak.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    def keluar(*_):
        # hentikan proses sepenuhnya supaya tidak ada yang tertinggal di Task Manager & RAM langsung lepas
        try:
            root.destroy()
        except Exception:  # noqa
            pass
        os._exit(0)

    root.protocol("WM_DELETE_WINDOW", keluar)

    def kerja(files, folder):
        try:
            hasil = proses(files, folder, cetak=lambda m="": antrian.put(("log", str(m))))
        except Exception as e:  # noqa
            _tulis_log_error()
            hasil = [f"GAGAL: {e}"]
        antrian.put(("selesai", hasil))

    def poll():
        try:
            while True:
                jenis, isi = antrian.get_nowait()
                if jenis == "log":
                    kotak.insert("end", isi + "\n")
                    kotak.see("end")
                else:
                    status.config(text="Selesai")
                    messagebox.showinfo("Selesai", "\n".join(isi) or "Tidak ada file diproses", parent=root)
                    keluar()
        except queue.Empty:
            pass
        root.after(150, poll)

    def mulai():
        try:
            files = filedialog.askopenfilenames(parent=root, title="Pilih PDF mutasi bank (boleh banyak)",
                                                filetypes=[("PDF", "*.pdf")])
            if not files:
                keluar()
            folder = filedialog.askdirectory(parent=root, title="Pilih folder untuk menyimpan hasil Excel")
            if not folder:
                keluar()
            status.config(text=f"Memproses {len(files)} file...")
            threading.Thread(target=kerja, args=(list(files), folder), daemon=True).start()
            poll()
        except Exception as e:  # noqa
            _tulis_log_error()
            messagebox.showerror("Error", str(e), parent=root)
            keluar()

    root.after(300, mulai)
    root.mainloop()
    keluar()


def main():
    # aplikasi 'windowed' (.exe tanpa konsol) tidak punya stdout/stderr -> jangan sampai print/flush menyebabkan error
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w")
    if len(sys.argv) == 1:
        try:
            jalankan_gui()
            return
        except ImportError:
            pass
        except SystemExit:
            raise
        except Exception:  # noqa
            _tulis_log_error()
            os._exit(1)
    ap = argparse.ArgumentParser(description="Rekap mutasi bank dari PDF ke Excel (BNI, BCA Giro, Mega, Mandiri)")
    ap.add_argument("pdf", nargs="*", help="file PDF mutasi bank")
    ap.add_argument("--folder", help="proses semua PDF di folder ini")
    ap.add_argument("-o", "--output", default=".", help="folder hasil (default: folder saat ini)")
    ap.add_argument("--perusahaan", help="nama untuk judul sheet (default: nama rekening di PDF)")
    a = ap.parse_args()
    files = list(a.pdf)
    if a.folder:
        files += [os.path.join(a.folder, f) for f in sorted(os.listdir(a.folder)) if f.lower().endswith(".pdf")]
    if not files:
        ap.print_help(); sys.exit(1)
    proses(files, a.output, a.perusahaan)


if __name__ == "__main__":
    main()
