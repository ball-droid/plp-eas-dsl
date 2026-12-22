#!/usr/bin/env python3
"""Gabungkan panduan semua varian menjadi satu PDF lengkap.

Nama  : Kemal Ardian
NIM   : 251524053
Kelas : 2B

Dijalankan dengan Python yang memiliki pymupdf:
    python _tools/build_panduan_lengkap.py

Sumber: _build/pdf_varian/*.pdf hasil ekspor panduan tiap varian.
Keluaran: Panduan_EAS_PLP_2B_Lengkap.pdf di akar folder proyek.
"""
from pathlib import Path

import pymupdf

BASE = Path(__file__).resolve().parent.parent
ARSIP = BASE / "_build" / "pdf_varian"
KELUAR = BASE / "Panduan_EAS_PLP_2B_Lengkap.pdf"

VARIAN = [
    ("01-kasir-dasar", "Panduan_01_Kasir_Dasar.pdf", "01. Kasir Dasar",
     "check ... uses ...; class, field, method, constant, local"),
    ("02-kuis-keyword-duplikat", "Panduan_02_Kuis_Keyword_Duplikat.pdf",
     "02. Kuis Keyword Duplikat",
     "konstanta, reserved keyword, duplikat atribut"),
    ("03-java-lengkap", "Panduan_03_Java_Lengkap.pdf", "03. Java Lengkap",
     "13 jenis deklarasi (interface, enum, record, dll.)"),
    ("04-sintaks-alternatif", "Panduan_04_Sintaks_Alternatif.pdf",
     "04. Sintaks Alternatif",
     "periksa ... pakai ...; jenis berbahasa Indonesia"),
    ("05-konvensi-ketat", "Panduan_05_Konvensi_Ketat.pdf",
     "05. Konvensi Ketat",
     "tanpa angka, tanpa kapital berurutan"),
    ("06-uji-dan-error", "Panduan_06_Uji_Dan_Error.pdf",
     "06. Uji dan Error",
     "komentar, DILEWATI, aturan ganda/rusak, ERROR"),
    ("07-lingkup-deklarasi", "Panduan_07_Lingkup_Deklarasi.pdf",
     "07. Lingkup dan Deklarasi Tersembunyi",
     "lingkup bersarang, konstanta interface, for-each, catch, lambda"),
]


def buat_halaman_sampul(doc, halaman_varian):
    page = doc.new_page(width=595, height=842)

    page.insert_textbox(
        pymupdf.Rect(50, 55, 545, 80),
        "SIMULASI EAS PLP TEORI 2B 2026",
        fontsize=11, fontname="hebo", align=1)
    page.insert_textbox(
        pymupdf.Rect(50, 82, 545, 138),
        f"Panduan Lengkap {len(halaman_varian)} Varian",
        fontsize=22, fontname="hebo", align=1)
    page.insert_textbox(
        pymupdf.Rect(50, 142, 545, 164),
        "DSL Pemeriksa Penamaan Identifier Java",
        fontsize=13, fontname="helv", align=1)
    page.insert_textbox(
        pymupdf.Rect(50, 170, 545, 192),
        "Kemal Ardian / 251524053 / Kelas 2B",
        fontsize=10.5, fontname="helv", align=1)
    page.draw_line(pymupdf.Point(50, 205), pymupdf.Point(545, 205),
                   color=(0.2, 0.2, 0.2), width=0.8)

    page.insert_textbox(
        pymupdf.Rect(50, 218, 545, 270),
        f"Satu PDF ini memuat {len(halaman_varian)} varian simulasi EAS. Setiap varian berisi studi kasus "
        "karangan A/B/C, penjelasan Soal 1 (token dan regex), Soal 2 (EBNF), serta berkas "
        "dan keluaran nyata untuk Soal 3 dan 4. Soal 5 adalah prediksi pengujian.",
        fontsize=9.5, fontname="helv", align=0, lineheight=1.25)

    x0 = 54
    kolom = [26, 142, 247, 70]
    xs = [x0]
    for w in kolom:
        xs.append(xs[-1] + w)
    y = 292
    tinggi_header = 24
    tinggi_baris = 43

    page.draw_rect(pymupdf.Rect(xs[0], y, xs[-1], y + tinggi_header),
                   color=(0, 0, 0), fill=(0.85, 0.89, 0.95), width=0.6)
    page.insert_textbox(pymupdf.Rect(xs[0] + 3, y + 4, xs[1] - 3, y + 21),
                        "No", fontsize=8.5, fontname="hebo", align=1)
    page.insert_textbox(pymupdf.Rect(xs[1] + 3, y + 4, xs[2] - 3, y + 21),
                        "Varian", fontsize=8.5, fontname="hebo", align=0)
    page.insert_textbox(pymupdf.Rect(xs[2] + 3, y + 4, xs[3] - 3, y + 21),
                        "Fokus", fontsize=8.5, fontname="hebo", align=0)
    page.insert_textbox(pymupdf.Rect(xs[3] + 3, y + 4, xs[4] - 3, y + 21),
                        "Halaman", fontsize=8.5, fontname="hebo", align=1)
    y += tinggi_header

    for i, (_, _, judul, fokus, awal, akhir) in enumerate(halaman_varian, 1):
        page.draw_rect(pymupdf.Rect(xs[0], y, xs[-1], y + tinggi_baris),
                       color=(0, 0, 0), width=0.4)
        for x in xs[1:-1]:
            page.draw_line(pymupdf.Point(x, y), pymupdf.Point(x, y + tinggi_baris),
                           color=(0, 0, 0), width=0.4)
        page.insert_textbox(pymupdf.Rect(xs[0] + 3, y + 12, xs[1] - 3, y + 31),
                            str(i), fontsize=8.5, fontname="helv", align=1)
        page.insert_textbox(pymupdf.Rect(xs[1] + 4, y + 8, xs[2] - 4, y + 38),
                            judul, fontsize=8.5, fontname="hebo", align=0)
        page.insert_textbox(pymupdf.Rect(xs[2] + 4, y + 6, xs[3] - 4, y + 40),
                            fokus, fontsize=8, fontname="helv", align=0)
        label = str(awal) if awal == akhir else f"{awal}-{akhir}"
        page.insert_textbox(pymupdf.Rect(xs[3] + 3, y + 12, xs[4] - 3, y + 31),
                            label, fontsize=8.5, fontname="helv", align=1)
        y += tinggi_baris

    page.insert_textbox(
        pymupdf.Rect(50, y + 24, 545, y + 90),
        "Penekanan belajar: Soal 1 dan 2 tertulis. Tiga diagram yang perlu dihafal: "
        "token dengan batas kata, empat regex konvensi, dan EBNF dengan produksi yang "
        "diakhiri titik koma. Soal 3 dan 4 cukup menyalin berkas dari folder varian.",
        fontsize=9, fontname="helv", align=0, lineheight=1.25)
    page.insert_textbox(
        pymupdf.Rect(50, 790, 545, 812),
        "Semua tabel hasil dan parse tree berasal dari run nyata. "
        "Studi kasus A/B/C adalah simulasi.",
        fontsize=7.5, fontname="helv", align=1)


def main():
    if not ARSIP.exists():
        raise SystemExit("Folder arsip PDF belum ada: " + str(ARSIP))
    sumber = []
    total = 1
    info = []
    for folder, nama, judul, fokus in VARIAN:
        pdf = ARSIP / nama
        if not pdf.exists():
            raise SystemExit("PDF tidak ditemukan: " + str(pdf))
        d = pymupdf.open(pdf)
        n = len(d)
        awal = total + 1
        akhir = total + n
        total += n
        sumber.append(pdf)
        info.append((folder, nama, judul, fokus, awal, akhir))
        d.close()

    out = pymupdf.open()
    buat_halaman_sampul(out, info)
    for pdf in sumber:
        d = pymupdf.open(pdf)
        out.insert_pdf(d)
        d.close()

    toc = [[1, "Sampul dan Daftar Varian", 1]]
    for _, _, judul, _, awal, _ in info:
        toc.append([1, judul, awal])
    out.set_toc(toc)
    out.set_metadata({
        "title": f"Panduan Lengkap {len(VARIAN)} Varian Simulasi EAS PLP Teori 2B",
        "author": "Kemal Ardian",
        "subject": "DSL Pemeriksa Penamaan Identifier Java",
    })
    out.save(KELUAR, garbage=4, deflate=True)
    out.close()
    print(f"PDF lengkap: {KELUAR} ({total} halaman)")


if __name__ == "__main__":
    main()
