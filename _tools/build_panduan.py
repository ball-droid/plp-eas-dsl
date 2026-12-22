#!/usr/bin/env python3
"""Bangun panduan DOCX untuk setiap varian simulasi EAS PLP.

Nama  : Kemal Ardian
NIM   : 251524053
Kelas : 2B

Dijalankan dengan Python yang memiliki python-docx:
    python _tools/build_panduan.py

Semua angka dan tabel hasil dibaca dari hasil.txt hasil uji nyata.
"""
import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BASE = Path(__file__).resolve().parent.parent
VAR = BASE / "varian"
BUILD = BASE / "_build" / "docx"
BUILD.mkdir(parents=True, exist_ok=True)

FONT = "Times New Roman"
CODE_FONT = "Consolas"


def trim_kosong(baris):
    while baris and not baris[0].strip():
        baris = baris[1:]
    while baris and not baris[-1].strip():
        baris = baris[:-1]
    return baris


def baca_hasil(folder, nama="hasil.txt"):
    baris = (folder / nama).read_text(encoding="utf-8").splitlines()
    i_lark = baris.index("PARSE TREE DSL (LARK)")
    i_cst = baris.index("TREE-SITTER CST")
    i_head = next(i for i, b in enumerate(baris) if b.startswith("Baris |"))
    pohon = trim_kosong(baris[i_lark + 1:i_cst])
    cst = trim_kosong(baris[i_cst + 1:i_head])
    header = [x.strip() for x in baris[i_head].split("|")]
    rows = []
    ringkas = ""
    kode_keluar = ""
    for b in baris[i_head + 1:]:
        kolom = [x.strip() for x in b.split("|")]
        if len(kolom) == len(header) and kolom[0].isdigit():
            rows.append(kolom)
        elif re.match(r"^\d+ identifier", b):
            ringkas = b.strip()
        else:
            m = re.match(r"^\(kode keluar (\d+)\)$", b.strip())
            if m:
                kode_keluar = m.group(1)
    return {
        "pohon": "\n".join(pohon),
        "cst": "\n".join(cst),
        "header": header,
        "rows": rows,
        "ringkas": ringkas,
        "keluar": kode_keluar,
    }


def shade_paragraf(paragraf, warna):
    pPr = paragraf._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), warna)
    pPr.append(shd)


def shade_sel(cell, warna):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), warna)
    tcPr.append(shd)


def siapkan_dokumen():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)

    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(11)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.1

    for name, size in (("Heading 1", 14), ("Heading 2", 12), ("Heading 3", 11)):
        st = doc.styles[name]
        st.font.name = FONT
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.space_before = Pt(10)
        st.paragraph_format.space_after = Pt(4)
        st.paragraph_format.keep_with_next = True
    return doc


def tambah_paragraf(doc, teks, italic=False, bold=False):
    p = doc.add_paragraph()
    run = p.add_run(teks)
    run.italic = italic
    run.bold = bold
    return p


def tambah_bullet(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.add_run(item)


def tambah_nomor(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.paragraph_format.space_after = Pt(2)
        p.add_run(item)


def tambah_kode(doc, teks, size=8.5):
    teks = teks.rstrip("\n")
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.25)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    shade_paragraf(p, "F2F2F2")
    run = p.add_run()
    for i, line in enumerate(teks.split("\n")):
        if i:
            run.add_break()
        run.add_text(line)
    run.font.name = CODE_FONT
    run.font.size = Pt(size)
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), CODE_FONT)
    return p


def tambah_tabel(doc, header, rows, widths, font_size=8.5, code_cols=()):
    table = doc.add_table(rows=1, cols=len(header))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    hdr = table.rows[0]
    for i, teks in enumerate(header):
        cell = hdr.cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(str(teks))
        run.bold = True
        run.font.name = FONT
        run.font.size = Pt(font_size)
        shade_sel(cell, "D9E2F3")
    trPr = hdr._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)

    for data in rows:
        cells = table.add_row().cells
        for i, teks in enumerate(data):
            cell = cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(str(teks))
            run.font.size = Pt(font_size)
            run.font.name = CODE_FONT if i in code_cols else FONT

    for i, w in enumerate(widths):
        table.columns[i].width = Cm(w)
        for row in table.rows:
            row.cells[i].width = Cm(w)
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        trPr.append(cs)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(2)
    return table


def tulis_blok(doc, blocks):
    for b in blocks:
        jenis = b["jenis"]
        if jenis == "paragraf":
            tambah_paragraf(doc, b["text"])
        elif jenis == "bullet":
            tambah_bullet(doc, b["items"])
        elif jenis == "nomor":
            tambah_nomor(doc, b["items"])
        elif jenis == "kode":
            tambah_kode(doc, b["text"], b.get("size", 8.5))
        elif jenis == "tabel":
            tambah_tabel(doc, b["header"], b["rows"], b["widths"],
                         b.get("font_size", 8.5), b.get("code_cols", ()))
        elif jenis == "sub":
            doc.add_heading(b["text"], level=3)
        else:
            raise ValueError("blok tidak dikenal: " + jenis)


def kelompokkan(rows):
    urutan = []
    data = {}
    for r in rows:
        baris, jenis, nama = r[0], r[1], r[2]
        if jenis not in data:
            data[jenis] = {}
            urutan.append(jenis)
        data[jenis].setdefault(nama, []).append(baris)
    out = []
    for jenis in urutan:
        bagian = []
        for nama, bs in data[jenis].items():
            bagian.append(f"{nama} (baris {', '.join(bs)})")
        out.append((jenis, "; ".join(bagian)))
    return out


def konvensi_standar():
    return [
        ["PascalCase",
         "Diawali huruf kapital; sisanya huruf atau angka; tanpa garis bawah. Nama satu kata dan kapital berurutan boleh.",
         r"^[A-Z][A-Za-z0-9]*$", "RekapNilai", "rekapNilai"],
        ["camelCase",
         "Diawali huruf kecil; sisanya huruf atau angka; tanpa garis bawah. Kapital berurutan boleh.",
         r"^[a-z][A-Za-z0-9]*$", "namaKasir", "NamaKasir"],
        ["snake_case",
         "Huruf kecil dan angka, bagian dipisah satu garis bawah; garis bawah tidak di awal, akhir, atau dobel.",
         r"^[a-z][a-z0-9]*(?:_[a-z0-9]+)*$", "total_bayar", "total__x"],
        ["UPPER_SNAKE_CASE",
         "Huruf kapital dan angka, bagian dipisah satu garis bawah; garis bawah tidak di awal, akhir, atau dobel.",
         r"^[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)*$", "MAKS_NILAI", "batasLulus"],
    ]


def konvensi_ketat():
    return [
        ["PascalCase",
         "Setiap kata: satu huruf kapital lalu satu atau lebih huruf kecil. Tanpa angka dan tanpa dua kapital berurutan.",
         r"^[A-Z][a-z]+(?:[A-Z][a-z]+)*$", "GudangBarang", "RekapNILAI"],
        ["camelCase",
         "Kata pertama huruf kecil; kata berikutnya kapital lalu huruf kecil. Tanpa angka dan tanpa kapital berurutan.",
         r"^[a-z]+(?:[A-Z][a-z]+)*$", "namaBarang", "kodeBarang2"],
        ["snake_case",
         "Kata huruf kecil dipisah satu garis bawah. Tanpa angka.",
         r"^[a-z]+(?:_[a-z]+)*$", "jumlah_item", "jumlahItem"],
        ["UPPER_SNAKE_CASE",
         "Kata huruf kapital dipisah satu garis bawah. Tanpa angka.",
         r"^[A-Z]+(?:_[A-Z]+)*$", "BATAS_STOK", "stok_minimum"],
    ]


def token_dasar(jenis_regex, jenis_contoh):
    return [
        ["CHECK", r"\bcheck\b", "check", "kata perintah"],
        ["USES", r"\buses\b", "uses", "penghubung"],
        ["JENIS", jenis_regex, jenis_contoh, "jenis identifier"],
        ["GAYA", r"\b(?:PascalCase|camelCase|snake_case|UPPER_SNAKE_CASE)\b",
         "camelCase", "nama konvensi"],
        ["SEMICOLON", ";", ";", "penutup perintah"],
        ["WHITESPACE", r"\s+", "spasi/baris baru", "diabaikan lexer"],
    ]


def ebnf_notes_dasar(perintah_contoh="check"):
    return [
        ["program = aturan , { aturan } ;",
         "Minimal satu aturan. Koma berarti urutan, { aturan } berarti nol atau lebih aturan tambahan. Di Lark ditulis program: aturan+."],
        [f"aturan = \"{perintah_contoh}\" , jenis , \"uses\" , konvensi , \";\" ;" if perintah_contoh == "check"
         else "perintah = \"periksa\" , jenis , \"pakai\" , konvensi , \";\" ;",
         "Satu perintah wajib berpola tetap. Kata perintah dan penghubung adalah literal, jenis dan konvensi adalah nonterminal, titik koma menutup perintah."],
        ["jenis = ...", "Pilihan jenis identifier. Pengguna menulis tepat satu jenis pada setiap perintah."],
        ["konvensi = ...", "Pilihan nama konvensi, ditulis persis dan peka huruf besar-kecil."],
    ]


def blok_soal1(cfg):
    blocks = [
        {"jenis": "paragraf", "text":
            "Token DSL dan pola validasi nama adalah dua pekerjaan berbeda. Lexer Lark mengenali kata-kata perintah "
            "pada aturan.dsl. Interpreter memakai regex konvensi untuk memeriksa nama identifier yang ditemukan di "
            "source code."},
        {"jenis": "sub", "text": "1A. Token DSL dan regex pengenalnya"},
        {"jenis": "tabel", "header": ["Token", "Regex", "Contoh", "Keterangan"],
         "rows": cfg["tokens"], "widths": [2.6, 6.7, 3.0, 4.3], "code_cols": (1, 2),
         "font_size": 7.8},
    ]
    if cfg.get("token_blocks"):
        blocks.extend(cfg["token_blocks"])
    else:
        blocks.append({"jenis": "bullet", "items": cfg["token_notes"]})
    blocks += [
        {"jenis": "sub", "text": "1B. Regex validasi empat konvensi"},
        {"jenis": "tabel",
         "header": ["Konvensi", "Aturan", "Regex", "Contoh lolos", "Contoh gagal"],
         "rows": cfg["konvensi"], "widths": [3.1, 3.0, 5.8, 2.3, 2.4],
         "code_cols": (2, 3, 4), "font_size": 7.5},
        {"jenis": "bullet", "items": cfg["regex_notes"]},
    ]
    if cfg.get("token_setelah_konvensi"):
        blocks.extend(cfg["token_setelah_konvensi"])
    return blocks


def blok_soal2(cfg):
    blocks = [
        {"jenis": "paragraf", "text":
            "Grammar berikut mendefinisikan struktur aturan.dsl. Terminal ditulis dengan tanda kutip, "
            "nonterminal dengan huruf kecil, dan setiap produksi diakhiri titik koma."},
        {"jenis": "kode", "text": cfg["ebnf"]},
        {"jenis": "tabel", "header": ["Produksi", "Penjelasan"],
         "rows": cfg["ebnf_notes"], "widths": [6.2, 10.4], "code_cols": (0,)},
        {"jenis": "bullet", "items": cfg["ebnf_extra"]},
        {"jenis": "sub", "text": "Contoh perintah benar dan salah"},
    ]
    blocks.extend(cfg["dsl_examples"])
    return blocks


def blok_soal3(cfg, hasil):
    folder = VAR / cfg["folder"]
    grammar_lark = (folder / "grammar.lark").read_text(encoding="utf-8").rstrip()
    blocks = [
        {"jenis": "paragraf", "text":
            "Bagian praktik ini sudah tersedia sebagai berkas di folder proyek. Salin isi grammar.lark untuk jawaban "
            "Lark, lalu tunjukkan keluaran pipeline. Pipeline memakai Lark untuk aturan DSL dan tree-sitter-java "
            "untuk source code."},
        {"jenis": "sub", "text": "Berkas grammar.lark"},
        {"jenis": "kode", "text": grammar_lark},
        {"jenis": "paragraf", "text":
            "Jalankan dari folder proyek: python pipeline.py aturan.dsl contoh.java"},
        {"jenis": "sub", "text": "Parse tree Lark (keluaran asli)"},
        {"jenis": "kode", "text": hasil["pohon"]},
        {"jenis": "sub", "text": "Peta node Tree-sitter ke jenis identifier"},
        {"jenis": "tabel", "header": ["Jenis DSL", "Cara Tree-sitter mengenali"],
         "rows": cfg["kind_map"], "widths": [3.4, 13.2], "code_cols": (0,)},
        {"jenis": "bullet", "items": cfg["tree_notes"]},
        {"jenis": "sub", "text": "CST Tree-sitter (keluaran asli)"},
        {"jenis": "kode", "text": hasil["cst"], "size": 7.8},
        {"jenis": "sub", "text": "Identifier yang ditemukan, dikelompokkan per jenis"},
        {"jenis": "tabel", "header": ["Jenis", "Nama (baris)"],
         "rows": kelompokkan(hasil["rows"]), "widths": [3.4, 13.2], "code_cols": (0,)},
    ]
    if cfg.get("soal3_tambahan"):
        blocks.extend(cfg["soal3_tambahan"])
    return blocks


def blok_soal4(cfg, hasil):
    blocks = [
        {"jenis": "paragraf", "text":
            "Pipeline menyambung dua hasil parser: aturan DSL dari Lark menjadi kamus jenis -> konvensi, lalu "
            "identifier dari Tree-sitter diperiksa satu per satu dengan regex konvensi yang sesuai."},
        {"jenis": "nomor", "items": cfg["pipeline_steps"]},
        {"jenis": "paragraf", "text":
            "Berkas yang dipakai: pipeline.py, aturan.dsl, dan contoh.java. Jalankan python pipeline.py aturan.dsl "
            "contoh.java. Kode keluar: 0 semua valid, 1 ada yang tidak valid, 2 aturan atau sumber ERROR."},
        {"jenis": "kode", "text": cfg.get("pipeline_snippet", "")},
        {"jenis": "paragraf", "text":
            "Hasil pemeriksaan (keluaran asli): " + hasil["ringkas"] + " (kode keluar " + hasil["keluar"] + ")."},
        {"jenis": "tabel", "header": hasil["header"], "rows": hasil["rows"],
         "widths": cfg["result_widths"],
         "code_cols": cfg.get("result_code_cols", (2, 3))},
        {"jenis": "bullet", "items": cfg["pipeline_notes"]},
    ]
    if cfg.get("soal4_tambahan"):
        blocks.extend(cfg["soal4_tambahan"])
    return blocks


def build_variant(cfg):
    folder = VAR / cfg["folder"]
    hasil = baca_hasil(folder)
    doc = siapkan_dokumen()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("SIMULASI EAS PLP TEORI 2B 2026")
    r.bold = True
    r.font.size = Pt(11)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(cfg["title"])
    r.bold = True
    r.font.size = Pt(19)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Kemal Ardian / 251524053 / Kelas 2B")
    r.font.size = Pt(10.5)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Studi kasus buatan. Penekanan: Soal 1 dan 2 (tertulis); Soal 3 dan 4 siap disalin dari folder.")
    r.italic = True
    r.font.size = Pt(9.5)

    doc.add_heading("Ringkasan", level=1)
    tambah_bullet(doc, cfg["summary"])

    doc.add_heading("Bagian A. Deskripsi Kasus", level=1)
    for teks in cfg["case_a"]:
        tambah_paragraf(doc, teks)

    doc.add_heading("Bagian B. Aturan Penamaan Identifier", level=1)
    for teks in cfg.get("case_b", []):
        tambah_paragraf(doc, teks)
    tambah_tabel(doc, ["Jenis identifier", "Konvensi"],
                 cfg["mapping"], [6.0, 10.6], code_cols=(0, 1))
    if cfg.get("extra_rules"):
        tambah_tabel(doc, ["Perintah tambahan", "Arti"],
                     cfg["extra_rules"], [7.5, 9.1], code_cols=(0,))
    if cfg.get("b_notes"):
        tambah_bullet(doc, cfg["b_notes"])

    doc.add_heading("Bagian C. Source Code", level=1)
    tambah_kode(doc, (folder / "contoh.java").read_text(encoding="utf-8"))

    doc.add_heading("Soal 1. Identifikasi Token dan Perancangan Regex", level=1)
    tulis_blok(doc, blok_soal1(cfg))

    doc.add_heading("Soal 2. Perancangan Grammar EBNF", level=1)
    tulis_blok(doc, blok_soal2(cfg))

    doc.add_heading("Soal 3. Implementasi Grammar dan Parsing", level=1)
    tulis_blok(doc, blok_soal3(cfg, hasil))

    doc.add_heading("Soal 4. Pipeline Interpreter", level=1)
    tulis_blok(doc, blok_soal4(cfg, hasil))

    if cfg.get("hasil_tambahan"):
        nama_berkas, judul = cfg["hasil_tambahan"]
        lain = baca_hasil(folder, nama_berkas)
        tulis_blok(doc, [
            {"jenis": "sub", "text": judul},
            {"jenis": "paragraf", "text":
                "Hasil pemeriksaan (keluaran asli): " + lain["ringkas"]
                + " (kode keluar " + lain["keluar"] + ")."},
            {"jenis": "tabel", "header": lain["header"], "rows": lain["rows"],
             "widths": cfg["result_widths"],
             "code_cols": cfg.get("result_code_cols", (2, 3))},
        ])

    if cfg.get("soal5"):
        doc.add_heading(cfg.get("judul5", "Soal 5. Pengujian dan Perbaikan"), level=1)
        tulis_blok(doc, cfg["soal5"])
        if cfg.get("soal5_tambahan"):
            tulis_blok(doc, cfg["soal5_tambahan"])

    doc.add_heading("Berkas dan Cara Menjalankan", level=1)
    tambah_tabel(doc, ["Berkas", "Fungsi"], cfg["files"], [5.4, 11.2],
                 code_cols=(0,))
    tambah_paragraf(doc, "Perintah uji dari folder varian:")
    tambah_kode(doc, "python uji.py")
    if cfg.get("closing"):
        tambah_bullet(doc, cfg["closing"])

    doc.core_properties.title = cfg["title"]
    doc.core_properties.author = "Kemal Ardian"
    out = BUILD / (cfg["slug"] + ".docx")
    doc.save(out)
    print("docx", out)


def susun_config():
    configs = []

    # ---------------- Variant 01 ----------------
    configs.append({
        "folder": "01-kasir-dasar",
        "slug": "01-kasir-dasar",
        "title": "01. Kasir Dasar: check ... uses ...",
        "summary": [
            "Bentuk DSL: check <jenis> uses <konvensi>; dengan jenis class, field, method, constant, local.",
            "Empat konvensi standar: PascalCase, camelCase, snake_case, UPPER_SNAKE_CASE.",
            "Source Java memuat 10 identifier: 5 valid, 5 tidak valid. Satu assignment dipakai untuk membuktikan pemakaian ulang tidak dihitung.",
            "Tidak ada aturan keyword atau duplikat. Varian ini paling dekat dengan pola soal simulasi 5 nomor.",
        ],
        "case_a": [
            "Tim pengembang aplikasi kasir KasirKu ingin memindahkan aturan penamaan identifier dari kode Python "
            "ke sebuah DSL. Aturan disimpan di aturan.dsl, satu baris untuk setiap jenis deklarasi. Jenis yang "
            "diperiksa: class, field, method, constant, dan local.",
            "Field yang memiliki modifier static dan final dianggap constant. Setiap nama yang dideklarasikan "
            "dihitung satu kali; pemakaian ulang di dalam ekspresi diabaikan.",
        ],
        "case_b": [
            "Konvensi yang boleh dipilih adalah empat konvensi berikut. Huruf A-Z dan a-z boleh dipakai; angka "
            "boleh muncul setelah huruf pertama; nama satu kata dan huruf kapital berurutan diperbolehkan. Untuk "
            "snake_case dan UPPER_SNAKE_CASE, bagian nama dipisahkan satu garis bawah."
        ],
        "mapping": [
            ["class", "PascalCase"], ["field", "camelCase"], ["method", "camelCase"],
            ["constant", "UPPER_SNAKE_CASE"], ["local", "snake_case"],
        ],
        "konvensi": konvensi_standar(),
        "tokens": token_dasar(r"\b(?:class|field|method|constant|local)\b", "method"),
        "token_notes": [
            r"Batas kata \b mencegah checkclass dibaca sebagai CHECK lalu JENIS. Pola JENIS dan GAYA juga memakai \b di ujung.",
            "Alternatif di dalam JENIS dan GAYA dipilih lexer berdasarkan teks terpanjang yang cocok; urutan nama konvensi tidak membuat camelCase tertukar dengan PascalCase.",
            "Spasi, tab, dan baris baru dikenali WHITESPACE lalu diabaikan. Spasi tidak muncul di parse tree.",
            "SEMICOLON adalah literal ; pada grammar. Tanda ini wajib ada setelah konvensi.",
            "Nama konvensi pada DSL adalah kata kunci (token GAYA), bukan pola nama identifier. Pola nama diperiksa terpisah oleh interpreter.",
        ],
        "regex_notes": [
            r"Tabel memakai ^...$ agar batas awal dan akhir terlihat. Di pipeline Python dipakai re.fullmatch sehingga penanda itu tidak perlu ditulis ulang.",
            "Aturan B mengizinkan angka setelah huruf pertama dan kapital berurutan. Karena itu PascalCase dan camelCase memakai [A-Za-z0-9]* setelah huruf pertama.",
            r"snake_case dan UPPER_SNAKE_CASE memakai (?:...)+ setelah setiap garis bawah. Garis bawah di akhir atau dua garis bawah berturut-turut ditolak.",
            "Pola hanya memeriksa bentuk. Reserved keyword dan duplikasi nama tidak dapat ditangkap regex konvensi; keduanya membutuhkan data lain (lihat varian 02).",
        ],
        "ebnf": (VAR / "01-kasir-dasar" / "grammar.ebnf").read_text(encoding="utf-8").rstrip(),
        "ebnf_notes": ebnf_notes_dasar(),
        "ebnf_extra": [
            "program memakai aturan+ di Lark. Tanda + setara aturan , { aturan } pada EBNF.",
            "Spasi di antara token tidak ditulis di EBNF karena lexer mengabaikannya. EBNF hanya mengatur urutan token.",
            "Grammar ini LALR(1) sederhana: setiap perintah diawali token CHECK dan diikuti urutan tetap.",
            "Grammar hanya menentukan apakah aturan.dsl sah secara sintaks. Arti jenis -> konvensi dijalankan interpreter di Soal 4.",
        ],
        "dsl_examples": [
            {"jenis": "paragraf", "text": "Benar: check method uses camelCase;"},
            {"jenis": "kode", "text": "check method uses camelCase;"},
            {"jenis": "bullet", "items": [
                "Diturunkan dari program -> aturan -> CHECK JENIS USES GAYA SEMICOLON.",
                "JENIS memilih method dan GAYA memilih camelCase. Parser selesai tanpa sisa token.",
            ]},
            {"jenis": "paragraf", "text": "Salah: check method camelCase;"},
            {"jenis": "kode", "text": "check method camelCase;"},
            {"jenis": "bullet", "items": [
                "Setelah membaca method, parser mengharapkan token USES. Token berikutnya adalah camelCase (GAYA), sehingga parsing gagal.",
                "Contoh salah lain: check method uses camelCase (tanpa titik koma). Parser menunggu ; sampai akhir berkas.",
                "check class uses PascalCase; yang ditulis dua kali untuk class lolos parser tetapi ditolak interpreter sebagai aturan ganda.",
            ]},
        ],
        "kind_map": [
            ["class", "class_declaration, ambil field name."],
            ["field", "variable_declarator yang parent-nya field_declaration tanpa static+final."],
            ["constant", "variable_declarator yang parent-nya field_declaration dengan modifiers berisi static dan final."],
            ["method", "method_declaration, ambil field name."],
            ["local", "variable_declarator yang parent-nya local_variable_declaration."],
        ],
        "tree_notes": [
            "Hanya node deklarasi yang diambil. Identifier yang muncul sebagai pemakaian di ekspresi tidak punya handler, jadi tidak dihitung.",
            "Deklarator ganda seperti int a, b; menghasilkan dua variable_declarator dan keduanya diambil.",
            "Nomor baris diambil dari start_point nama lalu ditambah satu (Tree-sitter mulai dari 0).",
            "Pipeline memakai tree-sitter-java; grammar Java resmi sudah mengenali static final, method, dan local variable. Tidak perlu mengubah grammar.js.",
        ],
        "pipeline_steps": [
            "Lark mem-parsing aturan.dsl. Setiap aturan menjadi pasangan jenis -> konvensi. Jenis yang sama dua kali ditolak.",
            "Tree-sitter mem-parsing contoh.java. Fungsi ekstrak() menelusuri node dan mengumpulkan (baris, jenis, nama).",
            "Interpreter mencari konvensi berdasarkan jenis. Jika jenis tidak punya aturan, hasilnya DILEWATI.",
            "Nama dicocokkan dengan re.fullmatch(POLA[gaya], nama). Cocok seluruhnya berarti VALID; selain itu TIDAK VALID.",
            "Tabel dicetak, lalu program mengembalikan kode keluar 1 karena ada nama tidak valid.",
        ],
        "pipeline_snippet":
            "def periksa(jenis, nama, aturan):\n"
            "    gaya = aturan.get(jenis)\n"
            "    if gaya is None:\n"
            "        return \"-\", \"DILEWATI\"\n"
            "    cocok = re.fullmatch(POLA[gaya], nama)\n"
            "    return gaya, \"VALID\" if cocok else \"TIDAK VALID\"",
        "pipeline_notes": [
            "Semua nama ditampilkan, termasuk yang valid. Jumlah baris tabel sama dengan jumlah identifier yang diekstrak.",
            "Pemakaian ulang total_bayar dan totalBayar pada baris assignment tidak menambah baris; total tetap 10 identifier.",
            "Aturan ganda ditolak di baca_aturan (ValueError). Kesalahan sintaks DSL dan kesalahan Tree-sitter menghasilkan kode keluar 2.",
        ],
        "result_widths": [1.2, 2.2, 3.8, 4.4, 3.2],
        "soal5": [
            {"jenis": "sub", "text": "Perbaikan lima nama yang gagal"},
            {"jenis": "tabel", "header": ["Nama awal", "Usulan", "Alasan"],
             "rows": [
                 ["batasHarian", "BATAS_HARIAN", "constant wajib UPPER_SNAKE_CASE"],
                 ["NamaPelanggan", "namaPelanggan", "field wajib camelCase"],
                 ["totalBayar", "total_bayar", "local wajib snake_case"],
                 ["CetakStruk", "cetakStruk", "method wajib camelCase"],
                 ["rekap_transaksi", "RekapTransaksi", "class wajib PascalCase"],
             ], "widths": [3.2, 3.4, 10.0], "code_cols": (0, 1)},
            {"jenis": "sub", "text": "Mengganti aturan local menjadi camelCase"},
            {"jenis": "paragraf", "text":
                "Gunakan lagi contoh.java asli dan ubah baris aturan local menjadi check local uses camelCase;. Dua nama "
                "local bertukar status, sedangkan nama lain tetap."},
            {"jenis": "tabel", "header": ["Nama", "Sebelum (snake_case)", "Sesudah (camelCase)"],
             "rows": [
                 ["total_bayar", "VALID", "TIDAK VALID"],
                 ["totalBayar", "TIDAK VALID", "VALID"],
             ], "widths": [4.0, 5.0, 5.0], "code_cols": (0,)},
            {"jenis": "bullet", "items": [
                "Hubungannya terlihat di hasil_local_camel.txt: sepuluh identifier, lima tidak valid, tetapi daftar tidak valid berubah.",
                "Jumlah pelanggaran tidak cukup untuk menguji interpreter. Dua aturan berbeda dapat menghasilkan jumlah pelanggaran yang sama dengan daftar nama yang berbeda.",
                "Pengujian harus membandingkan status per identifier (nama dan baris), bukan hanya total pelanggaran.",
            ]},
        ],
        "files": [
            ["aturan.dsl", "Aturan DSL yang di-parse Lark."],
            ["contoh.java", "Source code Java yang di-parse Tree-sitter."],
            ["grammar.ebnf", "Jawaban tertulis Soal 2."],
            ["grammar.lark", "Jawaban praktik Soal 3 (grammar Lark)."],
            ["pipeline.py", "Ekstraksi Tree-sitter dan interpreter (Soal 3 dan 4)."],
            ["uji.py", "Menjalankan uji dan menulis hasil.txt serta hasil_local_camel.txt."],
            ["hasil.txt", "Keluaran asli: parse tree, CST, tabel status."],
            ["aturan_local_camel.dsl", "Aturan alternatif untuk Soal 5."],
            ["hasil_local_camel.txt", "Keluaran asli setelah aturan local diganti."],
        ],
        "closing": [
            "Gunakan varian ini bila studi kasus memakai jenis class, field, method, constant, local dan sintaks check ... uses ....",
            "Tabel hasil di PDF ini berasal dari hasil.txt dan hasil_local_camel.txt keluaran uji nyata.",
        ],
    })

    # ---------------- Variant 02 ----------------
    ebnf2 = (VAR / "02-kuis-keyword-duplikat" / "grammar.ebnf").read_text(encoding="utf-8").rstrip()
    configs.append({
        "folder": "02-kuis-keyword-duplikat",
        "slug": "02-kuis-keyword-duplikat",
        "title": "02. Kuis Keyword Duplikat",
        "summary": [
            "Memperluas DSL dari kuis terakhir: penamaan class, atribut, method, konstanta; larangan reserved keyword; larangan duplikat atribut per class.",
            "Bentuk DSL: check ... uses ..., forbid keyword for ..., forbid duplicate for ....",
            "Source Java: 11 identifier, 5 tidak valid. Nama return dan static ditolak karena kata kunci, deklarasi kedua harga ditolak karena duplikat.",
            "Uji tambahan contoh_tambahan.java memuat 15 identifier, 4 tidak valid: keyword return dan static, duplikat harga di class ProdukDuplikat, dan konstanta batasLulus.",
            "Pemeriksaan keyword dan duplikat tidak dapat dilakukan hanya dengan regex konvensi; keduanya butuh himpunan kata kunci dan konteks class.",
        ],
        "case_a": [
            "Setelah kuis, tim pengembang Inventori meminta tiga hal. Pertama, DSL harus memeriksa nama class, "
            "atribut, method, dan konstanta. Kedua, nama class, atribut, dan method tidak boleh memakai reserved "
            "keyword Java. Ketiga, sistem harus mendeteksi nama atribut yang dideklarasikan lebih dari satu kali "
            "dalam class yang sama.",
            "Source code contoh sengaja memuat nama yang mirip kata kunci dan atribut ganda untuk menguji ketiga "
            "kebutuhan tersebut.",
        ],
        "case_b": [
            "Aturan penamaan memakai empat konvensi standar. Konvensi snake_case tetap disediakan sebagai pilihan, "
            "walaupun tidak dipakai oleh aturan contoh."
        ],
        "mapping": [
            ["class", "PascalCase"], ["atribut", "camelCase"], ["method", "camelCase"],
            ["konstanta", "UPPER_SNAKE_CASE"],
        ],
        "extra_rules": [
            ["forbid keyword for class, atribut, method;", "Tolak nama yang termasuk reserved keyword Java pada jenis yang disebut."],
            ["forbid duplicate for atribut;", "Tolak kemunculan kedua dan berikutnya dari atribut bernama sama dalam satu class."],
        ],
        "b_notes": [
            "Pemeriksaan keyword memakai daftar kata kunci Java dan peka huruf besar-kecil. Class bukan kata kunci, sedangkan return dan static adalah kata kunci.",
            "Duplikat dihitung per (nama class, nama atribut). Atribut yang sama di class berbeda tidak dianggap duplikat.",
        ],
        "konvensi": konvensi_standar(),
        "tokens": [
            ["CHECK", r"\bcheck\b", "check", "kata perintah nama"],
            ["USES", r"\buses\b", "uses", "penghubung"],
            ["FORBID", r"\bforbid\b", "forbid", "kata perintah larangan"],
            ["KEYWORD", r"\bkeyword\b", "keyword", "jenis larangan kata kunci"],
            ["DUPLICATE", r"\bduplicate\b", "duplicate", "jenis larangan duplikat"],
            ["FOR", r"\bfor\b", "for", "penghubung daftar jenis"],
            ["JENIS", r"\b(?:class|atribut|method|konstanta)\b", "atribut", "jenis identifier"],
            ["GAYA", r"\b(?:PascalCase|camelCase|snake_case|UPPER_SNAKE_CASE)\b", "camelCase", "nama konvensi"],
            ["COMMA", ",", ",", "pemisah daftar jenis"],
            ["SEMICOLON", ";", ";", "penutup perintah"],
            ["WHITESPACE", r"\s+", "spasi/baris baru", "diabaikan lexer"],
        ],
        "token_blocks": [
            {"jenis": "bullet", "items": [
                r"Batas kata \b membuat FOR (\bfor\b) tidak cocok pada awal forbid. Lexer memilih FORBID sebagai teks terpanjang.",
                r"COMMA dan SEMICOLON adalah token tanda baca. Koma memisahkan daftar jenis pada larangan keyword.",
                "Spasi dan baris baru diabaikan lexer. Setiap perintah tetap diakhiri titik koma.",
                "Nama konvensi pada DSL adalah token GAYA; nama jenis adalah token JENIS. Keduanya kata kunci, bukan pola nama identifier.",
            ]},
        ],
        "regex_notes": [
            r"Tabel memakai ^...$ agar batas awal dan akhir terlihat. Pipeline memakai re.fullmatch sehingga seluruh nama diperiksa.",
            "PascalCase dan camelCase mengizinkan angka setelah huruf pertama serta kapital berurutan. snake_case dan UPPER_SNAKE_CASE hanya mengizinkan satu garis bawah di antara bagian.",
            "Regex konvensi tidak dapat menolak return atau static karena keduanya berbentuk camelCase yang sah. Pemeriksaan kata kunci berada di interpreter.",
            "Regex konvensi juga tidak dapat mendeteksi duplikat karena harus membandingkan dua deklarasi dalam satu class. Informasi itu diperoleh dari Tree-sitter (nama class) lalu dihitung di interpreter.",
        ],
        "token_setelah_konvensi": [
            {"jenis": "sub", "text": "Kata kunci Java dan duplikat bukan urusan regex konvensi"},
            {"jenis": "paragraf", "text":
                "Reserved keyword diperiksa dengan himpunan KATA_KUNCI di pipeline.py. Duplikat diperiksa dengan kunci "
                "(kelas, nama). Keduanya adalah aturan semantik, bukan bagian dari pola huruf/angka/garis bawah."},
        ],
        "ebnf": ebnf2,
        "ebnf_notes": [
            ["program = perintah , { perintah } ;", "Minimal satu perintah; setiap perintah salah satu dari aturan, larangan_keyword, atau larangan_duplikat."],
            ["perintah = aturan | larangan_keyword | larangan_duplikat ;", "Tiga bentuk perintah yang boleh ditulis pengguna."],
            ["aturan = \"check\" , jenis , \"uses\" , konvensi , \";\" ;", "Pemetaan satu jenis ke satu konvensi."],
            ["larangan_keyword = \"forbid\" , \"keyword\" , \"for\" , jenis , { \",\" , jenis } , \";\" ;", "Satu atau lebih jenis setelah for, dipisah koma."],
            ["larangan_duplikat = \"forbid\" , \"duplicate\" , \"for\" , jenis , \";\" ;", "Larangan duplikat untuk satu jenis. Pada contoh dipakai atribut."],
            ["jenis = ... ; konvensi = ...", "Daftar pilihan jenis dan nama konvensi."],
        ],
        "ebnf_extra": [
            "EBNF hanya mengatur bentuk perintah. Arti forbid keyword dan forbid duplicate ditentukan interpreter: daftar kata kunci dan penghitung kemunculan per class.",
            "Di Lark, program: perintah+ lalu perintah memilih aturan | larangan_keyword | larangan_duplikat.",
            "Kata kunci ditulis peka huruf besar-kecil. Nama konvensi harus ditulis persis seperti isi token GAYA.",
        ],
        "dsl_examples": [
            {"jenis": "paragraf", "text": "Benar: forbid keyword for class, atribut, method;"},
            {"jenis": "kode", "text": "forbid keyword for class, atribut, method;"},
            {"jenis": "bullet", "items": [
                "Diturunkan dari larangan_keyword: FORBID KEYWORD FOR JENIS COMMA JENIS COMMA JENIS SEMICOLON.",
                "class, atribut, dan method masuk himpunan jenis yang diperiksa kata kuncinya.",
            ]},
            {"jenis": "paragraf", "text": "Salah: check method camelCase;"},
            {"jenis": "bullet", "items": [
                "Setelah method, parser mengharapkan USES, tetapi token berikutnya GAYA (camelCase). Parsing gagal.",
                "forbid keyword for class method; tanpa koma juga gagal karena koma wajib di antara jenis.",
                "check class uses PascalCase; dua kali untuk class lolos parser tetapi ditolak interpreter sebagai aturan ganda.",
            ]},
        ],
        "kind_map": [
            ["class", "class_declaration, ambil field name."],
            ["atribut", "variable_declarator yang parent-nya field_declaration tanpa static+final. Nama class disimpan sebagai konteks."],
            ["konstanta", "variable_declarator yang parent-nya field_declaration dengan static+final."],
            ["method", "method_declaration, ambil field name."],
        ],
        "tree_notes": [
            "Nama class pembungkus dicatat untuk setiap atribut dan konstanta; data ini dipakai untuk memeriksa duplikat per class.",
            "Tree-sitter-java tetap menghasilkan node deklarasi untuk int return; dan void static() pada contoh ini, dengan has_error false.",
            "Pemakaian identifier di ekspresi tidak diambil karena handler hanya mengenali node deklarasi.",
            "Pipeline memakai tree-sitter-java, jadi grammar tree-sitter tidak perlu diubah untuk static final. Jika memakai tree-sitter-penamaan milik starter, tambahkan produksi konstanta seperti catatan di bawah."
        ],
        "soal3_tambahan": [
            {"jenis": "sub", "text": "Padanan grammar.js starter untuk konstanta (tidak dipakai pipeline ini)"},
            {"jenis": "kode", "text":
                "kelas: $ => seq('class', $.nama_kelas, '{',\n"
                "                repeat(choice($.atribut, $.method, $.konstanta)), '}'),\n"
                "konstanta: $ => seq('static', 'final', $.tipe, $.nama_konstanta, ';'),\n"
                "nama_konstanta: $ => $.upper_snake_case,\n"
                "upper_snake_case: $ => /[A-Z][A-Z0-9]*(_[A-Z0-9]+)*/,"},
            {"jenis": "paragraf", "text":
                "Potongan di atas hanya untuk grammar Tree-sitter sederhana milik starter. Setelah mengubahnya, jalankan "
                "tree-sitter generate. Pipeline varian ini memakai tree-sitter-java dan fungsi ekstraksi Python, sehingga "
                "tidak memerlukan langkah tersebut."},
        ],
        "pipeline_steps": [
            "Lark mem-parsing aturan.dsl menjadi tiga himpunan: kamus aturan, himpunan jenis yang dilarang memakai keyword, dan himpunan jenis yang diperiksa duplikat.",
            "Tree-sitter menelusuri contoh.java. Setiap kelas dicatat namanya; atribut dan konstanta membawa nama kelas sebagai konteks.",
            "Interpreter memeriksa tiga hal: pola konvensi, daftar kata kunci Java, dan kemunculan atribut per class.",
            "Kesalahan dikumpulkan sebagai alasan. Satu alasan saja sudah membuat status TIDAK VALID.",
            "Tabel dicetak beserta ringkasan duplikat; program mengembalikan kode keluar 1.",
        ],
        "pipeline_snippet":
            "alasan = []\n"
            "gaya = aturan.get(x[\"jenis\"])\n"
            "if gaya is not None and not re.fullmatch(POLA[gaya], x[\"nama\"]):\n"
            "    alasan.append(f\"tidak sesuai {gaya}\")\n"
            "if x[\"jenis\"] in cek_kata and x[\"nama\"] in KATA_KUNCI:\n"
            "    alasan.append(\"kata kunci Java\")\n"
            "if x[\"jenis\"] in cek_ganda:\n"
            "    kunci = (x[\"kelas\"], x[\"nama\"])\n"
            "    kemunculan[kunci] = kemunculan.get(kunci, 0) + 1\n"
            "    if kemunculan[kunci] > 1:\n"
            "        alasan.append(f\"duplikat di class {x['kelas']}\")",
        "pipeline_notes": [
            "Kata kunci Java yang dipakai adalah daftar standar 50 keyword ditambah true, false, null, dan _. Pencocokan peka huruf besar-kecil.",
            "Kemunculan pertama atribut harga masih VALID; kemunculan kedua TIDAK VALID karena duplikat di class Produk.",
            "Duplikat dicetak terpisah: Produk.harga (2x).",
            "Aturan ganda dan kesalahan sintaks DSL menghasilkan kode keluar 2.",
        ],
        "result_widths": [1.2, 2.1, 2.6, 3.2, 2.5, 5.0],
        "result_code_cols": (2, 3),
        "soal5": [
            {"jenis": "sub", "text": "Lima contoh pengujian konseptual"},
            {"jenis": "tabel", "header": ["No", "Source", "Hasil yang diharapkan"],
             "rows": [
                 ["1", "class Produk { int harga; String namaProduk; }",
                  "Semua VALID: harga dan namaProduk camelCase, Produk PascalCase."],
                 ["2", "class Class { int return; void static() { } }",
                  "Class VALID (bukan keyword); return dan static TIDAK VALID karena keyword Java."],
                 ["3", "class Produk { int harga; double harga; }",
                  "Kemunculan pertama VALID; deklarasi kedua harga TIDAK VALID karena duplikat di class Produk."],
                 ["4", "class Toko { static final int MAKS_HARGA = 10, batasLulus = 0; }",
                  "MAKS_HARGA VALID; batasLulus TIDAK VALID karena UPPER_SNAKE_CASE."],
                 ["5", "class Gudang { int jumlahItem; void hitungTotal() { } }",
                  "Semua VALID: Gudang PascalCase, jumlahItem dan hitungTotal camelCase."],
             ], "widths": [0.9, 7.3, 8.4], "code_cols": (1,)},
            {"jenis": "sub", "text": "Mengapa keyword dan duplikat tidak cukup dengan regex"},
            {"jenis": "bullet", "items": [
                "return dan static sudah berbentuk camelCase yang sah. Regex hanya melihat huruf dan angka, jadi perlu himpunan kata kunci sebagai data tambahan.",
                "Duplikat membutuhkan dua deklarasi dalam class yang sama. Regex yang menguji satu nama tidak mengetahui deklarasi lain; interpreter harus menyimpan pasangan (class, nama).",
                "Huruf besar-kecil penting: Class bukan kata kunci Java, sedangkan class adalah. Pemeriksaan teks harus persis.",
            ]},
        ],
        "files": [
            ["aturan.dsl", "Aturan penamaan, larangan keyword, dan larangan duplikat."],
            ["contoh.java", "Source Java dengan keyword, duplikat, dan konstanta."],
            ["contoh_tambahan.java", "Source uji tambahan untuk lima contoh pengujian di Soal 5."],
            ["grammar.ebnf", "Jawaban tertulis Soal 2."],
            ["grammar.lark", "Grammar Lark untuk Soal 3."],
            ["pipeline.py", "Lark + Tree-sitter + pengecekan keyword/duplikat (Soal 4)."],
            ["uji.py", "Menjalankan uji dan menulis hasil.txt dan hasil_tambahan.txt."],
            ["hasil.txt", "Keluaran asli: parse tree, CST, tabel status, ringkasan duplikat."],
            ["hasil_tambahan.txt", "Keluaran asli contoh_tambahan.java."],
        ],
        "closing": [
            "Gunakan varian ini bila soal meminta konstanta, reserved keyword, atau duplikasi atribut seperti kuis terakhir.",
            "Tabel hasil di PDF ini berasal dari hasil.txt keluaran uji nyata.",
        ],
    })

    # ---------------- Variant 03 ----------------
    ebnf3 = (VAR / "03-java-lengkap" / "grammar.ebnf").read_text(encoding="utf-8").rstrip()
    configs.append({
        "folder": "03-java-lengkap",
        "slug": "03-java-lengkap",
        "title": "03. Java Lengkap: Banyak Jenis Deklarasi",
        "summary": [
            "Memeriksa 13 jenis identifier Java: annotation, interface, enum, enum_constant, record, class, type_parameter, field, constant, constructor, method, parameter, local.",
            "Source Java: 24 identifier, 8 tidak valid. Tree-sitter-java menyediakan node yang cukup untuk semuanya; fungsi ekstraksi yang dipetakan.",
            "Empat konvensi tetap sama. Pemetaan jenis: PascalCase untuk tipe/constructor/type parameter, camelCase untuk field/method/parameter, snake_case untuk local, UPPER_SNAKE_CASE untuk constant/enum_constant.",
            "Varian ini untuk berjaga-jaga bila bagian B/C memakai deklarasi Java yang lebih beragam.",
        ],
        "case_a": [
            "Aplikasi akademik memakai bermacam deklarasi Java: annotation type, interface, enum, record, class generic, "
            "field, konstanta, constructor, method, parameter, variabel lokal, konstanta enum, dan parameter tipe. Tim "
            "ingin semua nama deklarasi itu diperiksa dengan aturan yang sama.",
        ],
        "case_b": [
            "Source Java memuat 13 jenis identifier. Empat konvensi standar dipakai; setiap jenis dipetakan ke satu konvensi "
            "seperti tabel berikut. Parameter juga mencakup komponen record."
        ],
        "mapping": [
            ["class", "PascalCase"], ["interface", "PascalCase"], ["enum", "PascalCase"],
            ["record", "PascalCase"], ["annotation", "PascalCase"],
            ["field", "camelCase"], ["method", "camelCase"], ["parameter", "camelCase"],
            ["constructor", "PascalCase"], ["local", "snake_case"],
            ["constant", "UPPER_SNAKE_CASE"], ["enum_constant", "UPPER_SNAKE_CASE"],
            ["type_parameter", "PascalCase"],
        ],
        "konvensi": konvensi_standar(),
        "tokens": token_dasar(
            r"\b(?:class|interface|enum|record|annotation|field|method|constructor|parameter|local|constant|enum_constant|type_parameter)\b",
            "enum_constant"),
        "token_notes": [
            r"JENIS memuat 13 alternatif. Batas kata \b di ujung mencegah enum cocok pada enum_constant; alternatif enum_constant yang lebih panjang yang dipakai.",
            "JENIS juga memuat class, interface, enum, record, annotation. Ini jenis identifier, bukan kata kunci Java yang muncul di source.",
            r"GAYA tetap empat nama konvensi dan dibatasi \b.",
            "Spasi diabaikan lexer; SEMICOLON wajib di akhir perintah.",
        ],
        "regex_notes": [
            r"Tabel memakai ^...$; pipeline memakai re.fullmatch sehingga penanda batas tidak ditulis ulang.",
            "Aturan B mengizinkan angka setelah huruf pertama dan kapital berurutan. Karena itu pola PascalCase dan camelCase memakai [A-Za-z0-9]* setelah huruf pertama.",
            r"Pola snake_case dan UPPER_SNAKE_CASE memakai (?:...)+ setelah setiap garis bawah; garis bawah di awal, akhir, atau dobel ditolak.",
            "Parameter tipe T adalah satu huruf kapital, jadi cocok PascalCase. Komponen record KodePos salah karena diawali huruf kapital pada POSISI camelCase.",
        ],
        "ebnf": ebnf3,
        "ebnf_notes": ebnf_notes_dasar(),
        "ebnf_extra": [
            "Lark memakai program: aturan+ dan aturan: CHECK JENIS USES GAYA;.",
            "Setiap nama jenis mengandung huruf kecil dan garis bawah (enum_constant, type_parameter). Di Lark nama itu adalah isi token JENIS, bukan nama rule.",
            "Spasi di antara token diabaikan lexer; urutan token harus mengikuti produksi aturan.",
        ],
        "dsl_examples": [
            {"jenis": "paragraf", "text": "Benar: check enum_constant uses UPPER_SNAKE_CASE;"},
            {"jenis": "kode", "text": "check enum_constant uses UPPER_SNAKE_CASE;"},
            {"jenis": "bullet", "items": [
                "JENIS memilih enum_constant dan GAYA memilih UPPER_SNAKE_CASE.",
                "Semua token habis setelah titik koma, sehingga derivasi berhasil.",
            ]},
            {"jenis": "paragraf", "text": "Salah: check enum_constant UPPER_SNAKE_CASE;"},
            {"jenis": "bullet", "items": [
                "Setelah enum_constant, parser mengharapkan USES. Token berikutnya UPPER_SNAKE_CASE (GAYA), jadi parsing gagal.",
                "Menulis check enum.constant uses PascalCase; gagal karena titik bukan bagian token JENIS.",
            ]},
        ],
        "kind_map": [
            ["class", "class_declaration, field name."],
            ["interface", "interface_declaration, field name."],
            ["enum", "enum_declaration, field name."],
            ["record", "record_declaration, field name."],
            ["annotation", "annotation_type_declaration, field name."],
            ["field", "variable_declarator yang parent-nya field_declaration tanpa static+final."],
            ["constant", "variable_declarator yang parent-nya field_declaration dengan static+final."],
            ["method", "method_declaration, field name."],
            ["constructor", "constructor_declaration, field name."],
            ["parameter", "formal_parameter, field name. Komponen record memakai node ini."],
            ["local", "variable_declarator yang parent-nya local_variable_declaration."],
            ["enum_constant", "enum_constant, field name."],
            ["type_parameter", "type_parameter, ambil child type_identifier pertama."],
        ],
        "tree_notes": [
            "Komponen record seperti String kota di node record_declaration adalah formal_parameter, jadi masuk jenis parameter.",
            "Konstruktor adalah constructor_declaration; namanya dicek sebagai PascalCase. Method biasa method_declaration.",
            "Deklarasi @interface memakai annotation_type_declaration. Pemakaian anotasi seperti @Override tidak termasuk deklarasi dan tidak diambil.",
            "Field static final masuk constant. Beberapa declarator dalam satu field_declaration menghasilkan beberapa baris; semuanya mewarisi status constant.",
            "Package tidak dimasukkan ke 13 jenis. Pipeline mengabaikan package_declaration.",
        ],
        "pipeline_steps": [
            "Lark mem-parsing aturan.dsl menjadi kamus jenis -> konvensi. Semua 13 jenis punya aturan pada contoh.",
            "Tree-sitter mem-parsing contoh.java. ekstrak() memetakan node deklarasi ke 13 jenis dan mencatat nomor baris.",
            "Untuk variable_declarator, pipeline melihat parent dan modifier untuk membedakan field, constant, dan local.",
            "Setiap nama diuji dengan re.fullmatch(POLA[gaya], nama). Hasilnya tabel 24 baris.",
            "Karena ada 8 nama tidak valid, kode keluar 1.",
        ],
        "pipeline_snippet":
            "if node.type in JENIS_SIMPUL:\n"
            "    tambah(hasil, JENIS_SIMPUL[node.type],\n"
            "           node.child_by_field_name(\"name\"))\n"
            "elif node.type == \"enum_constant\":\n"
            "    tambah(hasil, \"enum_constant\", node.child_by_field_name(\"name\"))\n"
            "elif node.type == \"type_parameter\":\n"
            "    nama = next((c for c in node.named_children\n"
            "                 if c.type == \"type_identifier\"), None)\n"
            "    tambah(hasil, \"type_parameter\", nama)",
        "pipeline_notes": [
            "Total 24 identifier: 5 jenis tipe (annotation, interface, enum, record, class), 3 enum constant, 1 type parameter, 2 constant, 2 field, 1 constructor, 5 parameter (termasuk 2 komponen record), 3 method, dan 2 local. Semua baris ada di tabel hasil.",
            "Semua parameter method dan constructor ikut, bukan hanya nama method. Record component juga parameter.",
            "Satu nama method di interface (void cetak();) tetap method_declaration walau tanpa body.",
            "Kesalahan yang dilaporkan adalah kesalahan nama, bukan kesalahan sintaks Java.",
        ],
        "result_widths": [1.2, 2.8, 3.4, 4.4, 3.2],
        "soal5": [
            {"jenis": "sub", "text": "Perbaikan delapan nama yang tidak valid"},
            {"jenis": "tabel", "header": ["Nama awal", "Usulan", "Jenis"],
             "rows": [
                 ["selesai", "SELESAI", "enum_constant"],
                 ["KodePos", "kodePos", "parameter"],
                 ["batasItem", "BATAS_ITEM", "constant"],
                 ["jumlah_item", "jumlahItem", "field"],
                 ["NamaPembeli", "namaPembeli", "parameter"],
                 ["JumlahBaru", "jumlahBaru", "parameter"],
                 ["totalItem", "total_item", "local"],
                 ["Cetak", "cetak", "method"],
             ], "widths": [3.2, 3.4, 5.0], "code_cols": (0, 1)},
            {"jenis": "paragraf", "text":
                "Jika seluruh nama diganti seperti tabel, tidak ada lagi nama yang melanggar aturan B. Kunci pemeriksaan "
                "tetap per nama dan per jenis, bukan jumlah deklarasi."},
            {"jenis": "sub", "text": "Catatan tentang parameter dan record"},
            {"jenis": "bullet", "items": [
                "Record Alamat(String kota, String KodePos) memiliki dua komponen. Tree-sitter menyimpan keduanya sebagai formal_parameter; pipeline memasukkannya sebagai parameter.",
                "Constructor Pesanan(String NamaPembeli) memiliki parameter NamaPembeli; namanya camelCase, sehingga NamaPembeli tidak valid.",
                "Medan method tetap method, walaupun deklarasinya berada di dalam interface.",
            ]},
        ],
        "files": [
            ["aturan.dsl", "13 aturan jenis -> konvensi."],
            ["contoh.java", "Source Java dengan banyak jenis deklarasi."],
            ["grammar.ebnf", "Jawaban tertulis Soal 2."],
            ["grammar.lark", "Grammar Lark untuk 13 jenis."],
            ["pipeline.py", "Ekstraksi Tree-sitter untuk 13 jenis dan interpreter."],
            ["uji.py", "Menjalankan uji dan menulis hasil.txt."],
            ["hasil.txt", "Keluaran asli: parse tree, CST, tabel 24 identifier."],
        ],
        "closing": [
            "Gunakan varian ini bila source Java memasukkan interface, enum, record, constructor, parameter, atau type parameter.",
            "Tabel hasil di PDF ini berasal dari hasil.txt keluaran uji nyata.",
        ],
    })

    # ---------------- Variant 04 ----------------
    ebnf4 = (VAR / "04-sintaks-alternatif" / "grammar.ebnf").read_text(encoding="utf-8").rstrip()
    configs.append({
        "folder": "04-sintaks-alternatif",
        "slug": "04-sintaks-alternatif",
        "title": "04. Sintaks Alternatif: periksa ... pakai ...",
        "summary": [
            "Logika sama dengan varian 01, tetapi sintaks DSL memakai periksa <jenis> pakai <konvensi>;.",
            "Nama jenis memakai bahasa Indonesia: class, atribut, method, konstanta, lokal. Nama konvensi tetap empat nama standar.",
            "Source Java perpustakaan: 10 identifier, 5 tidak valid.",
            "Varian ini melatih Soal 1 dan 2 saat token DSL berubah: token, regex, EBNF, grammar, dan pembaca aturan harus ikut berubah.",
        ],
        "case_a": [
            "Tim perpustakaan kampus menulis aturan penamaan dengan bahasa Indonesia. Satu baris berisi perintah "
            "periksa, jenis deklarasi, pakai, nama konvensi, dan titik koma. Jenis yang dipakai: class, atribut, "
            "method, konstanta, lokal.",
        ],
        "case_b": [
            "Aturan penamaan memakai empat konvensi standar. Atribut adalah field Java; konstanta adalah field "
            "dengan static dan final; lokal adalah variabel di dalam method."
        ],
        "mapping": [
            ["class", "PascalCase"], ["atribut", "camelCase"], ["method", "camelCase"],
            ["konstanta", "UPPER_SNAKE_CASE"], ["lokal", "snake_case"],
        ],
        "konvensi": konvensi_standar(),
        "tokens": [
            ["PERIKSA", r"\bperiksa\b", "periksa", "kata perintah"],
            ["PAKAI", r"\bpakai\b", "pakai", "penghubung"],
            ["JENIS", r"\b(?:class|atribut|method|konstanta|lokal)\b", "atribut", "jenis identifier"],
            ["GAYA", r"\b(?:PascalCase|camelCase|snake_case|UPPER_SNAKE_CASE)\b", "camelCase", "nama konvensi"],
            ["SEMICOLON", ";", ";", "penutup perintah"],
            ["WHITESPACE", r"\s+", "spasi/baris baru", "diabaikan lexer"],
        ],
        "token_notes": [
            r"Batas kata \b mencegah periksaclass dianggap PERIKSA lalu JENIS. JENIS dan GAYA juga diberi \b di ujung.",
            "Kata perintah dan penghubung berubah dibanding varian 01: periksa dan pakai, bukan check dan uses.",
            "Spasi, tab, dan baris baru diabaikan lexer; tidak menjadi token di parse tree.",
            "SEMICOLON adalah literal ;. Nama konvensi pada GAYA tetap nama resmi berbahasa Inggris.",
        ],
        "regex_notes": [
            r"Tabel memakai ^...$ agar batas awal dan akhir terlihat. Pipeline memakai re.fullmatch sehingga seluruh nama diperiksa.",
            "Aturan B mengizinkan angka setelah huruf pertama dan kapital berurutan, sesuai pola standar.",
            r"snake_case dan UPPER_SNAKE_CASE hanya mengizinkan satu garis bawah di antara bagian; garis bawah di awal, akhir, atau dobel ditolak.",
            "Token DSL berubah, tetapi regex validasi nama identifier tidak berubah karena konvensi penamaannya tetap sama.",
        ],
        "ebnf": ebnf4,
        "ebnf_notes": [
            ["program = perintah , { perintah } ;", "Minimal satu perintah. Di Lark ditulis program: perintah+."],
            ["perintah = \"periksa\" , jenis , \"pakai\" , konvensi , \";\" ;", "Urutan tetap: periksa, jenis, pakai, konvensi, titik koma."],
            ["jenis = \"class\" | \"atribut\" | \"method\" | \"konstanta\" | \"lokal\" ;", "Lima jenis berbahasa Indonesia."],
            ["konvensi = \"PascalCase\" | \"camelCase\" | \"snake_case\" | \"UPPER_SNAKE_CASE\" ;", "Empat nama konvensi, peka huruf besar-kecil."],
        ],
        "ebnf_extra": [
            "Di Lark, setiap perintah menjadi node perintah dengan token PERIKSA, JENIS, PAKAI, GAYA. baca_aturan() mencari token berdasarkan tipenya.",
            "Spasi di antara token diabaikan lexer. EBNF tidak menuliskannya.",
            "Karena jenis dan konvensi adalah token kata kunci, salah tulis jenis atau konvensi menjadi kesalahan sintaks, bukan kesalahan nama identifier.",
        ],
        "dsl_examples": [
            {"jenis": "paragraf", "text": "Benar: periksa method pakai camelCase;"},
            {"jenis": "kode", "text": "periksa method pakai camelCase;"},
            {"jenis": "bullet", "items": [
                "Diturunkan dari perintah -> PERIKSA JENIS PAKAI GAYA SEMICOLON.",
                "JENIS memilih method, GAYA memilih camelCase. Parser selesai di titik koma.",
            ]},
            {"jenis": "paragraf", "text": "Salah: periksa method camelCase;"},
            {"jenis": "bullet", "items": [
                "Setelah method, parser mengharapkan PAKAI. Token berikutnya camelCase (GAYA), sehingga parsing gagal.",
                "periksa atribut pakai snake_case (tanpa titik koma) juga gagal karena ; belum muncul.",
            ]},
        ],
        "kind_map": [
            ["class", "class_declaration, ambil field name."],
            ["atribut", "variable_declarator yang parent-nya field_declaration tanpa static+final."],
            ["konstanta", "variable_declarator yang parent-nya field_declaration dengan static+final."],
            ["method", "method_declaration, ambil field name."],
            ["lokal", "variable_declarator yang parent-nya local_variable_declaration."],
        ],
        "tree_notes": [
            "Nama jenis di daftar hasil memakai istilah DSL: atribut, konstanta, lokal. Pemetaannya dilakukan di ekstrak().",
            "Pemakaian ulang identifier di assignment tidak diambil; hanya deklarasi.",
            "Nomor baris diambil dari start_point nama + 1.",
            "Tree-sitter-java tidak perlu diubah karena grammar Java resmi sudah mengenali semua node yang dipakai.",
        ],
        "pipeline_steps": [
            "Lark mem-parsing aturan.dsl dengan grammar perintah. Hasilnya kamus jenis -> konvensi.",
            "Tree-sitter mem-parsing contoh.java. ekstrak() menghasilkan (baris, jenis, nama) dengan jenis berbahasa Indonesia.",
            "Interpreter mencari gaya berdasarkan jenis, lalu memeriksa re.fullmatch(POLA[gaya], nama).",
            "Tabel menampilkan 10 identifier; 5 valid dan 5 tidak valid. Kode keluar 1.",
        ],
        "pipeline_snippet":
            "def baca_aturan(pohon):\n"
            "    aturan = {}\n"
            "    for node in pohon.children:\n"
            "        jenis = next(str(t) for t in node.children\n"
            "                     if isinstance(t, Token) and t.type == \"JENIS\")\n"
            "        gaya = next(str(t) for t in node.children\n"
            "                    if isinstance(t, Token) and t.type == \"GAYA\")\n"
            "        aturan[jenis] = gaya\n"
            "    return aturan",
        "pipeline_notes": [
            "Hanya token, grammar, nama jenis, dan pembaca aturan yang berubah dibanding varian 01; logika regex tidak berubah.",
            "Bentuk penulisan perintah tetap satu jenis per baris. Aturan ganda ditolak.",
            "Kode keluar 0 berarti semua nama valid, 1 ada yang tidak valid, 2 aturan atau sumber ERROR.",
        ],
        "result_widths": [1.2, 2.4, 3.8, 4.4, 3.2],
        "soal5": [
            {"jenis": "sub", "text": "Perbaikan lima nama yang gagal"},
            {"jenis": "tabel", "header": ["Nama awal", "Usulan", "Alasan"],
             "rows": [
                 ["pinjamHarian", "PINJAM_HARIAN", "konstanta wajib UPPER_SNAKE_CASE"],
                 ["JudulBuku", "judulBuku", "atribut wajib camelCase"],
                 ["jumlahHalaman", "jumlah_halaman", "lokal wajib snake_case"],
                 ["HapusBuku", "hapusBuku", "method wajib camelCase"],
                 ["katalog_buku", "KatalogBuku", "class wajib PascalCase"],
             ], "widths": [3.2, 3.4, 8.0], "code_cols": (0, 1)},
            {"jenis": "sub", "text": "Jika diminta memakai sintaks check ... uses ..."},
            {"jenis": "bullet", "items": [
                "Di grammar.lark, ganti terminal PERIKSA menjadi CHECK (\\bcheck\\b), PAKAI menjadi USES (\\buses\\b), dan ubah rule perintah menjadi aturan: CHECK JENIS USES GAYA \";\".",
                "Di grammar.ebnf, ganti \"periksa\" dan \"pakai\" menjadi \"check\" dan \"uses\".",
                "Jika jenis juga diminta berbahasa Inggris, ubah regex JENIS dan label di ekstrak() menjadi class/field/method/constant/local.",
                "Interpreter tidak perlu berubah selama token JENIS dan GAYA tetap dipakai untuk membaca nama jenis dan konvensi.",
            ]},
        ],
        "files": [
            ["aturan.dsl", "Aturan dengan sintaks periksa ... pakai ...."],
            ["contoh.java", "Source Java perpustakaan."],
            ["grammar.ebnf", "Jawaban tertulis Soal 2 versi periksa/pakai."],
            ["grammar.lark", "Grammar Lark Soal 3 versi periksa/pakai."],
            ["pipeline.py", "Ekstraksi Tree-sitter dan interpreter dengan jenis Indonesia."],
            ["uji.py", "Menjalankan uji dan menulis hasil.txt."],
            ["hasil.txt", "Keluaran asli: parse tree, CST, tabel."],
        ],
        "closing": [
            "Gunakan varian ini untuk latihan mengubah token dan EBNF ketika studi kasus meminta sintaks DSL lain.",
            "Tabel hasil di PDF ini berasal dari hasil.txt keluaran uji nyata.",
        ],
    })

    # ---------------- Variant 05 ----------------
    ebnf5 = (VAR / "05-konvensi-ketat" / "grammar.ebnf").read_text(encoding="utf-8").rstrip()
    configs.append({
        "folder": "05-konvensi-ketat",
        "slug": "05-konvensi-ketat",
        "title": "05. Konvensi Ketat: Tanpa Angka, Tanpa Kapital Berurutan",
        "summary": [
            "Empat konvensi tetap bernama PascalCase, camelCase, snake_case, UPPER_SNAKE_CASE, tetapi definisinya lebih ketat: tanpa angka, tanpa kapital berurutan.",
            "Source Java: 12 identifier, 7 tidak valid. Dua nama yang tampak wajar (kodeBarang2, RekapNILAI) ditolak.",
            "Bentuk DSL dan jenisnya sama dengan varian 01 (check ... uses ...; class, field, method, constant, local).",
            "Varian ini melatih Soal 1 dan 2 saat aturan B mengubah isi regex, bukan mengubah bentuk syntax grammar.",
        ],
        "case_a": [
            "Tim gudang memakai DSL check ... uses .... Mereka menetapkan aturan penamaan yang lebih ketat: setiap kata "
            "pada PascalCase/camelCase diawali kapital lalu diikuti huruf kecil, tanpa angka, dan tanpa dua huruf "
            "kapital berurutan. Gaya garis bawah hanya memakai huruf, tanpa angka.",
        ],
        "case_b": [
            "Definisi konvensi pada varian ini berbeda dari varian standar. Perhatikan perbedaan regex untuk PascalCase "
            "dan camelCase serta larangan angka pada semua gaya."
        ],
        "mapping": [
            ["class", "PascalCase"], ["field", "camelCase"], ["method", "camelCase"],
            ["constant", "UPPER_SNAKE_CASE"], ["local", "snake_case"],
        ],
        "konvensi": konvensi_ketat(),
        "tokens": token_dasar(r"\b(?:class|field|method|constant|local)\b", "method"),
        "token_notes": [
            r"Token DSL sama dengan varian 01. Batas kata \b mencegah checkclass terbaca sebagai CHECK dan JENIS.",
            "Perubahan aturan B hanya menyentuh regex validasi nama; token, grammar, dan EBNF tidak berubah.",
            "Spasi diabaikan lexer; SEMICOLON wajib ada.",
        ],
        "regex_notes": [
            r"Tabel memakai ^...$; pipeline memakai re.fullmatch.",
            r"PascalCase dan camelCase memakai (?:[A-Z][a-z]+)*, bukan [A-Za-z0-9]*. Karena itu angka dan dua kapital berurutan ditolak.",
            r"snake_case dan UPPER_SNAKE_CASE hanya memakai huruf, tanpa angka: [a-z]+ dan [A-Z]+.",
            "Perbandingan dengan pola longgar: kodeBarang2 dan RekapNILAI akan VALID jika angka dan kapital berurutan diperbolehkan; pada aturan ketat keduanya TIDAK VALID.",
        ],
        "ebnf": ebnf5,
        "ebnf_notes": ebnf_notes_dasar(),
        "ebnf_extra": [
            "EBNF tidak berubah dibanding varian 01 karena bentuk perintah sama; yang berubah hanya isi aturan B dan regex interpreter.",
            "program: aturan+ di Lark, setiap aturan wajib CHECK JENIS USES GAYA.",
            "Grammar tidak mengatur pola nama identifier. Pola nama diperiksa terpisah lewat regex; ini alasan EBNF tetap sama.",
        ],
        "dsl_examples": [
            {"jenis": "paragraf", "text": "Benar: check field uses camelCase;"},
            {"jenis": "kode", "text": "check field uses camelCase;"},
            {"jenis": "bullet", "items": [
                "Diturunkan dari program -> aturan -> CHECK JENIS USES GAYA SEMICOLON.",
                "JENIS adalah field dan GAYA adalah camelCase. Bentuk sintaksnya sama dengan varian 01.",
            ]},
            {"jenis": "paragraf", "text": "Salah: check field camelCase;"},
            {"jenis": "bullet", "items": [
                "Setelah field, parser mengharapkan USES, bukan GAYA. Parsing gagal di token camelCase.",
                "Aturan yang sah secara sintaks tetap bisa menolak nama seperti RekapNILAI; itu pemeriksaan semantik di interpreter, bukan kesalahan grammar.",
            ]},
        ],
        "kind_map": [
            ["class", "class_declaration, ambil field name."],
            ["field", "variable_declarator yang parent-nya field_declaration tanpa static+final."],
            ["constant", "variable_declarator yang parent-nya field_declaration dengan static+final."],
            ["method", "method_declaration, ambil field name."],
            ["local", "variable_declarator yang parent-nya local_variable_declaration."],
        ],
        "tree_notes": [
            "Tree-sitter tidak berubah; aturan ketat hanya memengaruhi regex interpreter. Semua node tetap diambil.",
            "Deklarator ganda di baris field dan local tetap menjadi dua baris pada tabel.",
            "Nomor baris diambil dari start_point nama + 1. Pemakaian ulang identifier di ekspresi tidak diambil.",
            "Pipeline memakai tree-sitter-java; tidak ada grammar.js yang perlu diubah.",
        ],
        "pipeline_steps": [
            "Lark mem-parsing aturan.dsl menjadi map jenis -> konvensi seperti varian 01.",
            "Tree-sitter mem-parsing contoh.java dan ekstrak() mengumpulkan 12 identifier.",
            "Setiap nama dicocokkan dengan POLA versi ketat dari varian ini, lalu hasilnya ditulis dalam tabel.",
            "Tujuh nama tidak valid; kode keluar 1.",
        ],
        "pipeline_snippet":
            "POLA = {\n"
            "    \"PascalCase\": r\"[A-Z][a-z]+(?:[A-Z][a-z]+)*\",\n"
            "    \"camelCase\": r\"[a-z]+(?:[A-Z][a-z]+)*\",\n"
            "    \"snake_case\": r\"[a-z]+(?:_[a-z]+)*\",\n"
            "    \"UPPER_SNAKE_CASE\": r\"[A-Z]+(?:_[A-Z]+)*\",\n"
            "}",
        "pipeline_notes": [
            "Perbedaan dari varian 01 hanya isi POLA di pipeline.py. Struktur Lark, ekstraksi Tree-sitter, dan pembaca aturan sama.",
            "Nama seperti RekapNILAI atau kodeBarang2 tidak valid di sini, walaupun valid di aturan longgar.",
            "Kode keluar 0/1/2 tetap: valid semua, ada pelanggaran, atau ERROR.",
        ],
        "result_widths": [1.2, 2.2, 3.6, 4.4, 3.2],
        "soal5": [
            {"jenis": "sub", "text": "Perbaikan tujuh nama yang tidak valid"},
            {"jenis": "tabel", "header": ["Nama awal", "Usulan", "Alasan"],
             "rows": [
                 ["stok_minimum", "STOK_MINIMUM", "constant wajib UPPER_SNAKE_CASE"],
                 ["Namabarang", "namaBarang", "field wajib camelCase"],
                 ["kodeBarang2", "kodeBarang", "angka dilarang pada konvensi ketat"],
                 ["jumlahItem", "jumlah_item", "local wajib snake_case"],
                 ["CekGudang2", "cekGudang", "method wajib camelCase tanpa angka"],
                 ["RekapNILAI", "RekapNilai", "PascalCase ketat tanpa kapital berurutan"],
                 ["gudang_barang", "GudangBarang", "class wajib PascalCase"],
             ], "widths": [3.2, 3.4, 8.0], "code_cols": (0, 1)},
            {"jenis": "paragraf", "text":
                "Dua nama berubah status jika aturan B memakai pola longgar varian 01: kodeBarang2 dan RekapNILAI menjadi "
                "VALID. Nama lain tetap tidak valid. Artinya, perubahan kecil pada definisi B dapat mengubah hasil tanpa "
                "mengubah grammar."},
            {"jenis": "bullet", "items": [
                "Pengujian harus memakai nama batas: angka, dua kapital berurutan, garis bawah ganda, dan nama satu kata.",
                "Jangan hanya menguji nama valid yang mudah. Nama seperti RekapNILAI atau kodeBarang2 membedakan pola ketat dan longgar.",
            ]},
        ],
        "files": [
            ["aturan.dsl", "Aturan jenis -> konvensi."],
            ["contoh.java", "Source Java untuk menguji batas konvensi ketat."],
            ["grammar.ebnf", "Jawaban tertulis Soal 2 (bentuk sama dengan varian 01)."],
            ["grammar.lark", "Grammar Lark Soal 3."],
            ["pipeline.py", "Interpreter dengan POLA konvensi ketat."],
            ["uji.py", "Menjalankan uji dan menulis hasil.txt."],
            ["hasil.txt", "Keluaran asli: parse tree, CST, tabel 12 identifier."],
        ],
        "closing": [
            "Gunakan varian ini untuk berlatih regex yang lebih ketat, misalnya ketika B melarang angka atau dua huruf kapital berurutan.",
            "Tabel hasil di PDF ini berasal dari hasil.txt keluaran uji nyata.",
        ],
    })

    # ---------------- Variant 06 ----------------
    ebnf6 = (VAR / "06-uji-dan-error" / "grammar.ebnf").read_text(encoding="utf-8").rstrip()
    configs.append({
        "folder": "06-uji-dan-error",
        "slug": "06-uji-dan-error",
        "title": "06. Uji dan Error: Komentar, Aturan Kurang, Aturan Ganda",
        "summary": [
            "Melatih Soal 5 dan ketahanan pipeline: komentar //, jenis tanpa aturan (DILEWATI), aturan ganda (ERROR), aturan rusak (ERROR), dan source Java rusak (ERROR).",
            "Source Java: 10 identifier, 4 tidak valid, 2 dilewati karena aturan local dihilangkan.",
            "Aturan ganda dan kesalahan sintaks DSL menghasilkan kode keluar 2; semua nama valid menghasilkan 0; ada pelanggaran menghasilkan 1.",
            "Komentar DSL menambah token KOMENTAR tetapi tidak mengubah parse tree karena diabaikan lexer.",
        ],
        "case_a": [
            "Tim QA menguji pipeline sebelum dipakai. Mereka ingin aturan.dsl boleh memuat komentar //, aturan ganda untuk "
            "jenis yang sama harus ditolak, dan jenis yang tidak punya aturan dilewati tanpa dianggap pelanggaran. "
            "Kesalahan sintaks DSL atau source Java harus menghasilkan ERROR."
        ],
        "case_b": [
            "Konvensi standar dipakai. Berkas aturan contoh sengaja tidak memuat aturan local untuk menunjukkan hasil "
            "DILEWATI."
        ],
        "mapping": [
            ["class", "PascalCase"], ["field", "camelCase"], ["method", "camelCase"],
            ["constant", "UPPER_SNAKE_CASE"],
            ["local", "sengaja tidak diatur pada aturan.dsl contoh"],
        ],
        "konvensi": konvensi_standar(),
        "tokens": [
            ["CHECK", r"\bcheck\b", "check", "kata perintah"],
            ["USES", r"\buses\b", "uses", "penghubung"],
            ["JENIS", r"\b(?:class|field|method|constant|local)\b", "method", "jenis identifier"],
            ["GAYA", r"\b(?:PascalCase|camelCase|snake_case|UPPER_SNAKE_CASE)\b", "camelCase", "nama konvensi"],
            ["SEMICOLON", ";", ";", "penutup perintah"],
            ["KOMENTAR", r"//[^\n]*", "// local sengaja tidak diatur", "diabaikan lexer"],
            ["WHITESPACE", r"\s+", "spasi/baris baru", "diabaikan lexer"],
        ],
        "token_notes": [
            r"KOMENTAR dikenali mulai // sampai akhir baris lalu diabaikan dengan %ignore KOMENTAR. Komentar tidak muncul di parse tree.",
            r"Batas kata \b mencegah checkclass terbaca sebagai CHECK lalu JENIS.",
            "Spasi diabaikan. Baris komentar boleh berada di mana saja di antara perintah.",
            "Aturan yang tidak valid tetap gagal di parser; komentar tidak membuat aturan menjadi sah.",
        ],
        "regex_notes": [
            r"Tabel memakai ^...$; pipeline memakai re.fullmatch.",
            "Aturan B mengizinkan angka setelah huruf pertama dan kapital berurutan; pola standar dipakai.",
            "Local tidak punya aturan pada contoh, jadi pola konvensinya tidak dipakai untuk varian ini; hasilnya DILEWATI.",
            "Kesalahan sintaks source Java dideteksi dari root.has_error milik Tree-sitter, bukan dari regex.",
        ],
        "ebnf": ebnf6,
        "ebnf_notes": ebnf_notes_dasar(),
        "ebnf_extra": [
            "Komentar // diabaikan lexer, sehingga tidak ditulis di produksi EBNF utama. Catatan komentar ditulis terpisah di grammar.ebnf.",
            "program: aturan+ di Lark; aturan: CHECK JENIS USES GAYA \";\".",
            "Kesalahan aturan ganda tidak bisa dicegah oleh EBNF karena struktur tiap baris sah; interpreter memeriksa duplikasi jenis.",
        ],
        "dsl_examples": [
            {"jenis": "paragraf", "text": "Benar: check constant uses UPPER_SNAKE_CASE; // konstanta"},
            {"jenis": "kode", "text": "check constant uses UPPER_SNAKE_CASE; // konstanta"},
            {"jenis": "bullet", "items": [
                "Bagian sebelum // adalah aturan sah: CHECK JENIS USES GAYA SEMICOLON.",
                "Bagian // konstanta dikenali KOMENTAR lalu diabaikan, jadi parse tree hanya berisi aturan.",
            ]},
            {"jenis": "paragraf", "text": "Salah: check class uses PascalCase (tanpa titik koma)"},
            {"jenis": "bullet", "items": [
                "Parser menunggu SEMICOLON tetapi mencapai akhir berkas, sehingga UnexpectedInput dan program mengembalikan 2.",
                "check class uses PascalCase; dua kali tetap sah secara sintaks, tetapi baca_aturan melempar ValueError aturan ganda; program mengembalikan 2.",
            ]},
        ],
        "kind_map": [
            ["class", "class_declaration, ambil field name."],
            ["field", "variable_declarator yang parent-nya field_declaration tanpa static+final."],
            ["constant", "variable_declarator yang parent-nya field_declaration dengan static+final."],
            ["method", "method_declaration, ambil field name."],
            ["local", "variable_declarator yang parent-nya local_variable_declaration."],
        ],
        "tree_notes": [
            "Pipeline memakai tree-sitter-java. contoh.java adalah Java yang sah, jadi CST lengkap dan has_error false.",
            "contoh_rusak.java sengaja rusak; root.has_error true dan program mengembalikan 2 tanpa mencetak tabel.",
            "Pemakaian ulang identifier tidak diambil; hanya deklarasi.",
        ],
        "pipeline_steps": [
            "Lark mem-parsing aturan.dsl. Komentar diabaikan; aturan menghasilkan kamus jenis -> konvensi. Aturan ganda melempar error.",
            "Tree-sitter mem-parsing contoh.java. Jika root.has_error, program berhenti dengan ERROR.",
            "Untuk setiap identifier, cari konvensi. Tidak ada aturan berarti DILEWATI; ada aturan dan re.fullmatch cocok berarti VALID; selain itu TIDAK VALID.",
            "Program mencetak ringkasan dan mengembalikan 1 karena ada pelanggaran.",
        ],
        "pipeline_snippet":
            "if len(sys.argv) != 3:\n"
            "    print(\"Pemakaian: python pipeline.py aturan.dsl contoh.java\")\n"
            "    return 2\n"
            "# ...\n"
            "if root.has_error:\n"
            "    print(f\"ERROR: {jalur_java.name} tidak dapat diurai Tree-sitter\")\n"
            "    return 2\n"
            "# ...\n"
            "if gaya is None:\n"
            "    label, status = \"-\", \"DILEWATI\"\n"
            "else:\n"
            "    label = gaya\n"
            "    status = \"VALID\" if re.fullmatch(POLA[gaya], nama) else \"TIDAK VALID\"",
        "pipeline_notes": [
            "Aturan yang tidak ada untuk suatu jenis bukan error; status DILEWATI ditampilkan dan tidak dihitung sebagai pelanggaran.",
            "Aturan ganda dan sintaks DSL rusak adalah ERROR (kode keluar 2). Source Java rusak juga ERROR.",
            "Tabel memuat 10 identifier: 4 VALID, 4 TIDAK VALID, 2 DILEWATI.",
        ],
        "result_widths": [1.2, 2.2, 3.8, 4.4, 3.2],
        "soal5": [
            {"jenis": "sub", "text": "Matriks pengujian"},
            {"jenis": "tabel", "header": ["Kasus", "Kode keluar", "Keterangan"],
             "rows": [
                 ["aturan.dsl + contoh.java", "1", "4 tidak valid, 2 dilewati (local tanpa aturan)."],
                 ["aturan_duplikat.dsl + contoh.java", "2", "Pesan: aturan ganda untuk class."],
                 ["aturan_rusak.dsl + contoh.java", "2", "Pesan: ERROR aturan DSL baris ..."],
                 ["aturan.dsl + contoh_rusak.java", "2", "Pesan: tidak dapat diurai Tree-sitter."],
                 ["tidak_ada.dsl + contoh.java", "2", "Pesan: berkas aturan tidak ditemukan."],
             ], "widths": [6.2, 2.2, 8.2]},
            {"jenis": "sub", "text": "Penjelasan kode keluar"},
            {"jenis": "bullet", "items": [
                "0: semua nama valid (atau tidak ada pelanggaran).",
                "1: ada nama yang tidak valid; DILEWATI tidak dihitung pelanggaran.",
                "2: aturan DSL tidak dapat dipakai, aturan ganda, atau source tidak dapat diurai.",
                "Membandingkan jumlah pelanggaran saja tidak cukup: perubahan aturan dapat menukar nama yang gagal tanpa mengubah jumlahnya; status per nama harus dibandingkan.",
                "Komentar DSL harus diuji terpisah dari aturan ganda. Komentar yang diabaikan tidak mengubah parse tree, sedangkan aturan ganda harus ditolak secara semantik setelah parsing.",
            ]},
        ],
        "files": [
            ["aturan.dsl", "Aturan contoh dengan komentar dan tanpa aturan local."],
            ["contoh.java", "Source Java yang sah."],
            ["contoh_rusak.java", "Source Java rusak untuk uji ERROR."],
            ["aturan_duplikat.dsl", "Aturan class ganda."],
            ["aturan_rusak.dsl", "Aturan tanpa titik koma."],
            ["grammar.ebnf", "Jawaban tertulis Soal 2."],
            ["grammar.lark", "Grammar Lark dengan KOMENTAR."],
            ["pipeline.py", "Pipeline dengan penanganan kode keluar 0/1/2."],
            ["uji.py", "Menjalankan semua kasus uji dan menulis hasil.txt serta hasil_uji.txt."],
            ["hasil.txt", "Keluaran asli kasus utama."],
            ["hasil_uji.txt", "Ringkasan hasil kasus ERROR."],
        ],
        "closing": [
            "Gunakan varian ini jika Soal 5 meminta pengujian, penanganan error, atau aturan yang tidak lengkap.",
            "Semua keluaran di PDF ini berasal dari hasil.txt dan hasil_uji.txt keluaran uji nyata.",
        ],
    })

    # ---------------- Variant 07 ----------------
    ebnf7 = (VAR / "07-lingkup-deklarasi" / "grammar.ebnf").read_text(encoding="utf-8").rstrip()
    configs.append({
        "folder": "07-lingkup-deklarasi",
        "slug": "07-lingkup-deklarasi",
        "title": "07. Lingkup dan Deklarasi Tersembunyi",
        "summary": [
            "Memeriksa sembilan jenis identifier Java, termasuk deklarasi yang tersembunyi di dalam interface, enum, perulangan, try-with-resources, catch, lambda, dan class bersarang.",
            "Bentuk DSL: check ... uses ..., forbid duplicate for field ....",
            "Source Java: 32 identifier, 5 tidak valid. Duplikat field dihitung per lingkup, bukan per nama class sederhana.",
            "Uji tambahan contoh_duplikat.java: 11 identifier, 1 tidak valid. Class Detail bernama sama di tiga lingkup; hanya duplikat di lingkup yang sama yang ditolak.",
            "Deklarasi seperti MAKS_DOSIS, namaPasien, e, teks, a, b, dan data tidak muncul sebagai field_declaration atau local_variable_declaration biasa, sehingga ekstraksi harus mengenali node Tree-sitter yang tepat.",
        ],
        "case_a": [
            "Tim pengembang aplikasi klinik ingin memeriksa seluruh nama deklarasi Java, termasuk yang berada di dalam interface, enum, perulangan, try-with-resources, catch, lambda, dan class bersarang. Aturan disimpan di aturan.dsl.",
            "Setiap deklarasi dicatat bersama lingkup class pembungkusnya. Field yang dideklarasikan dua kali dalam lingkup yang sama harus ditolak, sedangkan field bernama sama di class berbeda tidak dianggap duplikat.",
        ],
        "case_b": [
            "Aturan penamaan memakai empat konvensi standar. Konvensi snake_case dipakai untuk variabel lokal, termasuk variabel for-each, try-with-resources, dan variabel loop biasa.",
        ],
        "mapping": [
            ["class", "PascalCase"], ["interface", "PascalCase"], ["enum", "PascalCase"],
            ["enum_constant", "UPPER_SNAKE_CASE"], ["field", "camelCase"],
            ["constant", "UPPER_SNAKE_CASE"], ["method", "camelCase"],
            ["parameter", "camelCase"], ["local", "snake_case"],
        ],
        "extra_rules": [
            ["forbid duplicate for field;", "Tolak kemunculan kedua dan berikutnya dari field bernama sama dalam lingkup class yang sama."],
        ],
        "b_notes": [
            "Field interface seperti int MAKS_DOSIS = 3; otomatis static final di Java, jadi masuk constant.",
            "Lingkup ditulis sebagai jalur class bertingkat, misalnya RuangKlinik.Catatan atau RuangKlinik.periksaPasien().RekamLokal.",
            "Duplikat dihitung per (lingkup, nama). Class Detail di lingkup Luar dan Detail di lingkup Lain tidak dianggap duplikat.",
        ],
        "konvensi": konvensi_standar(),
        "tokens": [
            ["CHECK", r"\bcheck\b", "check", "kata perintah"],
            ["USES", r"\buses\b", "uses", "penghubung"],
            ["FORBID", r"\bforbid\b", "forbid", "kata perintah larangan"],
            ["DUPLICATE", r"\bduplicate\b", "duplicate", "jenis larangan duplikat"],
            ["FOR", r"\bfor\b", "for", "penghubung larangan"],
            ["JENIS", r"\b(?:class|interface|enum|enum_constant|field|constant|method|parameter|local)\b", "enum_constant", "jenis identifier"],
            ["GAYA", r"\b(?:PascalCase|camelCase|snake_case|UPPER_SNAKE_CASE)\b", "camelCase", "nama konvensi"],
            ["SEMICOLON", ";", ";", "penutup perintah"],
            ["WHITESPACE", r"\s+", "spasi/baris baru", "diabaikan lexer"],
        ],
        "token_blocks": [
            {"jenis": "bullet", "items": [
                r"Batas kata \b mencegah enum cocok pada enum_constant dan mencegah FOR cocok pada awal forbid. Lexer memilih teks terpanjang yang cocok.",
                "SEMICOLON adalah literal ; pada grammar dan wajib ada di akhir setiap perintah.",
                "Spasi, tab, dan baris baru dikenali WHITESPACE lalu diabaikan; spasi tidak muncul di parse tree.",
                "Nama jenis dan nama konvensi adalah kata kunci DSL, bukan pola nama identifier. Pola nama diperiksa interpreter.",
            ]},
        ],
        "regex_notes": [
            r"Tabel memakai ^...$ agar batas awal dan akhir terlihat. Pipeline memakai re.fullmatch sehingga seluruh nama diperiksa.",
            "Aturan B mengizinkan angka setelah huruf pertama dan kapital berurutan. Karena itu PascalCase dan camelCase memakai [A-Za-z0-9]* setelah huruf pertama.",
            r"snake_case dan UPPER_SNAKE_CASE memakai (?:...)+ setelah setiap garis bawah. Garis bawah di awal, akhir, atau dobel ditolak.",
            "Regex konvensi hanya memeriksa bentuk nama. Duplikat field membutuhkan pasangan (lingkup, nama), yang dihitung interpreter.",
        ],
        "ebnf": ebnf7,
        "ebnf_notes": [
            ["program = perintah , { perintah } ;", "Minimal satu perintah; setiap perintah adalah aturan atau larangan_duplikat."],
            ["perintah = aturan | larangan_duplikat ;", "Dua bentuk perintah yang boleh ditulis pengguna."],
            ["aturan = \"check\" , jenis , \"uses\" , konvensi , \";\" ;", "Pemetaan satu jenis ke satu konvensi."],
            ["larangan_duplikat = \"forbid\" , \"duplicate\" , \"for\" , jenis , \";\" ;", "Larangan duplikat untuk satu jenis; pada contoh dipakai field."],
            ["jenis = ... ; konvensi = ...", "Daftar pilihan jenis (9 jenis) dan nama konvensi."],
        ],
        "ebnf_extra": [
            "EBNF tidak mengatur lingkup. Lingkup class dihitung interpreter dari posisi node di CST Tree-sitter.",
            "Di Lark, program: perintah+ lalu perintah memilih aturan | larangan_duplikat.",
            "Nama jenis dan nama konvensi ditulis persis dan peka huruf besar-kecil.",
        ],
        "dsl_examples": [
            {"jenis": "paragraf", "text": "Benar: check constant uses UPPER_SNAKE_CASE;"},
            {"jenis": "kode", "text": "check constant uses UPPER_SNAKE_CASE;"},
            {"jenis": "bullet", "items": [
                "Diturunkan dari aturan -> CHECK JENIS USES GAYA SEMICOLON.",
                "JENIS memilih constant dan GAYA memilih UPPER_SNAKE_CASE. Parser selesai di titik koma.",
            ]},
            {"jenis": "paragraf", "text": "Salah: check constant UPPER_SNAKE_CASE;"},
            {"jenis": "bullet", "items": [
                "Setelah constant, parser mengharapkan USES. Token berikutnya UPPER_SNAKE_CASE (GAYA), sehingga parsing gagal.",
                "forbid duplicate field; juga gagal karena kata for wajib ada sebelum jenis.",
                "check field uses camelCase; dua kali untuk field lolos parser tetapi ditolak interpreter sebagai aturan ganda.",
            ]},
        ],
        "kind_map": [
            ["class", "class_declaration, field name. Lingkup baru = nama class."],
            ["interface", "interface_declaration, field name. Lingkup baru = nama interface."],
            ["enum", "enum_declaration, field name. Lingkup baru = nama enum."],
            ["enum_constant", "enum_constant di dalam enum_body, field name."],
            ["field", "variable_declarator yang parent-nya field_declaration tanpa static+final."],
            ["constant", "variable_declarator yang parent-nya field_declaration dengan static+final, atau di dalam constant_declaration (field interface)."],
            ["method", "method_declaration, field name. Lingkup baru = <lingkup>.<nama>()."],
            ["parameter", "formal_parameter (method, record component, lambda bertipe), catch_formal_parameter, atau parameter lambda tanpa tipe (identifier atau inferred_parameters)."],
            ["local", "variable_declarator yang parent-nya local_variable_declaration, enhanced_for_statement (field name), atau resource (try-with-resources, field name)."],
        ],
        "tree_notes": [
            "Setiap deklarasi membawa daftar lingkup: nama class bertingkat, lalu nama method dengan tanda (), misalnya RuangKlinik.periksaPasien().RekamLokal.",
            "Field interface memakai node constant_declaration, bukan field_declaration. Variabel for-each memakai field name pada enhanced_for_statement dan tidak memiliki variable_declarator.",
            "Parameter catch memakai catch_formal_parameter. Lambda tanpa tipe memakai field parameters berisi identifier (satu parameter) atau inferred_parameters (beberapa parameter).",
            "Class bersarang dan class lokal masing-masing membuka lingkup baru. Duplikat field dihitung dengan kunci (lingkup, nama), sehingga Detail di lingkup Luar dan Detail di lingkup Lain tidak dianggap duplikat.",
            "contoh_duplikat.java sengaja tidak dapat dikompilasi karena mendeklarasikan field nilai dua kali di class Luar.Detail. Berkas ini dipakai untuk menguji duplikat per lingkup.",
        ],
        "pipeline_steps": [
            "Lark mem-parsing aturan.dsl menjadi kamus jenis -> konvensi dan himpunan jenis yang diperiksa duplikatnya.",
            "Tree-sitter menelusuri contoh.java secara preorder. Setiap class, interface, dan enum membuka lingkup baru; setiap method menambah nama method dengan () ke lingkup.",
            "Interpreter memeriksa pola konvensi untuk setiap nama. Untuk jenis yang ada di himpunan duplikat, kunci (lingkup, nama) dihitung.",
            "Kesalahan dikumpulkan sebagai alasan. Satu alasan saja sudah membuat status TIDAK VALID.",
            "Tabel dicetak beserta ringkasan duplikat; program mengembalikan kode keluar 1.",
        ],
        "pipeline_snippet":
            "if x[\"jenis\"] in cek_ganda:\n"
            "    kunci = (x[\"lingkup\"], x[\"nama\"])\n"
            "    kemunculan[kunci] = kemunculan.get(kunci, 0) + 1\n"
            "    if kemunculan[kunci] > 1:\n"
            "        alasan.append(f\"duplikat di lingkup {x['lingkup']}\")",
        "pipeline_notes": [
                    "Tabel memuat 32 identifier: 27 VALID dan 5 TIDAK VALID (selesai, batasHarian, NomorAntrean, JumlahObat, namaPasien).",
                    "Daftar lingkup dicetak setelah tabel. Lingkup bertingkat memakai nama class dan nama method dengan tanda (), misalnya RuangKlinik.periksaPasien().RekamLokal.",
            "contoh_duplikat.java memuat 11 identifier dan 1 TIDAK VALID: field nilai kedua di lingkup Luar.Detail. Field nilai di Lain.Detail dan LainLagi.proses().Detail tetap VALID.",
            "Class Detail muncul tiga kali dengan nama sama, tetapi hanya dua baris field nilai di lingkup Luar.Detail yang berbagi kunci duplikat.",
            "Kesalahan sintaks DSL dan aturan ganda menghasilkan kode keluar 2; source Java rusak juga menghasilkan kode keluar 2.",
        ],
        "result_widths": [1.1, 2.5, 2.9, 3.1, 2.3, 4.7],
        "result_code_cols": (2, 3),
        "hasil_tambahan": ("hasil_duplikat.txt",
                            "Hasil contoh_duplikat.java (duplikat per lingkup)"),
        "soal5": [
            {"jenis": "sub", "text": "Perbaikan lima nama yang tidak valid"},
            {"jenis": "tabel", "header": ["Nama awal", "Usulan", "Alasan"],
             "rows": [
                 ["selesai", "SELESAI", "enum_constant wajib UPPER_SNAKE_CASE"],
                 ["batasHarian", "BATAS_HARIAN", "constant wajib UPPER_SNAKE_CASE"],
                 ["NomorAntrean", "nomorAntrean", "field wajib camelCase"],
                 ["JumlahObat", "jumlahObat", "field wajib camelCase di lingkup RuangKlinik.Catatan"],
                 ["namaPasien", "nama_pasien", "local wajib snake_case"],
             ], "widths": [3.4, 3.4, 9.8], "code_cols": (0, 1)},
            {"jenis": "sub", "text": "Kasus batas untuk deklarasi tersembunyi"},
            {"jenis": "tabel", "header": ["No", "Source", "Hasil yang diharapkan"],
             "rows": [
                 ["1", "interface BatasObat { int MAKS_DOSIS = 3; }",
                  "MAKS_DOSIS muncul sebagai constant karena node constant_declaration."],
                 ["2", "for (String namaPasien : antrean) { }",
                  "namaPasien muncul sebagai local, TIDAK VALID karena snake_case."],
                 ["3", "catch (RuntimeException e) { }",
                  "e muncul sebagai parameter catch, VALID camelCase."],
                 ["4", "(a, b) -> a + b",
                  "a dan b muncul sebagai parameter lambda, VALID camelCase."],
                 ["5", "class Luar { class Detail { int nilai; int nilai; } }",
                  "nilai pertama VALID; nilai kedua TIDAK VALID duplikat di lingkup Luar.Detail."],
                 ["6", "class Luar { class Detail { int nilai; } } dan class Lain { class Detail { int nilai; } }",
                  "Kedua field nilai VALID karena lingkup Luar.Detail dan Lain.Detail berbeda."],
             ], "widths": [0.8, 7.4, 8.4], "code_cols": (1,)},
            {"jenis": "bullet", "items": [
                "Kesalahan nama dilaporkan per identifier. Lingkup ikut dicetak agar alasan duplikat dapat dilacak.",
                "contoh_duplikat.java sengaja tidak dapat dikompilasi karena mendeklarasikan field nilai dua kali di class Luar.Detail. Dua class Detail lainnya hanya dipakai untuk membuktikan pemisahan lingkup.",
            ]},
        ],
        "files": [
            ["aturan.dsl", "Aturan penamaan dan larangan duplikat field per lingkup."],
            ["contoh.java", "Source Java dengan deklarasi tersembunyi dan class bersarang."],
            ["contoh_duplikat.java", "Source Java dengan field ganda di lingkup sama dan class Detail di tiga lingkup."],
            ["grammar.ebnf", "Jawaban tertulis Soal 2."],
            ["grammar.lark", "Grammar Lark untuk Soal 3."],
            ["pipeline.py", "Ekstraksi Tree-sitter berlingkup dan interpreter (Soal 3 dan 4)."],
            ["uji.py", "Menjalankan uji dan menulis hasil.txt serta hasil_duplikat.txt."],
            ["hasil.txt", "Keluaran asli contoh.java: parse tree, CST, tabel 32 identifier."],
            ["hasil_duplikat.txt", "Keluaran asli contoh_duplikat.java: tabel 11 identifier dan ringkasan duplikat."],
        ],
        "closing": [
            "Gunakan varian ini bila source memuat interface dengan konstanta, for-each, try-with-resources, catch, lambda, atau class bersarang.",
            "Tabel hasil di PDF ini berasal dari hasil.txt dan hasil_duplikat.txt keluaran uji nyata.",
        ],
    })

    return configs


def main():
    for cfg in susun_config():
        build_variant(cfg)


if __name__ == "__main__":
    main()
