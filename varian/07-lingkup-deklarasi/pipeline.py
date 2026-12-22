#!/usr/bin/env python3
"""Pipeline interpreter aturan penamaan Java dengan lingkup bersarang.

Nama  : Kemal Ardian
NIM   : 251524053
Kelas : 2B

Pemakaian:
    python pipeline.py aturan.dsl contoh.java

Alur:
    1. Lark mem-parsing aturan.dsl menjadi aturan jenis -> konvensi dan
       daftar jenis yang diperiksa duplikatnya.
    2. Tree-sitter mem-parsing contoh.java. Setiap nama deklarasi dicatat
       bersama lingkup class pembungkusnya.
    3. Setiap nama dicocokkan dengan regex konvensi. Duplikat field dihitung
       per lingkup, bukan hanya per nama class sederhana.

Kode keluar: 0 semua valid, 1 ada yang tidak valid, 2 aturan atau sumber ERROR.
"""
import re
import sys
from pathlib import Path

import tree_sitter_java as tsjava
from lark import Lark, Token
from lark.exceptions import UnexpectedInput
from tree_sitter import Language, Parser

POLA = {
    "PascalCase": r"[A-Z][A-Za-z0-9]*",
    "camelCase": r"[a-z][A-Za-z0-9]*",
    "snake_case": r"[a-z][a-z0-9]*(?:_[a-z0-9]+)*",
    "UPPER_SNAKE_CASE": r"[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)*",
}

JENIS_SIMPUL = {
    "class_declaration": "class",
    "interface_declaration": "interface",
    "enum_declaration": "enum",
}


def buat_parser_dsl():
    return Lark.open("grammar.lark", rel_to=__file__, parser="lalr",
                      start="program")


def baca_perintah(pohon):
    aturan = {}
    cek_ganda = set()
    for node in pohon.children:
        node = node.children[0]
        if node.data == "aturan":
            jenis = next(str(t) for t in node.children
                         if isinstance(t, Token) and t.type == "JENIS")
            gaya = next(str(t) for t in node.children
                        if isinstance(t, Token) and t.type == "GAYA")
            if jenis in aturan:
                raise ValueError(f"aturan ganda untuk {jenis}")
            aturan[jenis] = gaya
        elif node.data == "larangan_duplikat":
            for t in node.children:
                if isinstance(t, Token) and t.type == "JENIS":
                    cek_ganda.add(str(t))
    return aturan, cek_ganda


def buat_parser_java():
    return Parser(Language(tsjava.language()))


def gabung_lingkup(lingkup, nama):
    return f"{lingkup}.{nama}" if lingkup else nama


def tambah(hasil, jenis, nama, lingkup):
    if nama is not None:
        hasil.append({
            "baris": nama.start_point[0] + 1,
            "jenis": jenis,
            "nama": nama.text.decode(),
            "lingkup": lingkup or "-",
        })


def ekstrak(node, hasil, lingkup=""):
    if node.type in JENIS_SIMPUL:
        nama = node.child_by_field_name("name")
        tambah(hasil, JENIS_SIMPUL[node.type], nama, lingkup)
        if nama is not None:
            dalam = gabung_lingkup(lingkup, nama.text.decode())
            for anak in node.named_children:
                ekstrak(anak, hasil, dalam)
        return
    if node.type == "method_declaration":
        nama = node.child_by_field_name("name")
        tambah(hasil, "method", nama, lingkup)
        if nama is not None:
            dalam = gabung_lingkup(lingkup, nama.text.decode() + "()")
            for anak in node.named_children:
                ekstrak(anak, hasil, dalam)
        return
    if node.type == "enum_constant":
        tambah(hasil, "enum_constant", node.child_by_field_name("name"),
               lingkup)
    elif node.type == "constant_declaration":
        for anak in node.named_children:
            if anak.type == "variable_declarator":
                tambah(hasil, "constant",
                       anak.child_by_field_name("name"), lingkup)
    elif node.type == "variable_declarator":
        induk = node.parent
        jenis = None
        if induk is not None and induk.type == "field_declaration":
            mods = next((c for c in induk.children
                         if c.type == "modifiers"), None)
            kata = {c.type for c in mods.children} if mods else set()
            jenis = "constant" if {"static", "final"} <= kata else "field"
        elif induk is not None and induk.type == "local_variable_declaration":
            jenis = "local"
        if jenis is not None:
            tambah(hasil, jenis, node.child_by_field_name("name"), lingkup)
    elif node.type == "enhanced_for_statement":
        tambah(hasil, "local", node.child_by_field_name("name"), lingkup)
    elif node.type == "resource":
        tambah(hasil, "local", node.child_by_field_name("name"), lingkup)
    elif node.type == "catch_formal_parameter":
        tambah(hasil, "parameter", node.child_by_field_name("name"), lingkup)
    elif node.type == "formal_parameter":
        tambah(hasil, "parameter", node.child_by_field_name("name"), lingkup)
    elif node.type == "lambda_expression":
        parameter = node.child_by_field_name("parameters")
        if parameter is not None and parameter.type == "identifier":
            tambah(hasil, "parameter", parameter, lingkup)
        elif parameter is not None and parameter.type == "inferred_parameters":
            for anak in parameter.named_children:
                if anak.type == "identifier":
                    tambah(hasil, "parameter", anak, lingkup)
    for anak in node.named_children:
        ekstrak(anak, hasil, lingkup)


def periksa_semua(daftar, aturan, cek_ganda):
    hasil = []
    kemunculan = {}
    for x in daftar:
        alasan = []
        gaya = aturan.get(x["jenis"])
        if gaya is not None and not re.fullmatch(POLA[gaya], x["nama"]):
            alasan.append(f"tidak sesuai {gaya}")
        if x["jenis"] in cek_ganda:
            kunci = (x["lingkup"], x["nama"])
            kemunculan[kunci] = kemunculan.get(kunci, 0) + 1
            if kemunculan[kunci] > 1:
                alasan.append(f"duplikat di lingkup {x['lingkup']}")
        if alasan:
            status = "TIDAK VALID"
            ket = "; ".join(alasan)
        elif gaya is not None:
            status = "VALID"
            ket = ""
        else:
            status = "DILEWATI"
            ket = ""
        hasil.append((x["baris"], x["jenis"], x["nama"], gaya or "-",
                      status, ket))
    return hasil, kemunculan


def main():
    if len(sys.argv) != 3:
        print("Pemakaian: python pipeline.py aturan.dsl contoh.java")
        return 2
    jalur_aturan = Path(sys.argv[1])
    jalur_java = Path(sys.argv[2])
    if not jalur_aturan.exists():
        print("ERROR: berkas aturan tidak ditemukan:", jalur_aturan)
        return 2
    if not jalur_java.exists():
        print("ERROR: berkas Java tidak ditemukan:", jalur_java)
        return 2

    sumber = jalur_aturan.read_text(encoding="utf-8")
    try:
        pohon = buat_parser_dsl().parse(sumber)
        aturan, cek_ganda = baca_perintah(pohon)
    except UnexpectedInput as e:
        print(f"ERROR aturan DSL baris {e.line} kolom {e.column}")
        print(e.get_context(sumber).rstrip())
        return 2
    except ValueError as e:
        print("ERROR:", e)
        return 2

    data = jalur_java.read_bytes()
    root = buat_parser_java().parse(data).root_node
    if root.has_error:
        print(f"ERROR: {jalur_java.name} tidak dapat diurai Tree-sitter")
        return 2

    daftar = []
    ekstrak(root, daftar)
    hasil, kemunculan = periksa_semua(daftar, aturan, cek_ganda)

    print("PARSE TREE DSL (LARK)")
    print(pohon.pretty().rstrip())
    print()
    print("TREE-SITTER CST")
    print(root)
    print()
    print(f"{'Baris':<5} | {'Jenis':<14} | {'Nama':<16} | "
          f"{'Konvensi':<17} | {'Status':<11} | Keterangan")
    tidak_valid = 0
    for baris, jenis, nama, gaya, status, ket in hasil:
        if status == "TIDAK VALID":
            tidak_valid += 1
        print(f"{baris:<5} | {jenis:<14} | {nama:<16} | "
              f"{gaya:<17} | {status:<11} | {ket}")
    print()
    hitung_lingkup = {}
    for x in daftar:
        hitung_lingkup[x["lingkup"]] = hitung_lingkup.get(x["lingkup"], 0) + 1
    print("Lingkup (jumlah identifier):")
    for lingkup in sorted(hitung_lingkup):
        print(f"  {lingkup}: {hitung_lingkup[lingkup]}")
    duplikat = [f"{lingkup}.{nama} ({n}x)"
                for (lingkup, nama), n in kemunculan.items() if n > 1]
    if duplikat:
        print("Duplikat:", ", ".join(duplikat))
    print(f"{len(hasil)} identifier, {tidak_valid} tidak valid")
    return 1 if tidak_valid else 0


if __name__ == "__main__":
    sys.exit(main())
