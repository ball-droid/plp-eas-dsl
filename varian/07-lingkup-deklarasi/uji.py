#!/usr/bin/env python3
"""Uji varian 07: lingkup bersarang dan deklarasi tersembunyi."""
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def jalankan(java):
    return subprocess.run(
        [sys.executable, "pipeline.py", "aturan.dsl", java],
        cwd=HERE, capture_output=True, text=True, encoding="utf-8")


def baca_tabel(keluaran):
    baris = []
    for teks in keluaran.splitlines():
        kolom = [x.strip() for x in teks.split("|")]
        if len(kolom) == 6 and kolom[0].isdigit():
            baris.append(kolom)
    return baris


def main():
    lulus = True

    r = jalankan("contoh.java")
    tabel = baca_tabel(r.stdout)
    tidak_valid = [x[2] for x in tabel if x[4] == "TIDAK VALID"]
    dilewati = [x[2] for x in tabel if x[4] == "DILEWATI"]
    harus = ["selesai", "batasHarian", "NomorAntrean", "JumlahObat",
             "namaPasien"]
    if not (r.returncode == 1 and r.stderr.strip() == "" and len(tabel) == 32
            and tidak_valid == harus and not dilewati):
        lulus = False
        print("GAGAL uji utama:", r.returncode, len(tabel), tidak_valid,
              dilewati, r.stderr.strip())
    else:
        print("OK uji utama: 32 identifier, 5 tidak valid")
    (HERE / "hasil.txt").write_text(
        "$ python pipeline.py aturan.dsl contoh.java\n"
        + r.stdout.rstrip() + f"\n(kode keluar {r.returncode})\n",
        encoding="utf-8")

    r2 = jalankan("contoh_duplikat.java")
    tabel2 = baca_tabel(r2.stdout)
    tidak_valid2 = [x[2] for x in tabel2 if x[4] == "TIDAK VALID"]
    dilewati2 = [x[2] for x in tabel2 if x[4] == "DILEWATI"]
    if not (r2.returncode == 1 and r2.stderr.strip() == ""
            and len(tabel2) == 11 and tidak_valid2 == ["nilai"]
            and not dilewati2
            and "duplikat di lingkup Luar.Detail" in r2.stdout):
        lulus = False
        print("GAGAL uji duplikat:", r2.returncode, len(tabel2),
              tidak_valid2, dilewati2, r2.stderr.strip())
    else:
        print("OK uji duplikat: 11 identifier, 1 tidak valid")
    (HERE / "hasil_duplikat.txt").write_text(
        "$ python pipeline.py aturan.dsl contoh_duplikat.java\n"
        + r2.stdout.rstrip() + f"\n(kode keluar {r2.returncode})\n",
        encoding="utf-8")

    print("LOLOS" if lulus else "GAGAL")
    return 0 if lulus else 1


if __name__ == "__main__":
    sys.exit(main())
