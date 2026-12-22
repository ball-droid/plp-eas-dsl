# Simulasi EAS PLP Teori 2B 2026

Nama  : Kemal Ardian
NIM   : 251524053
Kelas : 2B

Kumpulan varian proyek untuk bersiap EAS PLP dengan tema DSL pemeriksa penamaan identifier Java.
Semua studi kasus A/B/C adalah karangan sendiri karena isi bagian A/B/C dari kertas ujian tidak
diketahui. Setiap varian berdiri sendiri dan sudah diuji dengan Python, Lark, dan Tree-sitter.

Panduan belajar utama ada dalam satu PDF 44 halaman:
[Panduan_EAS_PLP_2B_Lengkap.pdf](<Panduan_EAS_PLP_2B_Lengkap.pdf>). Isinya sampul, daftar
varian dengan nomor halaman, lalu tujuh bagian varian. PDF per varian tetap disimpan sebagai arsip
di `_build/pdf_varian/`.

Penekanan persiapan:
- Soal 1 dan 2 (tertulis): token, regex, EBNF, valid dan invalid contoh perintah.
- Soal 3 dan 4 (praktik): berkas di folder tiap varian siap disalin; PDF menjelaskan isi keluaran.
- Soal 5 adalah prediksi pengujian karena tidak ada di gambar soal.

## Varian

| Folder | Fokus | Hasil uji | Halaman di PDF lengkap |
|---|---|---|---|
| `varian/01-kasir-dasar` | `check ... uses ...`; class, field, method, constant, local | 10 identifier, 5 tidak valid | 2-7 |
| `varian/02-kuis-keyword-duplikat` | Tambahan kuis: konstanta, reserved keyword, duplikat atribut | 11 identifier, 5 tidak valid; uji tambahan 15 identifier, 4 tidak valid | 8-14 |
| `varian/03-java-lengkap` | 13 jenis deklarasi Java termasuk interface, enum, record, annotation, constructor, parameter, type parameter | 24 identifier, 8 tidak valid | 15-21 |
| `varian/04-sintaks-alternatif` | Sintaks `periksa ... pakai ...` dan jenis berbahasa Indonesia | 10 identifier, 5 tidak valid | 22-26 |
| `varian/05-konvensi-ketat` | Empat konvensi ketat: tanpa angka, tanpa kapital berurutan | 12 identifier, 7 tidak valid | 27-31 |
| `varian/06-uji-dan-error` | Komentar `//`, aturan kurang (`DILEWATI`), aturan ganda/rusak, source rusak | 10 identifier, 4 tidak valid, 2 dilewati | 32-36 |
| `varian/07-lingkup-deklarasi` | Lingkup bersarang, konstanta interface, for-each, try-with-resources, catch, lambda, duplikat per lingkup | 32 identifier, 5 tidak valid; uji duplikat 11 identifier, 1 tidak valid | 37-44 |

Ringkasan tertulis ada di [RINGKASAN_EBNF_REGEX.md](RINGKASAN_EBNF_REGEX.md).

## Isi tiap varian

```
varian/<nama>/
  aturan.dsl                 aturan DSL
  contoh.java                source code Java
  grammar.ebnf               jawaban tertulis Soal 2
  grammar.lark               jawaban praktik Soal 3
  pipeline.py                Lark + Tree-sitter + interpreter (Soal 3 dan 4)
  uji.py                     uji otomatis, menulis hasil.txt
  hasil.txt                  keluaran asli: parse tree, CST, tabel status
```

Beberapa varian punya berkas uji tambahan (`aturan_local_camel.dsl`, `contoh_rusak.java`,
`aturan_duplikat.dsl`, `aturan_rusak.dsl`, `contoh_tambahan.java`, `contoh_duplikat.java`,
`hasil_duplikat.txt`) yang dijelaskan di PDF.
DOCX sumber panduan ada di `_build/docx/`, arsip PDF per varian di `_build/pdf_varian/`.

## Menjalankan

Lingkungan yang dipakai: Python 3.12 dengan lark 1.3.1, tree-sitter 0.25.2, dan
tree-sitter-java 0.23.5. Dependensi ada di `requirements.txt`.

Dari akar repo:

```powershell
python -m pip install -r requirements.txt
python _tools/verify_all.py
```

Menguji satu varian:

```powershell
cd varian\01-kasir-dasar
python uji.py
```

Menjalankan pipeline langsung:

```powershell
python pipeline.py aturan.dsl contoh.java
```

Kode keluar: 0 semua valid, 1 ada nama tidak valid, 2 aturan atau source tidak dapat dipakai.

## Tree-sitter

Pipeline memakai `tree-sitter-java` untuk membaca source Java. Grammar Java resmi sudah mengenali
`static final`, method, local variable, dan deklarasi modern; yang disesuaikan ada di fungsi
ekstraksi `pipeline.py`. Padanan untuk grammar Tree-sitter sederhana milik starter (khusus
konstanta) ditulis di PDF varian 02. Varian 02 juga memakai tree-sitter-java untuk membaca source
yang memakai `return` dan `static` sebagai nama; ekstraksi deklarasi tetap berhasil.

## Membangun ulang panduan

1. Jalankan `_tools/verify_all.py` agar `hasil.txt` tiap varian terbaru. Skrip ini gagal jika
   `hasil.txt` berubah selama pengujian; commit berkas hasil yang baru lalu jalankan ulang.
2. Bangun DOCX tiap varian dengan Python yang punya `python-docx`:
   `python _tools/build_panduan.py`.
3. Ekspor semua DOCX ke PDF ke `_build/pdf_varian/`.
4. Gabungkan dengan cover dan indeks memakai Python yang punya `pymupdf` (tercantum di
   `requirements.txt`):
   `python _tools/build_panduan_lengkap.py`. Hasilnya `Panduan_EAS_PLP_2B_Lengkap.pdf`.
