# Ringkasan EBNF, Token, dan Regex (Soal 1 dan 2)

Nama  : Kemal Ardian
NIM   : 251524053
Kelas : 2B

## 1. Dua lapis yang harus dibedakan

1. Token DSL (lexer): kata kunci perintah, jenis identifier, nama konvensi, titik koma, koma, spasi.
2. Pola nama identifier (interpreter): regex untuk PascalCase, camelCase, snake_case,
   UPPER_SNAKE_CASE. Pola ini tidak dipakai parser untuk membaca perintah DSL.

## 2. Token dan regex

Bentuk `check <jenis> uses <konvensi>;`:

| Token | Regex | Contoh |
|---|---|---|
| CHECK | `\bcheck\b` | `check` |
| USES | `\buses\b` | `uses` |
| JENIS | `\b(?:class\|field\|method\|constant\|local)\b` | `method` |
| GAYA | `\b(?:PascalCase\|camelCase\|snake_case\|UPPER_SNAKE_CASE)\b` | `camelCase` |
| SEMICOLON | `;` | `;` |
| WHITESPACE | `\s+` | diabaikan |

Tambahan untuk kuis/varian 02: FORBID `\bforbid\b`, KEYWORD `\bkeyword\b`,
DUPLICATE `\bduplicate\b`, FOR `\bfor\b`, COMMA `,`. Batas kata mencegah `for` cocok di
awal `forbid`. Komentar `//` sampai akhir baris memakai regex `//[^\n]*` lalu diabaikan.

Bentuk `periksa <jenis> pakai <konvensi>;` (varian 04): PERIKSA `\bperiksa\b`,
PAKAI `\bpakai\b`, JENIS `\b(?:class\|atribut\|method\|konstanta\|lokal)\b`.

## 3. Regex empat konvensi

| Konvensi | Regex | Lolos | Gagal |
|---|---|---|---|
| PascalCase | `^[A-Z][A-Za-z0-9]*$` | `RekapNilai` | `rekapNilai` |
| camelCase | `^[a-z][A-Za-z0-9]*$` | `namaKasir` | `NamaKasir` |
| snake_case | `^[a-z][a-z0-9]*(?:_[a-z0-9]+)*$` | `total_bayar` | `total__x` |
| UPPER_SNAKE_CASE | `^[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)*$` | `MAKS_NILAI` | `batasLulus` |

Di Python dipakai `re.fullmatch(POLA[gaya], nama)`; `^...$` tidak perlu ditulis ulang.

Varian ketat (tanpa angka, tanpa kapital berurutan):

| Konvensi | Regex |
|---|---|
| PascalCase | `^[A-Z][a-z]+(?:[A-Z][a-z]+)*$` |
| camelCase | `^[a-z]+(?:[A-Z][a-z]+)*$` |
| snake_case | `^[a-z]+(?:_[a-z]+)*$` |
| UPPER_SNAKE_CASE | `^[A-Z]+(?:_[A-Z]+)*$` |

## 4. EBNF bentuk check/uses

```ebnf
program  = aturan , { aturan } ;
aturan   = "check" , jenis , "uses" , konvensi , ";" ;
jenis    = "class" | "field" | "method" | "constant" | "local" ;
konvensi = "PascalCase" | "camelCase" | "snake_case" | "UPPER_SNAKE_CASE" ;
```

EBNF bentuk periksa/pakai:

```ebnf
program  = perintah , { perintah } ;
perintah = "periksa" , jenis , "pakai" , konvensi , ";" ;
jenis    = "class" | "atribut" | "method" | "konstanta" | "lokal" ;
konvensi = "PascalCase" | "camelCase" | "snake_case" | "UPPER_SNAKE_CASE" ;
```

EBNF varian 02 (keyword dan duplikat):

```ebnf
program           = perintah , { perintah } ;
perintah          = aturan | larangan_keyword | larangan_duplikat ;
aturan            = "check" , jenis , "uses" , konvensi , ";" ;
larangan_keyword  = "forbid" , "keyword" , "for" , jenis , { "," , jenis } , ";" ;
larangan_duplikat = "forbid" , "duplicate" , "for" , jenis , ";" ;
jenis             = "class" | "atribut" | "method" | "konstanta" ;
konvensi          = "PascalCase" | "camelCase" | "snake_case" | "UPPER_SNAKE_CASE" ;
```

Arti notasi: `,` urutan, `|` pilihan, `{ x }` nol atau lebih, `[ x ]` boleh ada boleh tidak,
`"..."` terminal, titik koma penutup produksi.

## 5. EBNF ke Lark

| EBNF | Lark |
|---|---|
| `a , b` | `a b` |
| `a \| b` | `a \| b` |
| `a , { a }` | `a+` atau `a a*` |
| `[ a ]` | `a?` |
| `"check"` | `"check"` |
| `jenis` | `jenis` |
| aturan diakhiri `;` | aturan diakhiri baris baru, literal `;` tetap ditulis `";"` |
| spasi diabaikan | `%import common.WS` dan `%ignore WS` |

Token Lark ditulis HURUF BESAR dengan regex, contoh:

```lark
program: aturan+
aturan: CHECK JENIS USES GAYA ";"

CHECK: /\bcheck\b/
USES: /\buses\b/
JENIS: /\b(?:class|field|method|constant|local)\b/
GAYA: /\b(?:PascalCase|camelCase|snake_case|UPPER_SNAKE_CASE)\b/
```

## 6. Contoh benar dan salah

Benar: `check method uses camelCase;` karena urutannya CHECK JENIS USES GAYA SEMICOLON.

Salah: `check method camelCase;` karena setelah `method` parser mengharapkan USES, tetapi token
berikutnya GAYA. `check method uses camelCase` juga salah karena tanpa titik koma.

## 7. Perangkap yang sering muncul

- `NAMA` atau token terlalu longgar bisa menelan tanda baca sintaks. Di DSL ini token tanda baca
  ditulis eksplisit; koma harus token sendiri saat dipakai.
- Token kata kunci perlu `\b` agar `checkclass` tidak terbaca CHECK lalu JENIS.
- Nama konvensi peka huruf besar-kecil: `camelCase` bukan `camelcase`.
- Aturan ganda (dua perintah untuk jenis sama) lolos parser; tolak di interpreter.
- Regex konvensi tidak bisa mendeteksi reserved keyword atau duplikat nama.
- Di EBNF, tiap produksi diakhiri `;`; antar-simbol memakai koma.
- Di Lark, aturan diawali huruf kecil dan token HURUF BESAR.
- Pola validasi nama memakai `re.fullmatch` di Python; `re.match` perlu `^...$` agar seluruh nama
  diperiksa.

## 8. Tree-sitter singkat

Pipeline memakai `tree_sitter_java`. Perkiraan node:

| Jenis | Node / aturan |
|---|---|
| class, interface, enum, record, annotation | `*_declaration`, field `name` |
| method, constructor | `method_declaration`, `constructor_declaration`, field `name` |
| field, constant, local | `variable_declarator`; lihat parent dan modifier `static` + `final` |
| parameter | `formal_parameter` (termasuk komponen record) |
| enum constant | `enum_constant` |
| type parameter | `type_parameter` lalu child `type_identifier` |

Varian 07 menambah beberapa node deklarasi yang sering terlewat:

| Jenis | Node / aturan |
|---|---|
| konstanta interface | `constant_declaration`, ambil setiap `variable_declarator` di dalamnya |
| variabel for-each | `enhanced_for_statement`, field `name` |
| try-with-resources | `resource`, field `name` |
| parameter catch | `catch_formal_parameter`, field `name` |
| parameter lambda | `lambda_expression` field `parameters`: `identifier`, `inferred_parameters`, atau `formal_parameters` |
| lingkup bersarang | jalur class bertingkat, misalnya `RuangKlinik.Catatan` atau `RuangKlinik.periksaPasien().RekamLokal` |

Duplikat field dihitung dengan kunci `(lingkup, nama)`, bukan hanya nama class sederhana. Dengan begitu `Detail` di lingkup `Luar` dan `Detail` di lingkup `Lain` tidak dianggap duplikat. Pemakaian identifier di ekspresi diabaikan karena hanya node deklarasi yang diambil.

## 9. Alur pipeline interpreter

1. Lark mem-parsing `aturan.dsl` -> kamus `jenis -> konvensi`.
2. Tree-sitter mem-parsing `contoh.java` -> daftar `(baris, jenis, nama)`.
3. Interpreter memilih regex dari konvensi, lalu `re.fullmatch`.
4. Status: VALID, TIDAK VALID, atau DILEWATI bila jenis tidak punya aturan.
5. Kode keluar: 0 semua valid, 1 ada tidak valid, 2 aturan/source ERROR.
