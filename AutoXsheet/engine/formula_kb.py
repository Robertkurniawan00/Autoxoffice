"""
Knowledge Base of Excel functions + Plain-Language Indonesian AST Translator +
Python/JavaScript Code Transpiler.
Users never have to memorize Excel formulas manually.
"""

from __future__ import annotations
from dataclasses import dataclass
from typing import Callable, Dict, List, Optional
from .formula_parser import (
    ASTNode, BinaryOpNode, FuncCallNode, LiteralNode, RefNode, UnaryOpNode, parse_formula
)


@dataclass
class ArgSpec:
    name: str
    label_id: str
    hint: str
    optional: bool = False
    default_val: str = ""


@dataclass
class FunctionSpec:
    name: str
    category: str
    summary_id: str
    intent_keywords: List[str]
    args: List[ArgSpec]
    example: str


FUNCTION_KB: Dict[str, FunctionSpec] = {
    "IF": FunctionSpec(
        "IF", "Logika",
        "Mengambil keputusan: jika kondisi benar lakukan A, jika salah lakukan B.",
        ["jika", "kalau", "syarat", "kondisi", "cabang", "lulus", "diskon", "if"],
        [
            ArgSpec("logical_test", "Kondisi yang dicek", "Contoh: C2>100 atau B2=\"VIP\""),
            ArgSpec("value_if_true", "Hasil jika BENAR", "Contoh: D2*0.9 atau \"Diskon\""),
            ArgSpec("value_if_false", "Hasil jika SALAH", "Contoh: D2 atau \"Normal\"", optional=True, default_val="\"\""),
        ],
        '=IF(C2>100, D2*0.9, D2)',
    ),
    "IFS": FunctionSpec(
        "IFS", "Logika",
        "Mengecek banyak kondisi secara berurutan (pengganti IF bertumpuk).",
        ["banyak kondisi", "grade", "nilai", "kategori", "bertingkat", "ifs"],
        [
            ArgSpec("cond1", "Kondisi 1", "Contoh: A2>=90"),
            ArgSpec("val1", "Hasil 1", "Contoh: \"A\""),
            ArgSpec("cond2", "Kondisi 2", "Contoh: A2>=80"),
            ArgSpec("val2", "Hasil 2", "Contoh: \"B\""),
            ArgSpec("fallback", "Syarat default (TRUE)", "Contoh: TRUE", optional=True, default_val="TRUE"),
            ArgSpec("fallback_val", "Hasil default", "Contoh: \"C\"", optional=True, default_val="\"C\""),
        ],
        '=IFS(A2>=90, "A", A2>=80, "B", TRUE, "C")',
    ),
    "AND": FunctionSpec(
        "AND", "Logika",
        "Bernilai BENAR hanya jika SEMUA kondisi di dalamnya terpenuhi.",
        ["dan", "semua syarat", "keduanya", "gabung kondisi", "and"],
        [
            ArgSpec("cond1", "Kondisi 1", "Contoh: B2=\"Aktif\""),
            ArgSpec("cond2", "Kondisi 2", "Contoh: C2>=75"),
        ],
        '=AND(B2="Aktif", C2>=75)',
    ),
    "OR": FunctionSpec(
        "OR", "Logika",
        "Bernilai BENAR jika SALAH SATU kondisi di dalamnya terpenuhi.",
        ["atau", "salah satu", "minimal satu", "or"],
        [
            ArgSpec("cond1", "Kondisi 1", "Contoh: B2=\"VIP\""),
            ArgSpec("cond2", "Kondisi 2", "Contoh: C2>1000000"),
        ],
        '=OR(B2="VIP", C2>1000000)',
    ),
    "NOT": FunctionSpec(
        "NOT", "Logika",
        "Membalikkan nilai logika (BENAR jadi SALAH, SALAH jadi BENAR).",
        ["bukan", "kebalikan", "tidak", "not"],
        [ArgSpec("logical", "Kondisi", "Contoh: A2=\"Lunas\"")],
        '=NOT(A2="Lunas")',
    ),
    "IFERROR": FunctionSpec(
        "IFERROR", "Logika",
        "Menangkap error (#N/A, #DIV/0!, #VALUE!) lalu menggantinya dengan nilai aman.",
        ["atasi error", "cegah error", "error", "#n/a", "#div/0!", "fallback", "iferror"],
        [
            ArgSpec("value", "Rumus utama", "Contoh: A2/B2 atau VLOOKUP(...)"),
            ArgSpec("value_if_error", "Nilai pengganti jika error", "Contoh: 0 atau \"Tidak ditemukan\""),
        ],
        '=IFERROR(A2/B2, 0)',
    ),
    "IFNA": FunctionSpec(
        "IFNA", "Logika",
        "Khusus mengganti error #N/A (data tidak ditemukan) dengan nilai aman.",
        ["tidak ditemukan", "#n/a", "lookup gagal", "ifna"],
        [
            ArgSpec("value", "Rumus lookup", "Contoh: VLOOKUP(A2, D2:E10, 2, FALSE)"),
            ArgSpec("value_if_na", "Nilai jika tidak ketemu", "Contoh: \"Tidak Ada\""),
        ],
        '=IFNA(VLOOKUP(A2, D2:E10, 2, FALSE), "Tidak Ada")',
    ),
    "SWITCH": FunctionSpec(
        "SWITCH", "Logika",
        "Memilih hasil berdasarkan pencocokan nilai persis (seperti switch-case).",
        ["pilihan", "kode", "mapping", "switch"],
        [
            ArgSpec("expr", "Sel yang dicek", "Contoh: A2"),
            ArgSpec("val1", "Nilai cocok 1", "Contoh: \"JKT\""),
            ArgSpec("res1", "Hasil 1", "Contoh: \"Jakarta\""),
            ArgSpec("default", "Hasil jika tidak ada yang cocok", "Contoh: \"Lainnya\"", optional=True),
        ],
        '=SWITCH(A2, "JKT", "Jakarta", "BDG", "Bandung", "Lainnya")',
    ),
    "XLOOKUP": FunctionSpec(
        "XLOOKUP", "Pencarian (Lookup)",
        "Mencari kata kunci di satu kolom lalu mengambil data dari kolom lain (lebih fleksibel dari VLOOKUP).",
        ["cari data", "ambil data", "lookup", "pencarian", "tabel lain", "xlookup", "vlookup modern"],
        [
            ArgSpec("lookup_value", "Nilai yang dicari", "Contoh: A2"),
            ArgSpec("lookup_array", "Kolom tempat mencari", "Contoh: Produk!A2:A50"),
            ArgSpec("return_array", "Kolom hasil yang diambil", "Contoh: Produk!C2:C50"),
            ArgSpec("if_not_found", "Teks jika tidak ketemu", "Contoh: \"Tidak ditemukan\"", optional=True, default_val="\"Tidak ditemukan\""),
        ],
        '=XLOOKUP(A2, Produk!A2:A50, Produk!C2:C50, "Tidak ditemukan")',
    ),
    "VLOOKUP": FunctionSpec(
        "VLOOKUP", "Pencarian (Lookup)",
        "Mencari nilai pada kolom paling kiri tabel secara vertikal, lalu mengambil kolom ke-N di kanannya.",
        ["cari tabel", "ambil kolom", "vlookup", "cocokkan id", "kode barang"],
        [
            ArgSpec("lookup_value", "Nilai kunci yang dicari", "Contoh: A2"),
            ArgSpec("table_array", "Rentang tabel referensi", "Contoh: Master!$A$2:$D$50"),
            ArgSpec("col_index_num", "Nomor kolom hasil (mulai 1)", "Contoh: 3"),
            ArgSpec("range_lookup", "FALSE (persis) atau TRUE (mendekati)", "Gunakan FALSE untuk pencarian persis", optional=True, default_val="FALSE"),
        ],
        '=VLOOKUP(A2, Master!$A$2:$D$50, 3, FALSE)',
    ),
    "HLOOKUP": FunctionSpec(
        "HLOOKUP", "Pencarian (Lookup)",
        "Mencari nilai pada baris paling atas tabel secara horizontal, lalu mengambil baris ke-N di bawahnya.",
        ["cari horizontal", "baris atas", "hlookup"],
        [
            ArgSpec("lookup_value", "Nilai yang dicari", "Contoh: B1"),
            ArgSpec("table_array", "Rentang tabel", "Contoh: $A$1:$G$5"),
            ArgSpec("row_index_num", "Nomor baris hasil", "Contoh: 2"),
            ArgSpec("range_lookup", "FALSE (persis) / TRUE", "FALSE", optional=True, default_val="FALSE"),
        ],
        '=HLOOKUP(B1, $A$1:$G$5, 2, FALSE)',
    ),
    "INDEX": FunctionSpec(
        "INDEX", "Pencarian (Lookup)",
        "Mengambil isi sel pada baris dan kolom tertentu di dalam suatu rentang.",
        ["posisi baris", "ambil sel", "index", "index match"],
        [
            ArgSpec("array", "Rentang kolom/tabel hasil", "Contoh: C2:C50"),
            ArgSpec("row_num", "Nomor baris (sering diisi MATCH)", "Contoh: MATCH(E2, A2:A50, 0)"),
            ArgSpec("col_num", "Nomor kolom", "Opsional jika 1 kolom", optional=True),
        ],
        '=INDEX(C2:C50, MATCH(E2, A2:A50, 0))',
    ),
    "MATCH": FunctionSpec(
        "MATCH", "Pencarian (Lookup)",
        "Mencari posisi nomor urut (baris/kolom ke berapa) dari sebuah nilai di rentang.",
        ["posisi ke berapa", "urutan", "baris ke", "match"],
        [
            ArgSpec("lookup_value", "Nilai yang dicari", "Contoh: E2"),
            ArgSpec("lookup_array", "Rentang pencarian", "Contoh: A2:A50"),
            ArgSpec("match_type", "0 (persis), 1 (<=), -1 (>=)", "Gunakan 0 untuk persis", optional=True, default_val="0"),
        ],
        '=MATCH(E2, A2:A50, 0)',
    ),
    "OFFSET": FunctionSpec(
        "OFFSET", "Pencarian (Lookup)",
        "Menggeser referensi sel sekian baris dan sekian kolom dari titik awal.",
        ["geser sel", "dinamis", "offset"],
        [
            ArgSpec("reference", "Titik awal", "Contoh: A1"),
            ArgSpec("rows", "Geser berapa baris (+ bawah / - atas)", "Contoh: 2"),
            ArgSpec("cols", "Geser berapa kolom (+ kanan / - kiri)", "Contoh: 1"),
        ],
        '=OFFSET(A1, 2, 1)',
    ),
    "INDIRECT": FunctionSpec(
        "INDIRECT", "Pencarian (Lookup)",
        "Mengubah teks alamat sel (misal \"Sheet2!A1\") menjadi referensi sel sungguhan.",
        ["alamat dari teks", "sheet dinamis", "indirect"],
        [ArgSpec("ref_text", "Teks alamat sel", "Contoh: A2&\"!B5\"")],
        '=INDIRECT(A2&"!B5")',
    ),
    "SUM": FunctionSpec(
        "SUM", "Matematika & Rekap",
        "Menjumlahkan seluruh angka dalam sel atau rentang.",
        ["jumlah", "total", "tambah semua", "sum"],
        [ArgSpec("number1", "Rentang angka", "Contoh: B2:B20")],
        '=SUM(B2:B20)',
    ),
    "SUMIF": FunctionSpec(
        "SUMIF", "Matematika & Rekap",
        "Menjumlahkan angka hanya untuk baris yang memenuhi 1 syarat tertentu.",
        ["jumlah bersyarat", "total per kategori", "sumif", "jumlah jika"],
        [
            ArgSpec("range", "Kolom syarat yang dicek", "Contoh: A2:A50"),
            ArgSpec("criteria", "Syaratnya", "Contoh: \"Elektronik\" atau \">100\""),
            ArgSpec("sum_range", "Kolom angka yang dijumlahkan", "Contoh: C2:C50", optional=True),
        ],
        '=SUMIF(A2:A50, "Elektronik", C2:C50)',
    ),
    "SUMIFS": FunctionSpec(
        "SUMIFS", "Matematika & Rekap",
        "Menjumlahkan angka untuk baris yang memenuhi BANYAK syarat sekaligus.",
        ["jumlah banyak syarat", "total multi kriteria", "rekap", "sumifs"],
        [
            ArgSpec("sum_range", "Kolom angka yang dijumlahkan", "Contoh: D2:D50"),
            ArgSpec("criteria_range1", "Kolom syarat 1", "Contoh: A2:A50"),
            ArgSpec("criteria1", "Syarat 1", "Contoh: \"Jakarta\""),
            ArgSpec("criteria_range2", "Kolom syarat 2", "Contoh: B2:B50", optional=True),
            ArgSpec("criteria2", "Syarat 2", "Contoh: \"Lunas\"", optional=True),
        ],
        '=SUMIFS(D2:D50, A2:A50, "Jakarta", B2:B50, "Lunas")',
    ),
    "COUNT": FunctionSpec(
        "COUNT", "Matematika & Rekap",
        "Menghitung berapa banyak sel yang berisi ANGKA.",
        ["hitung angka", "banyak data angka", "count"],
        [ArgSpec("value1", "Rentang sel", "Contoh: B2:B50")],
        '=COUNT(B2:B50)',
    ),
    "COUNTA": FunctionSpec(
        "COUNTA", "Matematika & Rekap",
        "Menghitung berapa banyak sel yang TIDAK KOSONG (teks maupun angka).",
        ["hitung isi", "sel tidak kosong", "jumlah baris terisi", "counta"],
        [ArgSpec("value1", "Rentang sel", "Contoh: A2:A50")],
        '=COUNTA(A2:A50)',
    ),
    "COUNTIF": FunctionSpec(
        "COUNTIF", "Matematika & Rekap",
        "Menghitung berapa baris yang memenuhi 1 syarat tertentu.",
        ["hitung jumlah data", "berapa kali muncul", "frekuensi", "countif"],
        [
            ArgSpec("range", "Kolom yang dicek", "Contoh: B2:B50"),
            ArgSpec("criteria", "Syaratnya", "Contoh: \"Hadir\""),
        ],
        '=COUNTIF(B2:B50, "Hadir")',
    ),
    "COUNTIFS": FunctionSpec(
        "COUNTIFS", "Matematika & Rekap",
        "Menghitung berapa baris yang memenuhi BANYAK syarat sekaligus.",
        ["hitung banyak syarat", "countifs"],
        [
            ArgSpec("criteria_range1", "Kolom syarat 1", "Contoh: A2:A50"),
            ArgSpec("criteria1", "Syarat 1", "Contoh: \"IT\""),
            ArgSpec("criteria_range2", "Kolom syarat 2", "Contoh: B2:B50"),
            ArgSpec("criteria2", "Syarat 2", "Contoh: \"Hadir\""),
        ],
        '=COUNTIFS(A2:A50, "IT", B2:B50, "Hadir")',
    ),
    "AVERAGE": FunctionSpec(
        "AVERAGE", "Matematika & Rekap",
        "Menghitung nilai rata-rata dari sekumpulan angka.",
        ["rata-rata", "mean", "average"],
        [ArgSpec("number1", "Rentang angka", "Contoh: C2:C20")],
        '=AVERAGE(C2:C20)',
    ),
    "AVERAGEIF": FunctionSpec(
        "AVERAGEIF", "Matematika & Rekap",
        "Menghitung rata-rata khusus untuk baris yang memenuhi 1 syarat.",
        ["rata-rata bersyarat", "averageif"],
        [
            ArgSpec("range", "Kolom syarat", "Contoh: A2:A50"),
            ArgSpec("criteria", "Syarat", "Contoh: \"A\""),
            ArgSpec("average_range", "Kolom angka", "Contoh: C2:C50", optional=True),
        ],
        '=AVERAGEIF(A2:A50, "A", C2:C50)',
    ),
    "MAX": FunctionSpec(
        "MAX", "Matematika & Rekap",
        "Mencari nilai paling besar (maksimum).",
        ["terbesar", "maksimum", "paling tinggi", "max"],
        [ArgSpec("number1", "Rentang angka", "Contoh: C2:C50")],
        '=MAX(C2:C50)',
    ),
    "MIN": FunctionSpec(
        "MIN", "Matematika & Rekap",
        "Mencari nilai paling kecil (minimum).",
        ["terkecil", "minimum", "paling rendah", "min"],
        [ArgSpec("number1", "Rentang angka", "Contoh: C2:C50")],
        '=MIN(C2:C50)',
    ),
    "ROUND": FunctionSpec(
        "ROUND", "Matematika & Rekap",
        "Membulatkan angka ke jumlah desimal tertentu (pembulatan normal).",
        ["bulatkan", "pembulatan", "desimal", "round"],
        [
            ArgSpec("number", "Angka / rumus", "Contoh: C2"),
            ArgSpec("num_digits", "Jumlah angka di belakang koma (0 = bulat)", "Contoh: 0 atau 2"),
        ],
        '=ROUND(C2, 0)',
    ),
    "ROUNDUP": FunctionSpec(
        "ROUNDUP", "Matematika & Rekap",
        "Membulatkan angka selalu ke ATAS.",
        ["bulatkan ke atas", "roundup"],
        [ArgSpec("number", "Angka", "Contoh: C2"), ArgSpec("num_digits", "Digit desimal", "Contoh: 0")],
        '=ROUNDUP(C2, 0)',
    ),
    "ROUNDDOWN": FunctionSpec(
        "ROUNDDOWN", "Matematika & Rekap",
        "Membulatkan angka selalu ke BAWAH (memotong desimal).",
        ["bulatkan ke bawah", "rounddown"],
        [ArgSpec("number", "Angka", "Contoh: C2"), ArgSpec("num_digits", "Digit desimal", "Contoh: 0")],
        '=ROUNDDOWN(C2, 0)',
    ),
    "ABS": FunctionSpec(
        "ABS", "Matematika & Rekap",
        "Mengubah angka negatif menjadi positif (nilai absolut).",
        ["positif", "absolut", "selisih positif", "abs"],
        [ArgSpec("number", "Angka", "Contoh: A2-B2")],
        '=ABS(A2-B2)',
    ),
    "MOD": FunctionSpec(
        "MOD", "Matematika & Rekap",
        "Mengambil SISA hasil bagi (contoh: cek ganjil/genap).",
        ["sisa bagi", "modulo", "ganjil genap", "mod"],
        [ArgSpec("number", "Angka yang dibagi", "Contoh: A2"), ArgSpec("divisor", "Pembagi", "Contoh: 2")],
        '=MOD(A2, 2)',
    ),
    "SUMPRODUCT": FunctionSpec(
        "SUMPRODUCT", "Matematika & Rekap",
        "Mengalikan pasangan kolom baris-per-baris lalu menjumlahkan totalnya (misal Qty × Harga tanpa kolom bantu).",
        ["kali lalu jumlah", "total harga tanpa kolom bantu", "sumproduct", "bobot"],
        [
            ArgSpec("array1", "Kolom 1 (misal Qty)", "Contoh: B2:B20"),
            ArgSpec("array2", "Kolom 2 (misal Harga)", "Contoh: C2:C20"),
        ],
        '=SUMPRODUCT(B2:B20, C2:C20)',
    ),
    "LEFT": FunctionSpec(
        "LEFT", "Teks",
        "Mengambil sekian karakter dari sebelah KIRI teks.",
        ["ambil kiri", "potong awal teks", "kode depan", "left"],
        [ArgSpec("text", "Sel teks", "Contoh: A2"), ArgSpec("num_chars", "Jumlah huruf", "Contoh: 3")],
        '=LEFT(A2, 3)',
    ),
    "RIGHT": FunctionSpec(
        "RIGHT", "Teks",
        "Mengambil sekian karakter dari sebelah KANAN teks.",
        ["ambil kanan", "potong akhir teks", "ekstensi", "right"],
        [ArgSpec("text", "Sel teks", "Contoh: A2"), ArgSpec("num_chars", "Jumlah huruf", "Contoh: 4")],
        '=RIGHT(A2, 4)',
    ),
    "MID": FunctionSpec(
        "MID", "Teks",
        "Mengambil sebagian teks mulai dari posisi tengah ke-N sebanyak M karakter.",
        ["ambil tengah", "potong teks", "ekstrak kode", "mid"],
        [
            ArgSpec("text", "Sel teks", "Contoh: A2"),
            ArgSpec("start_num", "Mulai dari huruf ke-", "Contoh: 4"),
            ArgSpec("num_chars", "Panjang huruf diambil", "Contoh: 2"),
        ],
        '=MID(A2, 4, 2)',
    ),
    "LEN": FunctionSpec(
        "LEN", "Teks",
        "Menghitung panjang jumlah karakter dalam sebuah teks.",
        ["panjang teks", "jumlah huruf", "len"],
        [ArgSpec("text", "Sel teks", "Contoh: A2")],
        '=LEN(A2)',
    ),
    "TRIM": FunctionSpec(
        "TRIM", "Teks",
        "Menghapus spasi berlebih di awal, akhir, dan spasi ganda di tengah teks.",
        ["hapus spasi", "rapikan teks", "spasi berlebih", "trim"],
        [ArgSpec("text", "Sel teks", "Contoh: A2")],
        '=TRIM(A2)',
    ),
    "TEXTJOIN": FunctionSpec(
        "TEXTJOIN", "Teks",
        "Menggabungkan banyak sel dengan pemisah (misal koma) dan melewati sel kosong.",
        ["gabung teks", "pemisah koma", "join", "textjoin"],
        [
            ArgSpec("delimiter", "Pemisah", "Contoh: \", \""),
            ArgSpec("ignore_empty", "TRUE (abaikan kosong) / FALSE", "TRUE"),
            ArgSpec("text1", "Rentang sel", "Contoh: A2:A10"),
        ],
        '=TEXTJOIN(", ", TRUE, A2:A10)',
    ),
    "CONCAT": FunctionSpec(
        "CONCAT", "Teks",
        "Menggabungkan beberapa teks atau rentang menjadi satu string.",
        ["gabung teks", "sambung kata", "concat"],
        [ArgSpec("text1", "Teks / sel 1", "Contoh: A2"), ArgSpec("text2", "Teks / sel 2", "Contoh: \" - \" & B2")],
        '=CONCAT(A2, " - ", B2)',
    ),
    "SUBSTITUTE": FunctionSpec(
        "SUBSTITUTE", "Teks",
        "Mengganti kata/karakter tertentu dalam teks dengan teks baru.",
        ["ganti teks", "replace", "hapus karakter", "substitute"],
        [
            ArgSpec("text", "Sel teks", "Contoh: A2"),
            ArgSpec("old_text", "Teks lama", "Contoh: \"-\""),
            ArgSpec("new_text", "Teks baru", "Contoh: \"\""),
        ],
        '=SUBSTITUTE(A2, "-", "")',
    ),
    "TEXT": FunctionSpec(
        "TEXT", "Teks",
        "Mengubah angka atau tanggal menjadi teks berformat khusus (misal Rupiah / nama bulan).",
        ["format tanggal", "format angka", "ubah jadi teks", "text"],
        [ArgSpec("value", "Sel angka/tanggal", "Contoh: A2"), ArgSpec("format_text", "Pola format", "Contoh: \"dd mmmm yyyy\"")],
        '=TEXT(A2, "dd mmmm yyyy")',
    ),
    "UPPER": FunctionSpec("UPPER", "Teks", "Mengubah seluruh huruf menjadi KAPITAL.", ["kapital", "huruf besar", "upper"], [ArgSpec("text", "Sel teks", "Contoh: A2")], '=UPPER(A2)'),
    "LOWER": FunctionSpec("LOWER", "Teks", "Mengubah seluruh huruf menjadi huruf kecil.", ["huruf kecil", "lowercase", "lower"], [ArgSpec("text", "Sel teks", "Contoh: A2")], '=LOWER(A2)'),
    "PROPER": FunctionSpec("PROPER", "Teks", "Mengubah huruf pertama setiap kata menjadi Kapital (Title Case).", ["title case", "huruf depan besar", "proper"], [ArgSpec("text", "Sel teks", "Contoh: A2")], '=PROPER(A2)'),
    "FIND": FunctionSpec("FIND", "Teks", "Mencari posisi karakter dalam teks (peka huruf besar/kecil).", ["cari posisi huruf", "find"], [ArgSpec("find_text", "Teks dicari", "Contoh: \"@\""), ArgSpec("within_text", "Di dalam sel", "Contoh: A2")], '=FIND("@", A2)'),
    "SEARCH": FunctionSpec("SEARCH", "Teks", "Mencari posisi teks (TIDAK peka huruf besar/kecil).", ["cari posisi kata", "search"], [ArgSpec("find_text", "Teks dicari", "Contoh: \"promo\""), ArgSpec("within_text", "Di dalam sel", "Contoh: A2")], '=SEARCH("promo", A2)'),
    "TODAY": FunctionSpec("TODAY", "Tanggal & Waktu", "Menghasilkan tanggal hari ini secara otomatis.", ["hari ini", "tanggal sekarang", "today"], [], '=TODAY()'),
    "NOW": FunctionSpec("NOW", "Tanggal & Waktu", "Menghasilkan tanggal dan jam saat ini secara otomatis.", ["jam sekarang", "waktu saat ini", "now"], [], '=NOW()'),
    "DATEDIF": FunctionSpec(
        "DATEDIF", "Tanggal & Waktu",
        "Menghitung selisih antara dua tanggal dalam satuan tahun (\"Y\"), bulan (\"M\"), atau hari (\"D\").",
        ["selisih tanggal", "hitung umur", "masa kerja", "berapa hari", "datedif"],
        [
            ArgSpec("start_date", "Tanggal awal", "Contoh: A2"),
            ArgSpec("end_date", "Tanggal akhir", "Contoh: TODAY()"),
            ArgSpec("unit", "\"Y\" (tahun), \"M\" (bulan), \"D\" (hari)", "Contoh: \"Y\""),
        ],
        '=DATEDIF(A2, TODAY(), "Y")',
    ),
    "EOMONTH": FunctionSpec(
        "EOMONTH", "Tanggal & Waktu",
        "Mencari tanggal hari terakhir di bulan tertentu (+N bulan ke depan/belakang).",
        ["akhir bulan", "jatuh tempo", "eomonth"],
        [ArgSpec("start_date", "Tanggal awal", "Contoh: A2"), ArgSpec("months", "Selisih bulan (0 = bulan ini)", "Contoh: 0")],
        '=EOMONTH(A2, 0)',
    ),
    "NETWORKDAYS": FunctionSpec(
        "NETWORKDAYS", "Tanggal & Waktu",
        "Menghitung jumlah HARI KERJA (Senin–Jumat) di antara dua tanggal.",
        ["hari kerja", "selisih hari kerja", "networkdays"],
        [
            ArgSpec("start_date", "Tanggal mulai", "Contoh: A2"),
            ArgSpec("end_date", "Tanggal selesai", "Contoh: B2"),
            ArgSpec("holidays", "Rentang tanggal merah (opsional)", "Contoh: H2:H10", optional=True),
        ],
        '=NETWORKDAYS(A2, B2)',
    ),
    "YEAR": FunctionSpec("YEAR", "Tanggal & Waktu", "Mengambil angka TAHUN dari sebuah tanggal.", ["ambil tahun", "year"], [ArgSpec("serial_number", "Sel tanggal", "Contoh: A2")], '=YEAR(A2)'),
    "MONTH": FunctionSpec("MONTH", "Tanggal & Waktu", "Mengambil angka BULAN (1-12) dari sebuah tanggal.", ["ambil bulan", "month"], [ArgSpec("serial_number", "Sel tanggal", "Contoh: A2")], '=MONTH(A2)'),
    "DAY": FunctionSpec("DAY", "Tanggal & Waktu", "Mengambil angka TANGGAL/hari (1-31) dari sebuah tanggal.", ["ambil tanggal", "day"], [ArgSpec("serial_number", "Sel tanggal", "Contoh: A2")], '=DAY(A2)'),
    "PMT": FunctionSpec(
        "PMT", "Keuangan",
        "Menghitung cicilan/angsuran tetap per periode untuk pinjaman berbunga.",
        ["cicilan", "angsuran", "kredit", "pinjaman", "bunga", "pmt"],
        [
            ArgSpec("rate", "Bunga per periode (bunga tahunan / 12)", "Contoh: 12%/12"),
            ArgSpec("nper", "Total jumlah cicilan (bulan)", "Contoh: 24"),
            ArgSpec("pv", "Pokok pinjaman", "Contoh: 50000000"),
        ],
        '=-PMT(12%/12, 24, 50000000)',
    ),
    "NPV": FunctionSpec(
        "NPV", "Keuangan",
        "Menghitung Net Present Value dari arus kas masa depan dengan tingkat diskonto tertentu.",
        ["npv", "investasi", "nilai sekarang"],
        [ArgSpec("rate", "Tingkat diskonto", "Contoh: 10%"), ArgSpec("value1", "Rentang arus kas", "Contoh: B2:B6")],
        '=NPV(10%, B2:B6)',
    ),
    "IRR": FunctionSpec(
        "IRR", "Keuangan",
        "Menghitung Internal Rate of Return (persentase imbal hasil investasi).",
        ["irr", "imbal hasil", "roi"],
        [ArgSpec("values", "Rentang arus kas (harus ada negatif & positif)", "Contoh: B1:B6")],
        '=IRR(B1:B6)',
    ),
    # ---- Excel 2024 Dynamic Arrays, Modern Text & Regex ----
    "UNIQUE": FunctionSpec(
        "UNIQUE", "Dynamic Array (2024)",
        "Mengambil daftar nilai unik tanpa duplikat secara otomatis (spill ke sel bawah).",
        ["unik", "unique", "tanpa duplikat", "daftar kategori"],
        [ArgSpec("array", "Rentang kolom/tabel", "Contoh: E2:E5")],
        '=UNIQUE(E2:E5)',
    ),
    "SORT": FunctionSpec(
        "SORT", "Dynamic Array (2024)",
        "Mengurutkan tabel atau kolom secara dinamis tanpa mengubah sumber data.",
        ["urutkan", "sort", "ranking", "dinamis"],
        [
            ArgSpec("array", "Rentang data", "Contoh: A2:H5"),
            ArgSpec("sort_index", "Kolom patokan ke-N", "Contoh: 8", optional=True, default_val="1"),
            ArgSpec("sort_order", "Urutan (1=Naik, -1=Turun)", "Contoh: -1", optional=True, default_val="1"),
        ],
        '=SORT(A2:H5, 8, -1)',
    ),
    "FILTER": FunctionSpec(
        "FILTER", "Dynamic Array (2024)",
        "Menyaring baris tabel secara otomatis sesuai syarat tertentu (spill dinamis).",
        ["saring", "filter", "tampilkan hanya", "kriteria"],
        [
            ArgSpec("array", "Rentang tabel", "Contoh: A2:H5"),
            ArgSpec("include", "Syarat logika", "Contoh: E2:E5=\"VIP\""),
            ArgSpec("if_empty", "Teks jika kosong", "Contoh: \"Tidak ada\"", optional=True, default_val="\"Kosong\""),
        ],
        '=FILTER(A2:H5, E2:E5="VIP", "Kosong")',
    ),
    "SEQUENCE": FunctionSpec(
        "SEQUENCE", "Dynamic Array (2024)",
        "Membuat daftar nomor urut otomatis dalam baris dan kolom.",
        ["nomor urut", "sequence", "angka berurutan"],
        [
            ArgSpec("rows", "Jumlah baris", "Contoh: 10"),
            ArgSpec("cols", "Jumlah kolom", "Contoh: 1", optional=True, default_val="1"),
            ArgSpec("start", "Mulai dari angka", "Contoh: 1", optional=True, default_val="1"),
            ArgSpec("step", "Selisih tiap angka", "Contoh: 1", optional=True, default_val="1"),
        ],
        '=SEQUENCE(10, 1, 1, 1)',
    ),
    "TEXTSPLIT": FunctionSpec(
        "TEXTSPLIT", "Teks (2024)",
        "Memecah teks menjadi beberapa kolom/baris berdasarkan pemisah.",
        ["pecah teks", "split", "pisahkan", "koma", "textsplit"],
        [
            ArgSpec("text", "Sel teks", "Contoh: A2"),
            ArgSpec("col_delimiter", "Pemisah kolom", "Contoh: \",\""),
        ],
        '=TEXTSPLIT(A2, ",")',
    ),
    "TEXTBEFORE": FunctionSpec(
        "TEXTBEFORE", "Teks (2024)",
        "Mengambil teks SEBELUM tanda pemisah tertentu.",
        ["sebelum", "textbefore", "potong awal"],
        [ArgSpec("text", "Sel teks", "Contoh: A2"), ArgSpec("delimiter", "Pemisah", "Contoh: \"-\"")],
        '=TEXTBEFORE(A2, "-")',
    ),
    "TEXTAFTER": FunctionSpec(
        "TEXTAFTER", "Teks (2024)",
        "Mengambil teks SETELAH tanda pemisah tertentu.",
        ["setelah", "sesudah", "textafter", "potong akhir"],
        [ArgSpec("text", "Sel teks", "Contoh: A2"), ArgSpec("delimiter", "Pemisah", "Contoh: \"-\"")],
        '=TEXTAFTER(A2, "-")',
    ),
    "MAXIFS": FunctionSpec(
        "MAXIFS", "Rekap & Hitung",
        "Mencari nilai TERTINGGI dengan syarat kategori tertentu.",
        ["maxifs", "tertinggi jika", "maksimal syarat"],
        [
            ArgSpec("max_range", "Kolom nilai yang dicari maksimumnya", "Contoh: H2:H5"),
            ArgSpec("criteria_range1", "Kolom syarat", "Contoh: E2:E5"),
            ArgSpec("criteria1", "Syarat", "Contoh: \"VIP\""),
        ],
        '=MAXIFS(H2:H5, E2:E5, "VIP")',
    ),
    "MINIFS": FunctionSpec(
        "MINIFS", "Rekap & Hitung",
        "Mencari nilai TERENDAH dengan syarat kategori tertentu.",
        ["minifs", "terendah jika", "minimal syarat"],
        [
            ArgSpec("min_range", "Kolom nilai", "Contoh: H2:H5"),
            ArgSpec("criteria_range1", "Kolom syarat", "Contoh: E2:E5"),
            ArgSpec("criteria1", "Syarat", "Contoh: \"VIP\""),
        ],
        '=MINIFS(H2:H5, E2:E5, "VIP")',
    ),
    "LET": FunctionSpec(
        "LET", "Logika (2024)",
        "Menyimpan hasil sementara ke dalam nama variabel agar rumus kompleks lebih cepat dan rapi.",
        ["variabel", "let", "simpan sementara"],
        [
            ArgSpec("name1", "Nama variabel", "Contoh: x"),
            ArgSpec("value1", "Nilai/rumus variabel", "Contoh: SUM(F2:F5)"),
            ArgSpec("calculation", "Rumus akhir memakai variabel", "Contoh: x*0.11"),
        ],
        '=LET(x, SUM(F2:F5), x*0.11)',
    ),
    "REGEXTEST": FunctionSpec(
        "REGEXTEST", "Teks (2024)",
        "Mengecek apakah teks cocok dengan pola Regular Expression (Regex).",
        ["regex", "pola", "validasi email", "regextest"],
        [ArgSpec("text", "Sel teks", "Contoh: A2"), ArgSpec("pattern", "Pola regex", "Contoh: \"^[A-Z]\\d+$\"")],
        '=REGEXTEST(A2, "^P\\d+$")',
    ),
    "REGEXEXTRACT": FunctionSpec(
        "REGEXEXTRACT", "Teks (2024)",
        "Mengekstrak potongan teks yang cocok dengan pola Regex.",
        ["ekstrak", "regex", "ambil angka", "regexextract"],
        [ArgSpec("text", "Sel teks", "Contoh: A2"), ArgSpec("pattern", "Pola regex", "Contoh: \"\\d+\"")],
        '=REGEXEXTRACT(A2, "\\d+")',
    ),
    "SUBTOTAL": FunctionSpec(
        "SUBTOTAL", "Rekap & Hitung",
        "Menghitung SUM/AVERAGE/COUNT/MAX/MIN yang otomatis mengabaikan baris tersembunyi hasil Filter.",
        ["subtotal", "filter", "terlihat", "visible", "rekap"],
        [
            ArgSpec("function_num", "Kode fungsi (9=SUM, 1=AVERAGE, 2=COUNT, 3=COUNTA, 4=MAX, 5=MIN)", "Contoh: 9"),
            ArgSpec("ref1", "Rentang data yang dihitung", "Contoh: H2:H100"),
        ],
        '=SUBTOTAL(9, H2:H100)',
    ),
    "AGGREGATE": FunctionSpec(
        "AGGREGATE", "Rekap & Hitung",
        "Menghitung agregasi fleksibel dengan opsi melewati baris tersembunyi dan nilai error.",
        ["aggregate", "abaikan error", "filter", "rekap"],
        [
            ArgSpec("function_num", "Kode fungsi (9=SUM, 1=AVERAGE, 14=LARGE, 15=SMALL)", "Contoh: 9"),
            ArgSpec("options", "Opsi abaikan (5=tersembunyi, 6=error, 7=keduanya)", "Contoh: 7"),
            ArgSpec("ref1", "Rentang data", "Contoh: H2:H100"),
            ArgSpec("k", "Peringkat k (khusus LARGE/SMALL)", "Contoh: 1", optional=True),
        ],
        '=AGGREGATE(9, 7, H2:H100)',
    ),
    "XNPV": FunctionSpec(
        "XNPV", "Keuangan",
        "Menghitung Net Present Value untuk jadwal arus kas dengan tanggal tidak beraturan.",
        ["xnpv", "npv", "tanggal", "valuasi", "investasi"],
        [
            ArgSpec("rate", "Suku bunga diskonto tahunan", "Contoh: 0.12"),
            ArgSpec("values", "Rentang arus kas (awal negatif)", "Contoh: B2:B6"),
            ArgSpec("dates", "Rentang tanggal arus kas", "Contoh: A2:A6"),
        ],
        '=XNPV(0.12, B2:B6, A2:A6)',
    ),
    "XIRR": FunctionSpec(
        "XIRR", "Keuangan",
        "Menghitung Internal Rate of Return (IRR tahunan) berdasarkan tanggal pasti setiap arus kas.",
        ["xirr", "irr", "return", "tanggal", "investasi"],
        [
            ArgSpec("values", "Rentang arus kas (harus ada + dan -)", "Contoh: B2:B6"),
            ArgSpec("dates", "Rentang tanggal arus kas", "Contoh: A2:A6"),
            ArgSpec("guess", "Tebakan awal rate (opsional)", "0.1", optional=True, default_val="0.1"),
        ],
        '=XIRR(B2:B6, A2:A6)',
    ),
    "RATE": FunctionSpec(
        "RATE", "Keuangan",
        "Menghitung suku bunga per periode dari pinjaman/anuitas.",
        ["rate", "suku bunga", "kredit", "pinjaman"],
        [
            ArgSpec("nper", "Jumlah total periode cicilan", "Contoh: 24"),
            ArgSpec("pmt", "Cicilan per periode (negatif jika bayar)", "Contoh: -500000"),
            ArgSpec("pv", "Nilai pokok pinjaman saat ini", "Contoh: 10000000"),
        ],
        '=RATE(24, -500000, 10000000)',
    ),
    "NPER": FunctionSpec(
        "NPER", "Keuangan",
        "Menghitung jumlah periode (tenor) untuk melunasi pinjaman atau mencapai target investasi.",
        ["nper", "tenor", "lama cicilan", "pinjaman"],
        [
            ArgSpec("rate", "Suku bunga per periode", "Contoh: 0.01"),
            ArgSpec("pmt", "Cicilan per periode", "Contoh: -500000"),
            ArgSpec("pv", "Nilai awal / pokok pinjaman", "Contoh: 10000000"),
        ],
        '=NPER(0.01, -500000, 10000000)',
    ),
    "IPMT": FunctionSpec(
        "IPMT", "Keuangan",
        "Menghitung porsi BUNGA pada cicilan periode ke-N.",
        ["ipmt", "bunga cicilan", "amortisasi", "kredit"],
        [
            ArgSpec("rate", "Suku bunga per periode", "Contoh: 0.01"),
            ArgSpec("per", "Periode ke-N yang dicek", "Contoh: 1"),
            ArgSpec("nper", "Total periode", "Contoh: 12"),
            ArgSpec("pv", "Pokok pinjaman", "Contoh: 12000000"),
        ],
        '=IPMT(0.01, 1, 12, 12000000)',
    ),
    "PPMT": FunctionSpec(
        "PPMT", "Keuangan",
        "Menghitung porsi POKOK pada cicilan periode ke-N.",
        ["ppmt", "pokok cicilan", "amortisasi", "kredit"],
        [
            ArgSpec("rate", "Suku bunga per periode", "Contoh: 0.01"),
            ArgSpec("per", "Periode ke-N yang dicek", "Contoh: 1"),
            ArgSpec("nper", "Total periode", "Contoh: 12"),
            ArgSpec("pv", "Pokok pinjaman", "Contoh: 12000000"),
        ],
        '=PPMT(0.01, 1, 12, 12000000)',
    ),
    "WRAPROWS": FunctionSpec(
        "WRAPROWS", "Dynamic Array",
        "Membungkus daftar 1D menjadi tabel beberapa baris berdasarkan jumlah kolom maksimum.",
        ["wraprows", "reshape", "baris", "tabel"],
        [
            ArgSpec("vector", "Daftar 1 dimensi", "Contoh: A1:A12"),
            ArgSpec("wrap_count", "Jumlah sel per baris", "Contoh: 3"),
        ],
        '=WRAPROWS(A1:A12, 3, "")',
    ),
    "WRAPCOLS": FunctionSpec(
        "WRAPCOLS", "Dynamic Array",
        "Membungkus daftar 1D menjadi tabel beberapa kolom berdasarkan jumlah baris maksimum.",
        ["wrapcols", "reshape", "kolom", "tabel"],
        [
            ArgSpec("vector", "Daftar 1 dimensi", "Contoh: A1:A12"),
            ArgSpec("wrap_count", "Jumlah sel per kolom", "Contoh: 4"),
        ],
        '=WRAPCOLS(A1:A12, 4, "")',
    ),
    "WORKDAY": FunctionSpec(
        "WORKDAY", "Tanggal & Waktu",
        "Menghitung tanggal jatuh tempo setelah N hari kerja (melewati Sabtu-Minggu & hari libur).",
        ["workday", "hari kerja", "jatuh tempo", "deadline"],
        [
            ArgSpec("start_date", "Tanggal mulai", "Contoh: A2"),
            ArgSpec("days", "Jumlah hari kerja (+/-)", "Contoh: 5"),
        ],
        '=WORKDAY(A2, 5)',
    ),
    "DAYS": FunctionSpec(
        "DAYS", "Tanggal & Waktu",
        "Menghitung selisih hari kalender antara dua tanggal.",
        ["days", "selisih hari", "tanggal"],
        [
            ArgSpec("end_date", "Tanggal akhir", "Contoh: B2"),
            ArgSpec("start_date", "Tanggal awal", "Contoh: A2"),
        ],
        '=DAYS(B2, A2)',
    ),
    "ISOWEEKNUM": FunctionSpec(
        "ISOWEEKNUM", "Tanggal & Waktu",
        "Mengambil nomor minggu ISO (1–53) dari tanggal untuk laporan mingguan.",
        ["minggu", "weeknum", "isoweeknum", "mingguan"],
        [ArgSpec("date", "Sel tanggal", "Contoh: A2")],
        '=ISOWEEKNUM(A2)',
    ),
    "SLN": FunctionSpec(
        "SLN", "Keuangan",
        "Menghitung beban penyusutan/depresiasi garis lurus aset per periode.",
        ["sln", "penyusutan", "depresiasi", "aset"],
        [
            ArgSpec("cost", "Harga perolehan aset", "Contoh: 120000000"),
            ArgSpec("salvage", "Nilai sisa akhir", "Contoh: 20000000"),
            ArgSpec("life", "Umur ekonomis (tahun/bulan)", "Contoh: 5"),
        ],
        '=SLN(120000000, 20000000, 5)',
    ),
    "CLEAN": FunctionSpec(
        "CLEAN", "Teks",
        "Menghapus karakter kontrol non-cetak (ASCII < 32) dari hasil ekspor ERP/web.",
        ["clean", "karakter aneh", "bersihkan teks"],
        [ArgSpec("text", "Sel teks", "Contoh: A2")],
        '=CLEAN(A2)',
    ),
    "EXACT": FunctionSpec(
        "EXACT", "Teks",
        "Membandingkan dua teks secara case-sensitive (huruf besar/kecil harus sama persis).",
        ["exact", "bandingkan teks", "case sensitive"],
        [ArgSpec("text1", "Teks 1", "Contoh: A2"), ArgSpec("text2", "Teks 2", "Contoh: B2")],
        '=EXACT(A2, B2)',
    ),
    "SLOPE": FunctionSpec(
        "SLOPE", "Statistika",
        "Menghitung kemiringan garis regresi linear OLS (slope b) antara Y dan X.",
        ["slope", "regresi", "kemiringan", "ols"],
        [ArgSpec("known_ys", "Rentang Y", "Contoh: B2:B20"), ArgSpec("known_xs", "Rentang X", "Contoh: A2:A20")],
        '=SLOPE(B2:B20, A2:A20)',
    ),
    "INTERCEPT": FunctionSpec(
        "INTERCEPT", "Statistika",
        "Menghitung konstanta/intersep garis regresi linear OLS (a) saat X = 0.",
        ["intercept", "konstanta", "regresi"],
        [ArgSpec("known_ys", "Rentang Y", "Contoh: B2:B20"), ArgSpec("known_xs", "Rentang X", "Contoh: A2:A20")],
        '=INTERCEPT(B2:B20, A2:A20)',
    ),
    "RSQ": FunctionSpec(
        "RSQ", "Statistika",
        "Menghitung koefisien determinasi R-squared (R^2) dari korelasi Pearson kuadrat.",
        ["rsq", "r squared", "determinasi", "r2"],
        [ArgSpec("known_ys", "Rentang Y", "Contoh: B2:B20"), ArgSpec("known_xs", "Rentang X", "Contoh: A2:A20")],
        '=RSQ(B2:B20, A2:A20)',
    ),
    "FORECAST.LINEAR": FunctionSpec(
        "FORECAST.LINEAR", "Statistika",
        "Memprediksi nilai Y untuk titik X target menggunakan tren regresi linear historis.",
        ["forecast", "prediksi", "proyeksi", "tren"],
        [ArgSpec("x", "Titik X target", "Contoh: 13"), ArgSpec("known_ys", "Rentang Y", "Contoh: B2:B12"), ArgSpec("known_xs", "Rentang X", "Contoh: A2:A12")],
        '=FORECAST.LINEAR(13, B2:B12, A2:A12)',
    ),
    "LAMBDA": FunctionSpec(
        "LAMBDA", "Logika",
        "Mendefinisikan fungsi kustom yang dapat dipanggil ulang di sel atau Named Formula.",
        ["lambda", "fungsi kustom", "rekursif"],
        [ArgSpec("parameter", "Nama parameter", "Contoh: x"), ArgSpec("calculation", "Ekspresi hasil", "Contoh: x*1.11")],
        '=LAMBDA(x, x*1.11)(100000)',
    ),
    "MAP": FunctionSpec(
        "MAP", "Pencarian",
        "Menerapkan fungsi LAMBDA ke setiap elemen pada satu atau lebih array dan menghasilkan array baru.",
        ["map", "array", "lambda", "transform"],
        [ArgSpec("array", "Rentang array", "Contoh: A2:A10"), ArgSpec("lambda", "Fungsi LAMBDA", "Contoh: LAMBDA(x, x*1.1)")],
        '=MAP(A2:A10, LAMBDA(x, x*1.1))',
    ),
    "REDUCE": FunctionSpec(
        "REDUCE", "Pencarian",
        "Mengakumulasi elemen array menjadi satu nilai akhir menggunakan LAMBDA(acc, val).",
        ["reduce", "akumulasi", "fold"],
        [ArgSpec("initial", "Nilai awal", "Contoh: 0"), ArgSpec("array", "Rentang array", "Contoh: A2:A10"), ArgSpec("lambda", "LAMBDA(acc, v)", "Contoh: LAMBDA(a,b, a+b)")],
        '=REDUCE(0, A2:A10, LAMBDA(a, b, a+b))',
    ),
    "SCAN": FunctionSpec(
        "SCAN", "Pencarian",
        "Menghasilkan running total / array nilai akumulator di setiap langkah menggunakan LAMBDA.",
        ["scan", "running total", "kumulatif"],
        [ArgSpec("initial", "Nilai awal", "Contoh: 0"), ArgSpec("array", "Rentang array", "Contoh: A2:A10"), ArgSpec("lambda", "LAMBDA(acc, v)", "Contoh: LAMBDA(a,b, a+b)")],
        '=SCAN(0, A2:A10, LAMBDA(a, b, a+b))',
    ),
    "BYROW": FunctionSpec(
        "BYROW", "Pencarian",
        "Menerapkan fungsi LAMBDA ke setiap baris array dan mengembalikan satu nilai per baris.",
        ["byrow", "per baris", "lambda"],
        [ArgSpec("array", "Rentang tabel", "Contoh: B2:E10"), ArgSpec("lambda", "LAMBDA(row)", "Contoh: LAMBDA(r, SUM(r))")],
        '=BYROW(B2:E10, LAMBDA(r, SUM(r)))',
    ),
    "BYCOL": FunctionSpec(
        "BYCOL", "Pencarian",
        "Menerapkan fungsi LAMBDA ke setiap kolom array dan mengembalikan satu nilai per kolom.",
        ["bycol", "per kolom", "lambda"],
        [ArgSpec("array", "Rentang tabel", "Contoh: B2:E10"), ArgSpec("lambda", "LAMBDA(col)", "Contoh: LAMBDA(c, AVERAGE(c))")],
        '=BYCOL(B2:E10, LAMBDA(c, AVERAGE(c)))',
    ),
    "MAKEARRAY": FunctionSpec(
        "MAKEARRAY", "Matematika",
        "Membuat matriks dinamis berukuran rows x cols dengan rumus LAMBDA(r, c).",
        ["makearray", "matriks", "dinamis"],
        [ArgSpec("rows", "Jumlah baris", "Contoh: 5"), ArgSpec("cols", "Jumlah kolom", "Contoh: 5"), ArgSpec("lambda", "LAMBDA(r, c)", "Contoh: LAMBDA(r,c, r*c)")],
        '=MAKEARRAY(5, 5, LAMBDA(r, c, r*c))',
    ),
    "ISOMITTED": FunctionSpec(
        "ISOMITTED", "Logika",
        "Memeriksa apakah parameter opsional pada LAMBDA tidak diisi saat dipanggil.",
        ["isomitted", "opsional", "lambda"],
        [ArgSpec("argument", "Nama parameter", "Contoh: bonus")],
        '=LAMBDA(x, y, x + IF(ISOMITTED(y), 0, y))(10)',
    ),
    "SORTBY": FunctionSpec(
        "SORTBY", "Pencarian",
        "Mengurutkan tabel atau rentang berdasarkan nilai di satu atau beberapa kolom kunci lain.",
        ["sortby", "urutkan", "multi kolom"],
        [ArgSpec("array", "Rentang data", "Contoh: A2:D20"), ArgSpec("by_array", "Kolom pengurut", "Contoh: D2:D20"), ArgSpec("order", "1 naik / -1 turun", "Contoh: -1")],
        '=SORTBY(A2:D20, D2:D20, -1)',
    ),
    "TRANSPOSE": FunctionSpec(
        "TRANSPOSE", "Pencarian",
        "Membalik orientasi rentang sel dari baris menjadi kolom dan sebaliknya.",
        ["transpose", "putar tabel", "baris ke kolom"],
        [ArgSpec("array", "Rentang asal", "Contoh: A1:D5")],
        '=TRANSPOSE(A1:D5)',
    ),
    "EXPAND": FunctionSpec(
        "EXPAND", "Pencarian",
        "Memperbesar ukuran array dinamis hingga dimensi target dengan nilai pengisi opsional.",
        ["expand", "perluas array", "pad"],
        [ArgSpec("array", "Rentang array", "Contoh: A2:B5"), ArgSpec("rows", "Target baris", "Contoh: 10"), ArgSpec("cols", "Target kolom", "Contoh: 3")],
        '=EXPAND(A2:B5, 10, 3, 0)',
    ),
    "RANDARRAY": FunctionSpec(
        "RANDARRAY", "Matematika",
        "Menghasilkan array angka acak berukuran rows x cols dalam rentang min sampai max.",
        ["randarray", "acak", "simulasi"],
        [ArgSpec("rows", "Jumlah baris", "Contoh: 10"), ArgSpec("cols", "Jumlah kolom", "Contoh: 2"), ArgSpec("min", "Minimum", "Contoh: 1"), ArgSpec("max", "Maksimum", "Contoh: 100"), ArgSpec("whole", "TRUE bulat", "Contoh: TRUE")],
        '=RANDARRAY(10, 2, 1, 100, TRUE)',
    ),
    "RANDBETWEEN": FunctionSpec(
        "RANDBETWEEN", "Matematika",
        "Menghasilkan bilangan bulat acak antara batas bawah dan batas atas secara inklusif.",
        ["randbetween", "acak", "integer"],
        [ArgSpec("bottom", "Batas bawah", "Contoh: 1"), ArgSpec("top", "Batas atas", "Contoh: 100")],
        '=RANDBETWEEN(1, 100)',
    ),
    "GROUPBY": FunctionSpec(
        "GROUPBY", "Pencarian",
        "Mengelompokkan dan meringkas data per kategori secara dinamis seperti Pivot dalam satu rumus.",
        ["groupby", "ringkas", "agregasi", "pivot"],
        [ArgSpec("row_fields", "Kolom kategori", "Contoh: A2:A20"), ArgSpec("values", "Kolom angka", "Contoh: D2:D20"), ArgSpec("function", "SUM/AVERAGE/COUNT", "Contoh: \"SUM\"")],
        '=GROUPBY(A2:A20, D2:D20, "SUM")',
    ),
    "PIVOTBY": FunctionSpec(
        "PIVOTBY", "Pencarian",
        "Membuat ringkasan matriks 2D Pivot (Baris x Kolom x Agregasi) langsung dari satu rumus dinamis.",
        ["pivotby", "crosstab", "matriks", "pivot"],
        [ArgSpec("row_fields", "Kategori baris", "Contoh: A2:A20"), ArgSpec("col_fields", "Kategori kolom", "Contoh: B2:B20"), ArgSpec("values", "Kolom nilai", "Contoh: D2:D20"), ArgSpec("function", "SUM/AVERAGE/COUNT", "Contoh: \"SUM\"")],
        '=PIVOTBY(A2:A20, B2:B20, D2:D20, "SUM")',
    ),
}


# Resolver signature: (sheet_or_none, ref_str) -> readable label like "[Harga (C5) = 50000]"
RefResolver = Callable[[Optional[str], str], str]


def default_ref_resolver(sheet: Optional[str], ref: str) -> str:
    prefix = f"{sheet}!" if sheet else ""
    return f"[{prefix}{ref}]"


def _fmt_op(op: str) -> str:
    mapping = {
        "=": "sama dengan",
        "<>": "tidak sama dengan",
        ">": "lebih besar dari",
        "<": "lebih kecil dari",
        ">=": "lebih besar/sama dengan",
        "<=": "lebih kecil/sama dengan",
        "+": "+",
        "-": "-",
        "*": "×",
        "/": "÷",
        "^": "pangkat",
        "&": "digabung dengan",
    }
    return mapping.get(op, op)


def explain_ast_id(node: ASTNode, resolve_ref: RefResolver = default_ref_resolver) -> str:
    """Translates a parsed Excel AST into readable Indonesian logic."""
    if isinstance(node, LiteralNode):
        if node.kind == "string":
            return f'"{node.value}"'
        if node.kind == "bool":
            return "BENAR" if node.value == "TRUE" else "SALAH"
        return node.value

    if isinstance(node, RefNode):
        return resolve_ref(node.sheet, node.ref)

    if isinstance(node, UnaryOpNode):
        inner = explain_ast_id(node.operand, resolve_ref)
        if node.op == "%":
            return f"{inner}%"
        return f"({node.op}{inner})"

    if isinstance(node, BinaryOpNode):
        l = explain_ast_id(node.left, resolve_ref)
        r = explain_ast_id(node.right, resolve_ref)
        return f"({l} {_fmt_op(node.op)} {r})"

    if isinstance(node, FuncCallNode):
        fn = node.name.upper()
        args = [explain_ast_id(a, resolve_ref) for a in node.args]

        if fn == "IF":
            cond = args[0] if len(args) > 0 else "?"
            t_val = args[1] if len(args) > 1 else "?"
            f_val = args[2] if len(args) > 2 else "kosong"
            return f"JIKA {cond}, MAKA {t_val}, SELAIN ITU {f_val}"
        if fn == "IFS":
            parts = []
            for i in range(0, len(args) - 1, 2):
                parts.append(f"jika {args[i]} → {args[i+1]}")
            return "Pengecekan bertingkat: " + "; ".join(parts)
        if fn == "AND":
            return "SEMUA syarat terpenuhi (" + " DAN ".join(args) + ")"
        if fn == "OR":
            return "SALAH SATU terpenuhi (" + " ATAU ".join(args) + ")"
        if fn == "NOT" and args:
            return f"TIDAK ({args[0]})"
        if fn == "IFERROR" and len(args) >= 2:
            return f"Hitung {args[0]}; jika ERROR ganti dengan {args[1]}"
        if fn == "IFNA" and len(args) >= 2:
            return f"Hitung {args[0]}; jika #N/A ganti dengan {args[1]}"
        if fn == "XLOOKUP" and len(args) >= 3:
            nf = f", jika tak ketemu → {args[3]}" if len(args) > 3 else ""
            return f"Cari {args[0]} di {args[1]}, lalu ambil hasil sebaris dari {args[2]}{nf}"
        if fn == "VLOOKUP" and len(args) >= 3:
            mode = "persis" if (len(args) > 3 and args[3].upper() in ("SALAH", "FALSE", "0")) else "mendekati"
            return f"Cari {args[0]} pada kolom pertama tabel {args[1]}, ambil kolom ke-{args[2]} (cocok {mode})"
        if fn == "INDEX" and len(args) >= 2:
            col_txt = f", kolom ke-({args[2]})" if len(args) >= 3 else ""
            return f"Ambil isi dari rentang {args[0]} pada posisi baris ke-({args[1]}){col_txt}"
        if fn == "MATCH" and len(args) >= 2:
            return f"Cari posisi nomor urut {args[0]} di {args[1]}"
        if fn == "SUM":
            return f"Jumlahkan total dari ({', '.join(args)})"
        if fn == "SUMIF" and len(args) >= 2:
            target = args[2] if len(args) > 2 else args[0]
            return f"Jumlahkan {target} jika {args[0]} memenuhi {args[1]}"
        if fn == "SUMIFS" and len(args) >= 3:
            pairs = [f"{args[i]} = {args[i+1]}" for i in range(1, len(args) - 1, 2)]
            return f"Jumlahkan {args[0]} di mana " + " DAN ".join(pairs)
        if fn == "COUNTIF" and len(args) >= 2:
            return f"Hitung jumlah baris di {args[0]} yang memenuhi {args[1]}"
        if fn == "COUNTIFS" and len(args) >= 2:
            pairs = [f"{args[i]} = {args[i+1]}" for i in range(0, len(args) - 1, 2)]
            return "Hitung jumlah baris di mana " + " DAN ".join(pairs)
        if fn == "AVERAGE":
            return f"Rata-rata dari ({', '.join(args)})"
        if fn == "ROUND" and len(args) >= 2:
            return f"Bulatkan {args[0]} ke {args[1]} desimal"
        if fn == "PMT" and len(args) >= 3:
            return f"Hitung cicilan/periode (bunga={args[0]}, tenor={args[1]}, pokok={args[2]})"
        if fn == "DATEDIF" and len(args) >= 3:
            return f"Selisih tanggal dari {args[0]} ke {args[1]} dalam satuan {args[2]}"
        if fn == "UNIQUE" and args:
            return f"Ambil daftar nilai unik tanpa duplikat dari {args[0]}"
        if fn == "FILTER" and len(args) >= 2:
            return f"Saring baris dari {args[0]} di mana {args[1]}"
        if fn == "SORT" and args:
            return f"Urutkan data {args[0]} secara dinamis"
        if fn == "TEXTSPLIT" and len(args) >= 2:
            return f"Pecah teks {args[0]} menggunakan pemisah {args[1]}"
        if fn == "MAXIFS" and len(args) >= 3:
            pairs = [f"{args[i]} = {args[i+1]}" for i in range(1, len(args) - 1, 2)]
            return f"Nilai tertinggi dari {args[0]} di mana " + " DAN ".join(pairs)
        if fn == "MINIFS" and len(args) >= 3:
            pairs = [f"{args[i]} = {args[i+1]}" for i in range(1, len(args) - 1, 2)]
            return f"Nilai terendah dari {args[0]} di mana " + " DAN ".join(pairs)
        if fn == "LET" and len(args) >= 3:
            binds = [f"{args[i]} = {args[i+1]}" for i in range(0, len(args) - 1, 2)]
            return f"Tetapkan variabel ({'; '.join(binds)}), lalu hitung {args[-1]}"

        spec = FUNCTION_KB.get(fn)
        desc = f" ({spec.summary_id})" if spec else ""
        return f"{fn}({', '.join(args)}){desc}"

    return str(node)


def dissect_formula(formula: str, resolve_ref: RefResolver = default_ref_resolver) -> List[Dict[str, str]]:
    """Returns a hierarchical step-by-step dissection of every function call in a formula."""
    ast = parse_formula(formula)
    steps: List[Dict[str, str]] = []

    def walk(n: ASTNode, depth: int = 0) -> None:
        if isinstance(n, FuncCallNode):
            spec = FUNCTION_KB.get(n.name.upper())
            arg_details = []
            for idx, a in enumerate(n.args):
                arg_label = spec.args[idx].label_id if (spec and idx < len(spec.args)) else f"Argumen {idx + 1}"
                arg_details.append(f"• {arg_label}: {explain_ast_id(a, resolve_ref)}")
            steps.append({
                "depth": str(depth),
                "function": n.name.upper(),
                "summary": spec.summary_id if spec else "Fungsi Excel",
                "explanation": explain_ast_id(n, resolve_ref),
                "arguments": "\n".join(arg_details) if arg_details else "(tanpa argumen)",
            })
            for a in n.args:
                walk(a, depth + 1)
        elif isinstance(n, BinaryOpNode):
            walk(n.left, depth)
            walk(n.right, depth)
        elif isinstance(n, UnaryOpNode):
            walk(n.operand, depth)

    walk(ast, 0)
    return steps


def transpile_to_python(formula: str, var_mapper: Optional[Callable[[Optional[str], str], str]] = None) -> str:
    """Transpiles an Excel formula AST into clean, readable Python expression."""
    ast = parse_formula(formula)

    def map_ref(sheet: Optional[str], ref: str) -> str:
        if var_mapper:
            return var_mapper(sheet, ref)
        clean = ref.replace("$", "").replace(":", "_")
        return f"{sheet}_{clean}".lower() if sheet else f"cell_{clean}".lower()

    def emit(n: ASTNode) -> str:
        if isinstance(n, LiteralNode):
            if n.kind == "string":
                return repr(n.value)
            if n.kind == "bool":
                return "True" if n.value == "TRUE" else "False"
            if n.kind == "error":
                return f"ValueError({n.value!r})"
            return n.value
        if isinstance(n, RefNode):
            return map_ref(n.sheet, n.ref)
        if isinstance(n, UnaryOpNode):
            inner = emit(n.operand)
            return f"({inner} / 100.0)" if n.op == "%" else f"({n.op}{inner})"
        if isinstance(n, BinaryOpNode):
            l, r = emit(n.left), emit(n.right)
            if n.op == "=":
                return f"({l} == {r})"
            if n.op == "<>":
                return f"({l} != {r})"
            if n.op == "^":
                return f"({l} ** {r})"
            if n.op == "&":
                return f"(str({l}) + str({r}))"
            return f"({l} {n.op} {r})"
        if isinstance(n, FuncCallNode):
            fn = n.name.upper()
            a = [emit(x) for x in n.args]
            if fn == "IF":
                c = a[0] if len(a) > 0 else "False"
                t = a[1] if len(a) > 1 else "None"
                f = a[2] if len(a) > 2 else "None"
                return f"({t} if {c} else {f})"
            if fn == "AND":
                return "(" + " and ".join(a) + ")"
            if fn == "OR":
                return "(" + " or ".join(a) + ")"
            if fn == "NOT" and a:
                return f"(not {a[0]})"
            if fn == "IFERROR" and len(a) >= 2:
                return f"try_eval(lambda: {a[0]}, default={a[1]})"
            if fn == "SUM":
                return f"sum([{', '.join(a)}])"
            if fn == "AVERAGE":
                return f"(sum([{', '.join(a)}]) / max(len([{', '.join(a)}]), 1))"
            if fn == "MIN":
                return f"min({', '.join(a)})"
            if fn == "MAX":
                return f"max({', '.join(a)})"
            if fn == "ROUND" and len(a) >= 2:
                return f"round({a[0]}, int({a[1]}))"
            if fn == "ABS" and a:
                return f"abs({a[0]})"
            if fn == "LEN" and a:
                return f"len(str({a[0]}))"
            if fn == "TRIM" and a:
                return f"' '.join(str({a[0]}).split())"
            if fn == "UPPER" and a:
                return f"str({a[0]}).upper()"
            if fn == "LOWER" and a:
                return f"str({a[0]}).lower()"
            if fn == "LEFT" and len(a) >= 2:
                return f"str({a[0]})[:int({a[1]})]"
            if fn == "RIGHT" and len(a) >= 2:
                return f"('' if int({a[1]}) <= 0 else str({a[0]})[-int({a[1]}):])"
            if fn == "MID" and len(a) >= 3:
                return f"str({a[0]})[max(int({a[1]}) - 1, 0) : max(int({a[1]}) - 1, 0) + max(int({a[2]}), 0)]"
            return f"excel_{fn.lower()}({', '.join(a)})"
        return "None"

    return emit(ast)


def transpile_to_js(formula: str, var_mapper: Optional[Callable[[Optional[str], str], str]] = None) -> str:
    """Transpiles an Excel formula AST into clean JavaScript expression."""
    ast = parse_formula(formula)

    def map_ref(sheet: Optional[str], ref: str) -> str:
        if var_mapper:
            return var_mapper(sheet, ref)
        clean = ref.replace("$", "").replace(":", "_")
        return f"{sheet}_{clean}".lower() if sheet else f"cell_{clean}".lower()

    def emit(n: ASTNode) -> str:
        if isinstance(n, LiteralNode):
            if n.kind == "string":
                escaped = n.value.replace("\\", "\\\\").replace('"', '\\"')
                return f'"{escaped}"'
            if n.kind == "bool":
                return "true" if n.value == "TRUE" else "false"
            if n.kind == "error":
                esc_err = n.value.replace("\\", "\\\\").replace('"', '\\"')
                return f'(() => {{ throw new Error("{esc_err}"); }})()'
            return n.value
        if isinstance(n, RefNode):
            return map_ref(n.sheet, n.ref)
        if isinstance(n, UnaryOpNode):
            inner = emit(n.operand)
            return f"({inner} / 100)" if n.op == "%" else f"({n.op}{inner})"
        if isinstance(n, BinaryOpNode):
            l, r = emit(n.left), emit(n.right)
            if n.op == "=":
                return f"({l} === {r})"
            if n.op == "<>":
                return f"({l} !== {r})"
            if n.op == "^":
                return f"Math.pow({l}, {r})"
            if n.op == "&":
                return f"(String({l}) + String({r}))"
            return f"({l} {n.op} {r})"
        if isinstance(n, FuncCallNode):
            fn = n.name.upper()
            a = [emit(x) for x in n.args]
            if fn == "IF":
                c = a[0] if len(a) > 0 else "false"
                t = a[1] if len(a) > 1 else "null"
                f = a[2] if len(a) > 2 else "null"
                return f"({c} ? {t} : {f})"
            if fn == "AND":
                return "(" + " && ".join(a) + ")"
            if fn == "OR":
                return "(" + " || ".join(a) + ")"
            if fn == "NOT" and a:
                return f"(!{a[0]})"
            if fn == "IFERROR" and len(a) >= 2:
                return f"(() => {{ try {{ return {a[0]}; }} catch (e) {{ return {a[1]}; }} }})()"
            if fn == "SUM":
                return f"[{', '.join(a)}].flat().reduce((acc, v) => acc + (Number(v) || 0), 0)"
            if fn == "AVERAGE":
                return f"((arr => arr.length ? arr.reduce((acc, v) => acc + v, 0) / arr.length : 0)([{', '.join(a)}].flat().map(v => Number(v) || 0)))"
            if fn == "MIN":
                return f"Math.min(...[{', '.join(a)}].flat().map(v => Number(v)))"
            if fn == "MAX":
                return f"Math.max(...[{', '.join(a)}].flat().map(v => Number(v)))"
            if fn == "ROUND" and len(a) >= 2:
                return f"(Math.round((Number({a[0]}) + Number.EPSILON) * Math.pow(10, Number({a[1]}))) / Math.pow(10, Number({a[1]})))"
            if fn == "ABS" and a:
                return f"Math.abs({a[0]})"
            if fn == "LEN" and a:
                return f"String({a[0]}).length"
            if fn == "TRIM" and a:
                return f"String({a[0]}).trim().replace(/\\s+/g, ' ')"
            if fn == "UPPER" and a:
                return f"String({a[0]}).toUpperCase()"
            if fn == "LOWER" and a:
                return f"String({a[0]}).toLowerCase()"
            return f"excel_{fn.lower()}({', '.join(a)})"
        return "null"

    return emit(ast)
