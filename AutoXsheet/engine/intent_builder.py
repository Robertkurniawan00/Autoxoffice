"""
No-Memorization Intent Search & Guided Formula Builder.
Lets users search by plain Indonesian goal and assemble valid Excel formulas
using labeled form fields instead of memorizing syntax.
"""

from __future__ import annotations
from dataclasses import dataclass
from typing import List
from .formula_kb import FunctionSpec


@dataclass
class IntentTemplate:
    id: str
    title: str
    category: str
    description: str
    func_name: str
    keywords: List[str]


INTENT_TEMPLATES: List[IntentTemplate] = [
    IntentTemplate(
        "lookup_modern",
        "Ambil data dari tabel / sheet lain (XLOOKUP)",
        "Pencarian",
        "Cocok untuk mencocokkan ID/Kode barang dan mengambil Harga/Nama dari tabel referensi tanpa takut salah nomor kolom.",
        "XLOOKUP",
        ["cari", "ambil", "tabel", "vlookup", "xlookup", "cocokkan", "referensi", "sheet lain"],
    ),
    IntentTemplate(
        "lookup_classic",
        "Ambil data tabel berdasarkan kolom ke-N (VLOOKUP)",
        "Pencarian",
        "Versi klasik kompatibel dengan semua versi Excel lama.",
        "VLOOKUP",
        ["vlookup", "cari tabel", "kolom", "kode"],
    ),
    IntentTemplate(
        "if_decision",
        "Buat keputusan bersyarat (Jika A maka B, selain itu C)",
        "Logika",
        "Misal: jika omzet > 10jt dapat bonus, atau jika stok < 5 status 'Habis'.",
        "IF",
        ["jika", "kalau", "syarat", "kondisi", "diskon", "lulus", "status", "if"],
    ),
    IntentTemplate(
        "if_multi",
        "Penilaian / kategori bertingkat banyak kondisi (IFS)",
        "Logika",
        "Lebih rapi daripada IF bersarang untuk menentukan Grade A/B/C atau tier komisi.",
        "IFS",
        ["grade", "tier", "bertingkat", "banyak kondisi", "ifs"],
    ),
    IntentTemplate(
        "safe_error",
        "Hilangkan tampilan error (#N/A, #DIV/0!, #VALUE!)",
        "Logika",
        "Membungkus rumus agar jika terjadi error diganti angka 0 atau teks aman.",
        "IFERROR",
        ["error", "#n/a", "#div/0!", "hilangkan error", "aman", "iferror"],
    ),
    IntentTemplate(
        "sum_if",
        "Jumlahkan total hanya untuk kategori tertentu (SUMIF)",
        "Rekap & Hitung",
        "Contoh: total penjualan khusus kategori 'VIP' atau bulan 'Januari'.",
        "SUMIF",
        ["jumlah", "total", "kategori", "syarat", "sumif", "rekap"],
    ),
    IntentTemplate(
        "sum_ifs",
        "Jumlahkan total dengan BANYAK syarat sekaligus (SUMIFS)",
        "Rekap & Hitung",
        "Contoh: total penjualan cabang 'Jakarta' YANG statusnya 'Lunas'.",
        "SUMIFS",
        ["banyak syarat", "multi kriteria", "sumifs", "rekap"],
    ),
    IntentTemplate(
        "count_if",
        "Hitung berapa kali data/status muncul (COUNTIF)",
        "Rekap & Hitung",
        "Contoh: hitung berapa karyawan yang statusnya 'Hadir'.",
        "COUNTIF",
        ["hitung", "berapa banyak", "frekuensi", "muncul", "countif"],
    ),
    IntentTemplate(
        "sum_product",
        "Hitung total (Qty × Harga) tanpa perlu kolom bantu (SUMPRODUCT)",
        "Rekap & Hitung",
        "Mengalikan dua kolom sekaligus lalu langsung dijumlahkan.",
        "SUMPRODUCT",
        ["kali", "qty", "harga", "tanpa kolom bantu", "sumproduct"],
    ),
    IntentTemplate(
        "date_diff",
        "Hitung selisih tanggal / umur / masa kerja (DATEDIF)",
        "Tanggal & Waktu",
        "Menghitung jarak antara 2 tanggal dalam Tahun ('Y'), Bulan ('M'), atau Hari ('D').",
        "DATEDIF",
        ["tanggal", "umur", "masa kerja", "selisih hari", "datedif"],
    ),
    IntentTemplate(
        "workdays",
        "Hitung jumlah hari kerja Senin–Jumat (NETWORKDAYS)",
        "Tanggal & Waktu",
        "Otomatis melewati Sabtu dan Minggu (serta hari libur opsional).",
        "NETWORKDAYS",
        ["hari kerja", "weekday", "networkdays", "cuti"],
    ),
    IntentTemplate(
        "text_join",
        "Gabungkan teks banyak sel dengan pemisah koma (TEXTJOIN)",
        "Teks",
        "Menggabungkan daftar sel dengan pemisah rapi dan melewati sel kosong.",
        "TEXTJOIN",
        ["gabung", "koma", "teks", "join", "textjoin"],
    ),
    IntentTemplate(
        "text_mid",
        "Ambil potongan kode di tengah teks (MID)",
        "Teks",
        "Cocok untuk mengekstrak kode cabang atau tanggal dari nomor SKU/NIK.",
        "MID",
        ["potong", "tengah", "kode", "sku", "nik", "mid"],
    ),
    IntentTemplate(
        "loan_pmt",
        "Hitung cicilan / angsuran pinjaman per bulan (PMT)",
        "Keuangan",
        "Menghitung cicilan tetap berdasarkan suku bunga, tenor bulan, dan pokok pinjaman.",
        "PMT",
        ["cicilan", "angsuran", "kredit", "bunga", "pinjaman", "pmt"],
    ),
    IntentTemplate(
        "dyn_unique",
        "Ambil daftar nilai unik tanpa duplikat (UNIQUE - Excel 2024)",
        "Dynamic Array",
        "Menghasilkan daftar kategori unik otomatis dan spill ke sel bawah.",
        "UNIQUE",
        ["unik", "unique", "tanpa duplikat", "kategori unik"],
    ),
    IntentTemplate(
        "dyn_filter",
        "Saring tabel otomatis sesuai kriteria (FILTER - Excel 2024)",
        "Dynamic Array",
        "Menampilkan hanya baris yang memenuhi syarat secara dinamis.",
        "FILTER",
        ["filter", "saring", "tampilkan hanya", "dinamis"],
    ),
    IntentTemplate(
        "dyn_sort",
        "Urutkan tabel secara dinamis (SORT - Excel 2024)",
        "Dynamic Array",
        "Mengurutkan data ke tabel baru tanpa mengubah data sumber.",
        "SORT",
        ["sort", "urutkan", "ranking", "tertinggi"],
    ),
    IntentTemplate(
        "text_split",
        "Pecah teks berdasarkan pemisah koma/spasi (TEXTSPLIT - Excel 2024)",
        "Teks",
        "Memecah 1 sel teks menjadi beberapa kolom secara otomatis.",
        "TEXTSPLIT",
        ["pecah", "split", "pisahkan", "textsplit"],
    ),
    IntentTemplate(
        "count_ifs",
        "Hitung jumlah baris dengan BANYAK syarat (COUNTIFS)",
        "Rekap & Hitung",
        "Menghitung baris yang memenuhi beberapa kriteria sekaligus.",
        "COUNTIFS",
        ["hitung", "banyak syarat", "countifs", "multi kriteria"],
    ),
    IntentTemplate(
        "average_if",
        "Hitung rata-rata khusus kategori tertentu (AVERAGEIF)",
        "Rekap & Hitung",
        "Menghitung rata-rata nilai pada baris yang memenuhi syarat.",
        "AVERAGEIF",
        ["rata-rata", "average", "syarat", "averageif"],
    ),
    IntentTemplate(
        "max_ifs",
        "Cari nilai tertinggi berdasarkan kriteria (MAXIFS)",
        "Rekap & Hitung",
        "Mengambil nilai maksimum pada kelompok data tertentu.",
        "MAXIFS",
        ["maksimum", "tertinggi", "maxifs", "kriteria"],
    ),
    IntentTemplate(
        "min_ifs",
        "Cari nilai terendah berdasarkan kriteria (MINIFS)",
        "Rekap & Hitung",
        "Mengambil nilai minimum pada kelompok data tertentu.",
        "MINIFS",
        ["minimum", "terendah", "minifs", "kriteria"],
    ),
    IntentTemplate(
        "safe_na",
        "Ganti error #N/A saat lookup tidak ketemu (IFNA)",
        "Logika",
        "Khusus menangani hasil #N/A tanpa menyembunyikan error rumus lain.",
        "IFNA",
        ["#n/a", "ifna", "tidak ketemu", "lookup error"],
    ),
    IntentTemplate(
        "switch_case",
        "Cocokkan kode menjadi label secara ringkas (SWITCH)",
        "Logika",
        "Alternatif rapi dari IFS saat membandingkan satu nilai ke banyak kode.",
        "SWITCH",
        ["switch", "kode", "pilihan", "mapping"],
    ),
    IntentTemplate(
        "let_var",
        "Simpan hasil antara sebagai variabel rumus (LET)",
        "Logika",
        "Membuat rumus kompleks lebih cepat dan mudah dibaca.",
        "LET",
        ["variabel", "let", "ringkas", "rumus panjang"],
    ),
    IntentTemplate(
        "hlookup_horiz",
        "Cari data dari tabel mendatar / baris (HLOOKUP)",
        "Pencarian",
        "Mencocokkan header di baris pertama lalu mengambil baris ke-N.",
        "HLOOKUP",
        ["hlookup", "horizontal", "mendatar", "baris"],
    ),
    IntentTemplate(
        "index_pos",
        "Ambil nilai sel pada nomor baris & kolom (INDEX)",
        "Pencarian",
        "Mengambil isi sel berdasarkan koordinat posisi dalam tabel.",
        "INDEX",
        ["index", "posisi", "baris", "kolom"],
    ),
    IntentTemplate(
        "match_pos",
        "Cari posisi urutan teks/angka dalam daftar (MATCH)",
        "Pencarian",
        "Mengembalikan nomor urutan baris/kolom dari nilai yang dicari.",
        "MATCH",
        ["match", "urutan", "posisi", "indeks"],
    ),
    IntentTemplate(
        "text_before",
        "Ambil teks sebelum pemisah tertentu (TEXTBEFORE)",
        "Teks",
        "Contoh: ambil username sebelum '@' atau prefix sebelum '-'.",
        "TEXTBEFORE",
        ["sebelum", "textbefore", "prefix", "potong"],
    ),
    IntentTemplate(
        "text_after",
        "Ambil teks setelah pemisah tertentu (TEXTAFTER)",
        "Teks",
        "Contoh: ambil domain setelah '@' atau ekstensi setelah '.'.",
        "TEXTAFTER",
        ["setelah", "textafter", "suffix", "potong"],
    ),
    IntentTemplate(
        "regex_test",
        "Cek apakah teks sesuai pola Regex (REGEXTEST)",
        "Teks",
        "Memvalidasi format email, kode, atau nomor dengan pola regex.",
        "REGEXTEST",
        ["regex", "pola", "validasi", "regextest"],
    ),
    IntentTemplate(
        "regex_extract",
        "Ekstrak potongan teks pakai pola Regex (REGEXEXTRACT)",
        "Teks",
        "Mengambil angka, ID, atau pola spesifik dari kalimat.",
        "REGEXEXTRACT",
        ["regex", "ekstrak", "ambil pola", "regexextract"],
    ),
    IntentTemplate(
        "dyn_sequence",
        "Buat daftar angka berurutan otomatis (SEQUENCE)",
        "Dynamic Array",
        "Menghasilkan deret nomor baris/kolom otomatis tanpa tarik drag.",
        "SEQUENCE",
        ["nomor urut", "sequence", "deret", "angka otomatis"],
    ),
    IntentTemplate(
        "date_eomonth",
        "Cari tanggal akhir bulan dari suatu tanggal (EOMONTH)",
        "Tanggal & Waktu",
        "Berguna untuk jadwal jatuh tempo, closing bulanan, dan proyeksi.",
        "EOMONTH",
        ["akhir bulan", "eomonth", "jatuh tempo", "closing"],
    ),
    IntentTemplate(
        "fin_npv",
        "Hitung Net Present Value arus kas proyek (NPV)",
        "Keuangan",
        "Menilai kelayakan investasi berdasarkan discount rate dan cash flow.",
        "NPV",
        ["npv", "investasi", "arus kas", "valuasi", "discount"],
    ),
    IntentTemplate(
        "fin_irr",
        "Hitung tingkat pengembalian investasi (IRR)",
        "Keuangan",
        "Menghitung Internal Rate of Return dari rangkaian arus kas.",
        "IRR",
        ["irr", "return", "investasi", "bunga efektif"],
    ),
]


def search_intents(query: str) -> List[IntentTemplate]:
    q = query.strip().lower()
    if not q:
        return INTENT_TEMPLATES
    words = q.split()
    scored = []
    for t in INTENT_TEMPLATES:
        haystack = " ".join([t.title, t.category, t.description, t.func_name] + t.keywords).lower()
        score = sum(2 if w in t.keywords else (1 if w in haystack else 0) for w in words)
        if score > 0:
            scored.append((score, t))
    scored.sort(key=lambda x: -x[0])
    return [t for _, t in scored]


def build_formula_from_spec(spec: FunctionSpec, values: List[str]) -> str:
    last_filled = max((i for i, v in enumerate(values[:len(spec.args)]) if v.strip()), default=-1)
    cleaned: List[str] = []
    for idx, arg in enumerate(spec.args):
        val = values[idx].strip() if idx < len(values) else ""
        if val:
            cleaned.append(val)
        elif not arg.optional:
            cleaned.append(arg.default_val or "...")
        elif arg.default_val:
            cleaned.append(arg.default_val)
        elif idx < last_filled:
            cleaned.append("")
    # Trim trailing empty optionals
    while cleaned and cleaned[-1] == "":
        cleaned.pop()
    return f"={spec.name}({', '.join(cleaned)})"
