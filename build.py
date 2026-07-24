import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

FONT = "Arial"
TITLE_FILL = PatternFill("solid", fgColor="4A2C5E")
HEADER_FILL = PatternFill("solid", fgColor="D9B8E8")
SECTION_FILL = PatternFill("solid", fgColor="EFE0F5")
INPUT_FILL = PatternFill("solid", fgColor="FFF9B0")  # yellow = cell to edit
TOTAL_FILL = PatternFill("solid", fgColor="C9A0DC")
WHITE_BOLD = Font(name=FONT, bold=True, color="FFFFFF", size=12)
BOLD = Font(name=FONT, bold=True, size=10)
NORMAL = Font(name=FONT, size=10)
ITALIC_GRAY = Font(name=FONT, italic=True, size=9, color="808080")
THIN = Side(style="thin", color="B0B0B0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def style_title(ws, cell_range, text):
    ws.merge_cells(cell_range)
    c = ws[cell_range.split(":")[0]]
    c.value = text
    c.font = WHITE_BOLD
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[c.row].height = 26

def header_row(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        col = start_col + i
        c = ws.cell(row=row, column=col, value=h)
        c.font = BOLD
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER

def set_cell(ws, row, col, value=None, font=NORMAL, fill=None, align=None, number_format=None, border=True):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    if fill:
        c.fill = fill
    if align:
        c.alignment = align
    if number_format:
        c.number_format = number_format
    if border:
        c.border = BORDER
    return c

RUPIAH = '#,##0;(#,##0)'

# ============================================================
# SHEET 1: PETUNJUK
# ============================================================
ws = wb.active
ws.title = "Petunjuk"
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 4
ws.column_dimensions["B"].width = 95

style_title(ws, "B2:B2", "GIRLS TRIP PLANNER - 7 Orang, 2 Hari 1 Malam (Palembang)")

intro = [
    "",
    "Template ini berisi 3 sheet yang saling terhubung:",
    "1. RAB (Budget) - rincian estimasi biaya & pembagian patungan per orang.",
    "2. Itinerary & Rute - jadwal kegiatan per jam untuk 2 hari 1 malam.",
    "3. Checklist & Kontak - daftar bawaan, pembagian tugas (PJ), dan kontak penting.",
    "",
    "CARA PAKAI:",
    "- Sel berwarna KUNING adalah sel yang perlu kamu edit/isi sendiri (harga real, nama tempat, dll).",
    "- Sel putih/ungu berisi rumus otomatis - jangan diubah supaya perhitungan tetap benar.",
    "- Semua harga di sini adalah ESTIMASI berdasarkan riset umum tempat wisata & biaya di Palembang",
    "  (per Juli 2026). Cek ulang harga tiket, sewa mobil, dan tarif penginapan terbaru sebelum booking,",
    "  karena harga bisa berubah sewaktu-waktu.",
    "- Ganti jumlah orang di sel B3 sheet RAB kalau pesertanya berubah dari 7 orang - semua",
    "  perhitungan 'per orang' akan otomatis menyesuaikan.",
    "",
    "Semoga girls trip-nya seru dan lancar!",
]
r = 4
for line in intro:
    c = ws.cell(row=r, column=2, value=line)
    if line.startswith("CARA PAKAI") or line[:2] in ("1.", "2.", "3."):
        c.font = BOLD
    else:
        c.font = NORMAL
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 16
    r += 1

# ============================================================
# SHEET 2: RAB (BUDGET)
# ============================================================
ws = wb.create_sheet("RAB")
ws.sheet_view.showGridLines = False
widths = [4, 34, 10, 10, 16, 30]
for i, w in enumerate(widths):
    ws.column_dimensions[get_column_letter(i+1)].width = w

style_title(ws, "A1:F1", "RAB (RENCANA ANGGARAN BIAYA) - GIRLS TRIP PALEMBANG")

set_cell(ws, 3, 1, "Jumlah Peserta", BOLD, border=False)
set_cell(ws, 3, 2, 7, BOLD, INPUT_FILL, Alignment(horizontal="center"), border=True)
set_cell(ws, 3, 3, "orang", ITALIC_GRAY, border=False)

row = 5
categories = [
    ("A. TRANSPORTASI", [
        ("Sewa mobil/Hiace 2 hari (termasuk BBM & sopir)", 1, 1200000, "Estimasi sewa Hiace/Innova + sopir di Palembang, 2 hari"),
        ("Bensin tambahan / parkir", 1, 150000, "Cadangan jika pakai kendaraan pribadi"),
        ("Ojek online / taksi lokal (cadangan)", 1, 100000, "Untuk keperluan mendadak"),
    ]),
    ("B. AKOMODASI", [
        ("Hotel/homestay 1 malam (kamar untuk 7 orang, isi 2-3 orang/kamar)", 3, 350000, "Estimasi hotel budget-menengah area Palembang, per kamar/malam"),
    ]),
    ("C. TIKET WISATA & AKTIVITAS", [
        ("Sewa perahu ketek susur Sungai Musi ke Pulau Kemaro (per perahu, muat 7 org)", 1, 250000, "Sewa perahu pp"),
        ("Tiket Museum Al-Qur'an Al-Akbar Gandus", 7, 20000, "Per orang"),
        ("Tiket Amanzi Waterpark / OPI Water Fun (opsional)", 7, 45000, "Per orang, opsional jika masuk itinerary"),
        ("Tiket Taman Punti Kayu / rekreasi lain", 7, 25000, "Per orang"),
    ]),
    ("D. KONSUMSI", [
        ("Sarapan hari 1 & 2", 14, 20000, "7 org x 2 hari"),
        ("Makan siang hari 1 & 2", 14, 35000, "7 org x 2 hari"),
        ("Makan malam hari 1", 7, 40000, "Per orang, kuliner khas (pempek dll)"),
        ("Jajan/ngemil & minuman selama trip", 7, 30000, "Per orang, budget fleksibel"),
    ]),
    ("E. LAIN-LAIN", [
        ("Oleh-oleh & belanja pribadi", 7, 100000, "Per orang, estimasi pempek/kain songket"),
        ("Dana darurat (P3K, kejadian tak terduga)", 1, 200000, "Dipegang bendahara trip"),
        ("Dokumentasi (cetak foto, dsb - opsional)", 1, 100000, "Opsional"),
    ]),
]

header_row(ws, row, ["No", "Item", "Jumlah", "Satuan", "Estimasi Harga", "Catatan"])
row += 1

item_no = 1
subtotal_rows = []
for cat_name, items in categories:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    set_cell(ws, row, 1, cat_name, BOLD, SECTION_FILL)
    row += 1
    cat_start = row
    for name, qty, harga, note in items:
        set_cell(ws, row, 1, item_no, NORMAL, align=Alignment(horizontal="center"))
        set_cell(ws, row, 2, name, NORMAL, align=Alignment(wrap_text=True, vertical="center"))
        set_cell(ws, row, 3, qty, NORMAL, INPUT_FILL, Alignment(horizontal="center"))
        set_cell(ws, row, 4, "unit", NORMAL, align=Alignment(horizontal="center"))
        set_cell(ws, row, 5, harga, NORMAL, INPUT_FILL, Alignment(horizontal="right"), RUPIAH)
        set_cell(ws, row, 6, note, ITALIC_GRAY, align=Alignment(wrap_text=True, vertical="center"))
        ws.row_dimensions[row].height = 28
        item_no += 1
        row += 1
    cat_end = row - 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    set_cell(ws, row, 1, f"Subtotal {cat_name}", BOLD, TOTAL_FILL, Alignment(horizontal="right"))
    formula = f"=SUMPRODUCT(C{cat_start}:C{cat_end},E{cat_start}:E{cat_end})"
    set_cell(ws, row, 5, formula, BOLD, TOTAL_FILL, Alignment(horizontal="right"), RUPIAH)
    set_cell(ws, row, 6, "", fill=TOTAL_FILL)
    subtotal_rows.append(row)
    row += 1

row += 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
set_cell(ws, row, 1, "TOTAL KESELURUHAN (RAB)", BOLD, TITLE_FILL, Alignment(horizontal="right"))
ws.cell(row=row, column=1).font = WHITE_BOLD
total_formula = "=" + "+".join([f"E{r}" for r in subtotal_rows])
set_cell(ws, row, 5, total_formula, WHITE_BOLD, TITLE_FILL, Alignment(horizontal="right"), RUPIAH)
set_cell(ws, row, 6, "", fill=TITLE_FILL)
total_row = row
row += 2

ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
set_cell(ws, row, 1, "PATUNGAN PER ORANG", BOLD, HEADER_FILL, Alignment(horizontal="right"))
set_cell(ws, row, 5, f"=E{total_row}/B3", BOLD, HEADER_FILL, Alignment(horizontal="right"), RUPIAH)
row += 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
set_cell(ws, row, 1, "Catatan: patungan riil biasanya dibulatkan ke atas (mis. ke kelipatan Rp5.000) saat penagihan.",
         ITALIC_GRAY, border=False)

ws.freeze_panes = "A6"

# ============================================================
# SHEET 3: ITINERARY & RUTE
# ============================================================
ws = wb.create_sheet("Itinerary & Rute")
ws.sheet_view.showGridLines = False
widths = [4, 12, 36, 26, 16, 30]
for i, w in enumerate(widths):
    ws.column_dimensions[get_column_letter(i+1)].width = w

style_title(ws, "A1:F1", "ITINERARY & RUTE - 2 HARI 1 MALAM DI PALEMBANG")

itinerary = {
    "HARI 1 (Sabtu) - Ikon Kota & Sungai Musi": [
        ("07.00", "Kumpul & penjemputan peserta", "Meeting point (isi lokasi)", "-", "Pastikan semua on-time"),
        ("08.00", "Sarapan pagi (pempek/mie celor/laksan)", "Kedai sarapan lokal", "Rp20.000/org", ""),
        ("09.00", "Kunjungan religi & budaya", "Museum Al-Qur'an Al-Akbar Gandus", "Rp20.000/org", "Bawa kerudung/pakaian sopan"),
        ("11.00", "Explore situs sejarah", "Benteng Kuto Besak", "Gratis", "Spot foto favorit"),
        ("12.30", "Makan siang", "Restoran lokal dekat Benteng Kuto Besak", "Rp35.000/org", "Coba pempek/tekwan"),
        ("14.00", "Check-in & istirahat sebentar", "Hotel/homestay", "-", "Taruh barang, mandi kalau perlu"),
        ("16.00", "Susur Sungai Musi naik ketek/perahu", "Sungai Musi (dekat Jembatan Ampera)", "Rp250.000/perahu", "Waktu terbaik untuk foto sore hari"),
        ("17.30", "Sunset di Jembatan Ampera", "Jembatan Ampera", "Gratis", "Spot sunset paling ikonik"),
        ("19.00", "Makan malam kuliner pinggir sungai", "Kawasan Jembatan Ampera / Riverside", "Rp40.000/org", "Suasana malam ramai & seru"),
        ("21.00", "Kembali ke penginapan, ngobrol santai", "Hotel/homestay", "-", "Me time / girls talk malam"),
    ],
    "HARI 2 (Minggu) - Alam, Rekreasi & Oleh-oleh": [
        ("07.00", "Sarapan di hotel", "Hotel/homestay", "Rp20.000/org", ""),
        ("08.30", "Checkout & titip barang", "Hotel/homestay", "-", ""),
        ("09.00", "Rekreasi santai / foto-foto alam", "Taman Kambang Iwak Besak atau Punti Kayu", "Rp0-25.000/org", "Pilih salah satu sesuai minat grup"),
        ("11.00", "Main air / waterpark (opsional)", "Amanzi Waterpark / OPI Water Fun", "Rp45.000/org", "Bawa baju ganti"),
        ("13.00", "Makan siang", "Restoran lokal", "Rp35.000/org", ""),
        ("14.30", "Belanja oleh-oleh", "Pasar 16 Ilir / Pempek Candy", "Rp100.000/org", "Pempek, kemplang, kain songket"),
        ("16.00", "Foto terakhir & persiapan pulang", "Meeting point / bandara-terminal", "-", "Cek barang bawaan lengkap"),
        ("17.00", "Perjalanan pulang", "-", "-", "Selesai trip"),
    ],
}

row = 3
for day_title, items in itinerary.items():
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    set_cell(ws, row, 1, day_title, BOLD, SECTION_FILL)
    ws.cell(row=row, column=1).font = Font(name=FONT, bold=True, size=11, color="4A2C5E")
    row += 1
    header_row(ws, row, ["No", "Jam", "Kegiatan", "Lokasi", "Estimasi Biaya", "Catatan"])
    row += 1
    for i, (jam, kegiatan, lokasi, biaya, catatan) in enumerate(items, start=1):
        set_cell(ws, row, 1, i, NORMAL, align=Alignment(horizontal="center"))
        set_cell(ws, row, 2, jam, NORMAL, INPUT_FILL, Alignment(horizontal="center"))
        set_cell(ws, row, 3, kegiatan, NORMAL, align=Alignment(wrap_text=True, vertical="center"))
        set_cell(ws, row, 4, lokasi, NORMAL, INPUT_FILL, Alignment(wrap_text=True, vertical="center"))
        set_cell(ws, row, 5, biaya, NORMAL, align=Alignment(horizontal="center"))
        set_cell(ws, row, 6, catatan, ITALIC_GRAY, align=Alignment(wrap_text=True, vertical="center"))
        ws.row_dimensions[row].height = 26
        row += 1
    row += 1

ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
set_cell(ws, row, 1, "Tips: sel kuning (jam & lokasi) bisa diedit sesuai kondisi real di lapangan / kesepakatan grup.",
         ITALIC_GRAY, border=False)
ws.freeze_panes = "A3"

# ============================================================
# SHEET 4: CHECKLIST & KONTAK
# ============================================================
ws = wb.create_sheet("Checklist & Kontak")
ws.sheet_view.showGridLines = False
widths = [4, 32, 16, 32]
for i, w in enumerate(widths):
    ws.column_dimensions[get_column_letter(i+1)].width = w

style_title(ws, "A1:D1", "CHECKLIST BARANG, PEMBAGIAN TUGAS & KONTAK PENTING")

row = 3
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
set_cell(ws, row, 1, "A. CHECKLIST BARANG BAWAAN", BOLD, SECTION_FILL)
row += 1
header_row(ws, row, ["No", "Barang", "Sudah Dibawa? (Y/N)", "Catatan"])
row += 1
packing = [
    "KTP / identitas",
    "Uang tunai & kartu debit",
    "Obat-obatan pribadi & P3K",
    "Baju ganti (2 hari 1 malam)",
    "Baju renang (jika ke waterpark)",
    "Kerudung/baju sopan (untuk kunjungan religi)",
    "Sunscreen & topi",
    "Powerbank & charger",
    "Kamera / tripod HP",
    "Kantong plastik untuk baju basah/kotor",
]
for i, item in enumerate(packing, start=1):
    set_cell(ws, row, 1, i, align=Alignment(horizontal="center"))
    set_cell(ws, row, 2, item)
    set_cell(ws, row, 3, "", INPUT_FILL, Alignment(horizontal="center"))
    set_cell(ws, row, 4, "", INPUT_FILL)
    row += 1

row += 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
set_cell(ws, row, 1, "B. PEMBAGIAN TUGAS (PJ) - 7 ORANG", BOLD, SECTION_FILL)
row += 1
header_row(ws, row, ["No", "Nama", "Tugas (PJ)", "Catatan"])
row += 1
tugas = [
    "Koordinator umum / ketua trip",
    "Bendahara (pegang & catat pengeluaran bersama)",
    "PJ Dokumentasi (foto & video)",
    "PJ Transportasi (koordinasi sopir/rute)",
    "PJ Konsumsi (reservasi & pesan makan)",
    "PJ Akomodasi (booking & cek kamar)",
    "PJ Playlist & keseruan (games, musik selama perjalanan)",
]
for i, t in enumerate(tugas, start=1):
    set_cell(ws, row, 1, i, align=Alignment(horizontal="center"))
    set_cell(ws, row, 2, "", INPUT_FILL)
    set_cell(ws, row, 3, t)
    set_cell(ws, row, 4, "", INPUT_FILL)
    row += 1

row += 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
set_cell(ws, row, 1, "C. KONTAK PENTING", BOLD, SECTION_FILL)
row += 1
header_row(ws, row, ["No", "Nama Kontak", "Nomor Telepon", "Keterangan"])
row += 1
kontak = [
    ("Sopir / rental mobil", "-", ""),
    ("Hotel/homestay", "-", ""),
    ("Kontak darurat keluarga", "-", ""),
    ("Ambulans / IGD terdekat", "119 / cek RS terdekat", ""),
]
for i, (nama, no, ket) in enumerate(kontak, start=1):
    set_cell(ws, row, 1, i, align=Alignment(horizontal="center"))
    set_cell(ws, row, 2, nama, INPUT_FILL if nama == "-" else NORMAL)
    set_cell(ws, row, 3, no, INPUT_FILL)
    set_cell(ws, row, 4, ket, INPUT_FILL)
    row += 1

wb.save("/home/claude/trip/Girls_Trip_Planner_Palembang.xlsx")
print("saved")
