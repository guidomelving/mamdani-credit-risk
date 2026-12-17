"""
Tugas Besar SubCLO-3 (Reasoning): Fuzzy Systems
Kasus 1 - Penilaian Risiko Kredit Bank (Model Mamdani)

Deskripsi:
    Program ini membangun sistem inferensi fuzzy model Mamdani secara manual
    (tanpa library fuzzy eksternal) untuk menilai risiko kredit dari 50 pengaju
    pinjaman berdasarkan dua atribut input:
        1. Gaji (juta rupiah/bulan)
        2. Persentase cicilan terhadap gaji (%)

    Sistem memilih 10 pengaju dengan skor risiko kredit terkecil.
    Apabila terdapat skor risiko yang sama, prioritas diberikan kepada pengaju
    dengan persentase cicilan lebih kecil, kemudian gaji lebih besar.

Library eksternal yang digunakan:
    - openpyxl (hanya untuk membaca risiko_kredit.xlsx dan menulis peringkat.xlsx)
"""

import os
from typing import Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


# ==============================================================================
# KONSTANTA & KONFIGURASI SISTEM FUZZY MAMDANI
# ==============================================================================

FILE_INPUT = "risiko_kredit.xlsx"
FILE_OUTPUT = "peringkat.xlsx"
JUMLAH_TERBAIK = 10

# Resolusi diskretisasi domain output [0, 100] untuk defuzzification Centroid
# Menggunakan metode midpoint (titik tengah sub-interval) sebanyak 2000 titik
# (delta_x = 0.05) agar akurat terhadap integral kontinu dan simetris.
DOMAIN_MIN = 0.0
DOMAIN_MAX = 100.0
JUMLAH_TITIK_CENTROID = 2000

# Basis Aturan Fuzzy (Rule Base): 3 x 3 = 9 aturan lengkap (monoton ketat)
# Format: (nilai_linguistik_gaji, nilai_linguistik_cicilan) -> nilai_linguistik_risiko
RULE_BASE: Dict[Tuple[str, str], str] = {
    ("Tinggi", "Kecil"):  "Sangat Rendah",
    ("Tinggi", "Sedang"): "Rendah",
    ("Tinggi", "Besar"):  "Sedang",
    ("Sedang", "Kecil"):  "Rendah",
    ("Sedang", "Sedang"): "Sedang",
    ("Sedang", "Besar"):  "Tinggi",
    ("Rendah", "Kecil"):  "Sedang",
    ("Rendah", "Sedang"): "Tinggi",
    ("Rendah", "Besar"):  "Sangat Tinggi",
}


# ==============================================================================
# FUNGSI KEANGGOTAAN DASAR (DITULIS MANUAL TANPA LIBRARY FUZZY)
# ==============================================================================

def fungsi_bahu_kiri(x: float, c: float, d: float) -> float:
    """
    Menghitung derajat keanggotaan fungsi trapesium bahu kiri.
    Bernilai 1 untuk x <= c, turun linier dari 1 ke 0 pada (c, d),
    dan bernilai 0 untuk x >= d.
    """
    if x <= c:
        return 1.0
    if x >= d:
        return 0.0
    return (d - x) / (d - c)


def fungsi_bahu_kanan(x: float, a: float, b: float) -> float:
    """
    Menghitung derajat keanggotaan fungsi trapesium bahu kanan.
    Bernilai 0 untuk x <= a, naik linier dari 0 ke 1 pada (a, b),
    dan bernilai 1 untuk x >= b.
    """
    if x <= a:
        return 0.0
    if x >= b:
        return 1.0
    return (x - a) / (b - a)


def fungsi_segitiga(x: float, a: float, b: float, c: float) -> float:
    """
    Menghitung derajat keanggotaan fungsi segitiga (a, b, c).
    Bernilai 0 untuk x <= a atau x >= c, naik linier pada (a, b),
    bernilai 1 pada x == b, dan turun linier pada (b, c).
    """
    if x <= a or x >= c:
        return 0.0
    if x == b:
        return 1.0
    if a < x < b:
        return (x - a) / (b - a)
    return (c - x) / (c - b)


def keanggotaan_output_risiko(x: float, label: str) -> float:
    """
    Mengembalikan derajat keanggotaan mu(x) untuk himpunan fuzzy output
    Risiko Kredit pada semesta pembicaraan [0, 100]:
        - Sangat Rendah : bahu kiri  (0, 0, 10, 25)
        - Rendah        : segitiga   (15, 30, 45)
        - Sedang        : segitiga   (35, 50, 65)
        - Tinggi        : segitiga   (55, 70, 85)
        - Sangat Tinggi : bahu kanan (75, 90, 100, 100)
    """
    if label == "Sangat Rendah":
        return fungsi_bahu_kiri(x, 10.0, 25.0)
    if label == "Rendah":
        return fungsi_segitiga(x, 15.0, 30.0, 45.0)
    if label == "Sedang":
        return fungsi_segitiga(x, 35.0, 50.0, 65.0)
    if label == "Tinggi":
        return fungsi_segitiga(x, 55.0, 70.0, 85.0)
    if label == "Sangat Tinggi":
        return fungsi_bahu_kanan(x, 75.0, 90.0)
    raise ValueError(f"Label output tidak dikenal: {label}")


# ==============================================================================
# PROSES 1: MEMBACA DATA DARI FILE EXCEL
# ==============================================================================

def baca_data(filepath: str) -> List[Dict[str, object]]:
    """
    Membaca seluruh data pengaju pinjaman dari file Excel (.xlsx).

    Parameter:
        filepath (str): Path menuju file risiko_kredit.xlsx.

    Return:
        List[Dict]: Daftar dictionary dengan kunci 'id', 'gaji', dan 'cicilan'.
    """
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File input tidak ditemukan: {filepath}")

    workbook = openpyxl.load_workbook(filepath, data_only=True)
    sheet = workbook.active

    dataset: List[Dict[str, object]] = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        # Lewati baris kosong jika ada
        if row[0] is None:
            continue
        dataset.append({
            "id": str(row[0]).strip(),
            "gaji": float(row[1]),
            "cicilan": float(row[2]),
        })

    workbook.close()
    return dataset


# ==============================================================================
# PROSES 2: FUZZIFICATION
# ==============================================================================

def fuzzification(gaji: float, cicilan: float) -> Tuple[Dict[str, float], Dict[str, float]]:
    """
    Mengubah nilai crisp input (gaji dan persentase cicilan) menjadi derajat
    keanggotaan pada setiap himpunan fuzzy linguistik.

    Batas fungsi keanggotaan input:
        1. Gaji (juta rupiah/bulan), domain [0, 30]:
           - Rendah : bahu kiri  (0, 0, 5, 12)
           - Sedang : segitiga   (5, 12, 25)
           - Tinggi : bahu kanan (12, 25, 30, 30)

        2. Persentase cicilan terhadap gaji (%), domain [0, 70]:
           - Kecil  : bahu kiri  (0, 0, 10, 30)
           - Sedang : segitiga   (10, 30, 50)
           - Besar  : bahu kanan (30, 50, 70, 70)

    Return:
        Tuple[Dict[str, float], Dict[str, float]]:
            (fuzzy_gaji, fuzzy_cicilan)
    """
    fuzzy_gaji = {
        "Rendah": fungsi_bahu_kiri(gaji, 5.0, 12.0),
        "Sedang": fungsi_segitiga(gaji, 5.0, 12.0, 25.0),
        "Tinggi": fungsi_bahu_kanan(gaji, 12.0, 25.0),
    }

    fuzzy_cicilan = {
        "Kecil":  fungsi_bahu_kiri(cicilan, 10.0, 30.0),
        "Sedang": fungsi_segitiga(cicilan, 10.0, 30.0, 50.0),
        "Besar":  fungsi_bahu_kanan(cicilan, 30.0, 50.0),
    }

    return fuzzy_gaji, fuzzy_cicilan


# ==============================================================================
# PROSES 3: INFERENSI (MAMDANI MIN-MAX)
# ==============================================================================

def inferensi(
    fuzzy_gaji: Dict[str, float],
    fuzzy_cicilan: Dict[str, float],
) -> Dict[str, float]:
    """
    Melakukan proses inferensi fuzzy Mamdani terhadap seluruh aturan di RULE_BASE:
        - Operator konjungsi (AND) menggunakan MIN (alpha-predicate).
        - Agregasi aturan dengan konsekuen output yang sama menggunakan MAX.

    Return:
        Dict[str, float]: Derajat keanggotaan teragregasi untuk setiap label
        output ('Sangat Rendah', 'Rendah', 'Sedang', 'Tinggi', 'Sangat Tinggi').
    """
    hasil_agregasi: Dict[str, float] = {
        "Sangat Rendah": 0.0,
        "Rendah": 0.0,
        "Sedang": 0.0,
        "Tinggi": 0.0,
        "Sangat Tinggi": 0.0,
    }

    for (label_gaji, label_cicilan), label_risiko in RULE_BASE.items():
        # Implikasi konjungsi AND: ambil nilai minimum dari kedua anteseden
        alpha_predikat = min(fuzzy_gaji[label_gaji], fuzzy_cicilan[label_cicilan])

        # Disjungsi / komposisi antar aturan (OR): ambil nilai maksimum
        if alpha_predikat > hasil_agregasi[label_risiko]:
            hasil_agregasi[label_risiko] = alpha_predikat

    return hasil_agregasi


# ==============================================================================
# PROSES 4: DEFUZZIFICATION (CENTROID / CENTER OF GRAVITY)
# ==============================================================================

def defuzzification(hasil_agregasi: Dict[str, float]) -> float:
    """
    Mengubah himpunan fuzzy output hasil inferensi menjadi satu skor crisp
    risiko kredit menggunakan metode Centroid / Center of Gravity (CoG):

        y* = sum(x_i * mu_agg(x_i)) / sum(mu_agg(x_i))

    di mana mu_agg(x_i) = max_L( min(alpha_L, mu_L(x_i)) ) merupakan fungsi
    keanggotaan gabungan hasil pemotongan (clipping) Mamdani.

    Return:
        float: Skor risiko kredit dalam rentang [0, 100] (dibulatkan 4 desimal).
    """
    delta_x = (DOMAIN_MAX - DOMAIN_MIN) / JUMLAH_TITIK_CENTROID
    pembilang = 0.0
    penyebut = 0.0

    # Hanya evaluasi label output yang memiliki alpha > 0 agar efisien
    label_aktif = [(lbl, alpha) for lbl, alpha in hasil_agregasi.items() if alpha > 0.0]

    for i in range(JUMLAH_TITIK_CENTROID):
        x = DOMAIN_MIN + (i + 0.5) * delta_x

        # Komposisi MAX dari setiap kurva output yang telah dipotong (MIN)
        mu_gabungan = 0.0
        for label, alpha in label_aktif:
            mu_terpotong = min(alpha, keanggotaan_output_risiko(x, label))
            if mu_terpotong > mu_gabungan:
                mu_gabungan = mu_terpotong

        pembilang += x * mu_gabungan
        penyebut += mu_gabungan

    if penyebut == 0.0:
        return 0.0

    return round(pembilang / penyebut, 4)


# ==============================================================================
# PROSES 5: MENYIMPAN OUTPUT KE FILE EXCEL & MENAMPILKAN HASIL
# ==============================================================================

def simpan_output(hasil_terbaik: List[Dict[str, object]], filepath: str) -> None:
    """
    Menyimpan 10 kandidat terbaik ke file peringkat.xlsx dengan format kolom:
    Peringkat | ID | Gaji (juta rupiah/bulan) | Persentase cicilan terhadap gaji (%) | Skor (hasil defuzzification)
    """
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Peringkat Top 10"

    headers = [
        "Peringkat",
        "ID",
        "Gaji (juta rupiah/bulan)",
        "Persentase cicilan terhadap gaji (%)",
        "Skor (hasil defuzzification)",
    ]
    sheet.append(headers)

    # Gaya tampilan header & sel agar rapi dan mudah dibaca
    header_fill = PatternFill(start_color="8B1E24", end_color="8B1E24", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11)
    zebra_fill = PatternFill(start_color="F9F3F3", end_color="F9F3F3", fill_type="solid")
    thin_side = Side(style="thin", color="CCCCCC")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx in range(1, len(headers) + 1):
        cell = sheet.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
    sheet.row_dimensions[1].height = 28

    # Isi baris data peringkat 1..10
    for peringkat, item in enumerate(hasil_terbaik, start=1):
        gaji_val = float(item["gaji"])
        cicilan_val = float(item["cicilan"])
        cicilan_display = int(cicilan_val) if cicilan_val.is_integer() else cicilan_val

        row_values = [
            peringkat,
            item["id"],
            gaji_val,
            cicilan_display,
            float(item["skor"]),
        ]
        sheet.append(row_values)

        row_idx = peringkat + 1
        for col_idx in range(1, len(headers) + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = cell_border
            if peringkat % 2 == 0:
                cell.fill = zebra_fill

            if col_idx in (1, 2):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 3:
                cell.number_format = "0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 4:
                cell.number_format = "0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 5:
                cell.number_format = "0.0000"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    # Atur lebar kolom agar seluruh teks tidak terpotong
    column_widths = [12, 10, 26, 36, 28]
    for col_idx, width in enumerate(column_widths, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        sheet.column_dimensions[col_letter].width = width

    workbook.save(filepath)


def tampilkan_peringkat(hasil_terbaik: List[Dict[str, object]]) -> None:
    """Menampilkan tabel 10 kandidat terbaik ke terminal secara terformat."""
    garis = "=" * 86
    print(garis)
    print("  10 PENGAJU PINJAMAN TERBAIK (SKOR RISIKO KREDIT TERKECIL - FUZZY MAMDANI)")
    print(garis)
    print(
        f"{'Peringkat':>9} | {'ID':^6} | {'Gaji (jt/bln)':>14} | "
        f"{'Cicilan (%)':>12} | {'Skor Risiko (CoG)':>18}"
    )
    print("-" * 86)
    for peringkat, item in enumerate(hasil_terbaik, start=1):
        print(
            f"{peringkat:>9} | {item['id']:^6} | {item['gaji']:>14.1f} | "
            f"{item['cicilan']:>11.0f}% | {item['skor']:>18.4f}"
        )
    print(garis)


# ==============================================================================
# FUNGSI UTAMA (MAIN PIPELINE)
# ==============================================================================

def main() -> None:
    """Menjalankan seluruh pipeline Fuzzy Systems Mamdani dari baca data hingga simpan output."""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    path_input = os.path.join(base_dir, FILE_INPUT)
    path_output = os.path.join(base_dir, FILE_OUTPUT)

    # 1. Membaca dataset dari file Excel
    dataset = baca_data(path_input)
    print(f"Berhasil membaca {len(dataset)} data pengaju dari '{FILE_INPUT}'.\n")

    # 2-4. Menjalankan Fuzzification -> Inferensi -> Defuzzification untuk tiap data
    hasil_evaluasi: List[Dict[str, object]] = []
    for data in dataset:
        fuzzy_gaji, fuzzy_cicilan = fuzzification(data["gaji"], data["cicilan"])
        agregasi_risiko = inferensi(fuzzy_gaji, fuzzy_cicilan)
        skor_risiko = defuzzification(agregasi_risiko)

        hasil_evaluasi.append({
            "id": data["id"],
            "gaji": data["gaji"],
            "cicilan": data["cicilan"],
            "skor": skor_risiko,
        })

    # Pengurutan Kasus 1:
    #   1) Skor risiko kredit terkecil (ascending)
    #   2) Jika skor sama: persentase cicilan lebih kecil (ascending)
    #   3) Jika masih sama: gaji lebih besar (descending)
    hasil_terurut = sorted(
        hasil_evaluasi,
        key=lambda item: (item["skor"], item["cicilan"], -item["gaji"]),
    )

    sepuluh_terbaik = hasil_terurut[:JUMLAH_TERBAIK]

    # 5. Menampilkan hasil ke terminal dan menyimpannya ke peringkat.xlsx
    tampilkan_peringkat(sepuluh_terbaik)
    simpan_output(sepuluh_terbaik, path_output)
    print(f"\nFile output berhasil disimpan ke: '{path_output}'")


if __name__ == "__main__":
    main()
