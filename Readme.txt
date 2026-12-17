================================================================================
                TUGAS BESAR SUBCLO-3 (REASONING): FUZZY SYSTEMS
             Kasus 1 - Penilaian Risiko Kredit Bank (Model Mamdani)
================================================================================

================================================================================
 1. DESKRIPSI SINGKAT
================================================================================

Program `fuzzy_risiko_kredit.py` mengimplementasikan sistem inferensi fuzzy
Model Mamdani secara manual (pure Python, tanpa library fuzzy seperti
scikit-fuzzy atau simpful) untuk memilih 10 pengaju pinjaman terbaik (skor
risiko kredit terkecil) dari 50 data pada `risiko_kredit.xlsx`.

Seluruh tahapan utama diimplementasikan dalam fungsi terpisah:

+-------------------+----------------------------------------------------------+
| Fungsi            | Keterangan                                               |
+===================+==========================================================+
| baca_data()       | Membaca 50 data pengaju dari `risiko_kredit.xlsx`        |
| fuzzification()   | Menghitung derajat keanggotaan Gaji & Persentase Cicilan |
| inferensi()       | Mengevaluasi 9 aturan IF-THEN Mamdani (MIN-MAX)          |
| defuzzification() | Menghitung skor crisp risiko dengan Centroid (CoG)       |
| simpan_output()   | Menyimpan 10 kandidat terbaik ke `peringkat.xlsx`        |
+-------------------+----------------------------------------------------------+

Aturan Pengurutan (Kasus 1):

+----+-----------------------------------------------------------------------+
| No | Aturan                                                                |
+====+=======================================================================+
| 1. | Skor risiko kredit terkecil (ascending).                              |
| 2. | Jika skor sama, utamakan persentase cicilan lebih kecil (ascending).  |
| 3. | Jika masih sama, utamakan gaji lebih besar (descending).              |
+----+-----------------------------------------------------------------------+

================================================================================
 2. STRUKTUR FOLDER
================================================================================

Pastikan file berikut berada pada folder yang sama:

+------------------------+-----------------------------------------------------+
| File                   | Keterangan                                          |
+========================+=====================================================+
| fuzzy_risiko_kredit.py | (source code utama)                                 |
| risiko_kredit.xlsx     | (file dataset input - 50 kandidat)                  |
| Readme.txt             | (panduan ini)                                       |
+------------------------+-----------------------------------------------------+

Setelah dijalankan, program akan menghasilkan:

+------------------------+-----------------------------------------------------+
| File                   | Keterangan                                          |
+========================+=====================================================+
| peringkat.xlsx         | (file output 10 kandidat terbaik)                   |
+------------------------+-----------------------------------------------------+

================================================================================
 3. PRASYARAT (REQUIREMENTS)
================================================================================

  - Python 3.8 atau lebih baru
  - Library `openpyxl` (hanya untuk membaca/menulis file Excel .xlsx)

Instalasi `openpyxl` (jika belum terpasang):

      pip install openpyxl

  (atau pada macOS/Linux: pip3 install openpyxl)

================================================================================
 4. CARA MENJALANKAN PROGRAM
================================================================================

  1. Buka terminal / Command Prompt.

  2. Arahkan direktori kerja ke folder tempat file program berada:

       cd /path/ke/folder/program

  3. Jalankan perintah berikut:

       python3 fuzzy_risiko_kredit.py

     (atau pada Windows: python fuzzy_risiko_kredit.py)

================================================================================
 5. OUTPUT PROGRAM
================================================================================

  - Terminal akan menampilkan tabel 10 pengaju dengan skor risiko kredit
    terkecil lengkap dengan ID, Gaji, Persentase Cicilan, dan Skor Risiko.

  - File `peringkat.xlsx` akan otomatis dibuat/diperbarui pada folder yang
    sama dengan format 5 kolom:

    +----+------------------------------------------+
    | No | Kolom                                    |
    +====+==========================================+
    | 1  | Peringkat                                |
    | 2  | ID                                       |
    | 3  | Gaji (juta rupiah/bulan)                 |
    | 4  | Persentase cicilan terhadap gaji (%)     |
    | 5  | Skor (hasil defuzzification)             |
    +----+------------------------------------------+

================================================================================
