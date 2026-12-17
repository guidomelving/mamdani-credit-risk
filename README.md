# Mamdani Credit Risk: Penilaian Risiko Kredit Bank

Program Python yang menilai risiko kredit 50 pengaju pinjaman dengan sistem inferensi fuzzy Model Mamdani, lalu memilih 10 pengaju dengan skor risiko terkecil. Seluruh tahap fuzzy (fungsi keanggotaan, inferensi, dan defuzzification) ditulis manual tanpa library fuzzy seperti scikit-fuzzy atau simpful. Dibuat untuk Tugas Besar SubCLO-3 (Reasoning): Fuzzy Systems, Kasus 1, mata kuliah CSI-2E3 Kecerdasan Buatan, Semester Ganjil 2026/2027, S1 Data Sains, Universitas Telkom.

## Anggota Kelompok

Kelompok [KELOMPOK], kelas [KELAS].

| Nama | NIM |
|---|---|
| [NAMA 1] | [NIM 1] |
| [NAMA 2] | [NIM 2] |
| [NAMA 3] | [NIM 3] |
| [NAMA 4] | [NIM 4] |

## Desain Sistem Fuzzy

| Tahap | Metode | Fungsi |
|---|---|---|
| Fuzzification | Fungsi keanggotaan bahu kiri, segitiga, dan bahu kanan | `fuzzification` |
| Inferensi | Mamdani: MIN untuk AND, MAX untuk agregasi aturan | `inferensi` |
| Defuzzification | Centroid (Center of Gravity), 2000 titik tengah pada domain [0, 100] | `defuzzification` |

### Fungsi Keanggotaan Input

| Variabel | Himpunan | Bentuk | Batas |
|---|---|---|---|
| Gaji (juta rupiah/bulan), domain [0, 30] | Rendah | Bahu kiri | (0, 0, 5, 12) |
| | Sedang | Segitiga | (5, 12, 25) |
| | Tinggi | Bahu kanan | (12, 25, 30, 30) |
| Persentase cicilan terhadap gaji (%), domain [0, 70] | Kecil | Bahu kiri | (0, 0, 10, 30) |
| | Sedang | Segitiga | (10, 30, 50) |
| | Besar | Bahu kanan | (30, 50, 70, 70) |

### Fungsi Keanggotaan Output (Risiko Kredit, domain [0, 100])

| Himpunan | Bentuk | Batas |
|---|---|---|
| Sangat Rendah | Bahu kiri | (0, 0, 10, 25) |
| Rendah | Segitiga | (15, 30, 45) |
| Sedang | Segitiga | (35, 50, 65) |
| Tinggi | Segitiga | (55, 70, 85) |
| Sangat Tinggi | Bahu kanan | (75, 90, 100, 100) |

### Basis Aturan (9 aturan)

| Gaji \ Cicilan | Kecil | Sedang | Besar |
|---|---|---|---|
| **Tinggi** | R1: Sangat Rendah | R2: Rendah | R3: Sedang |
| **Sedang** | R4: Rendah | R5: Sedang | R6: Tinggi |
| **Rendah** | R7: Sedang | R8: Tinggi | R9: Sangat Tinggi |

Contoh: R6 berbunyi *IF Gaji Sedang AND Cicilan Besar THEN Risiko Tinggi*. Semakin tinggi gaji dan semakin kecil cicilan, semakin rendah risikonya.

## Struktur Berkas

```
mamdani-credit-risk/
├── fuzzy_risiko_kredit.py                   Program utama (seluruh tahap fuzzy Mamdani)
├── risiko_kredit.xlsx                       Data input: 50 pengaju pinjaman
├── peringkat.xlsx                           Output: 10 pengaju terbaik
├── Readme.txt                               Cara menjalankan program (diminta soal)
├── Laporan_Tugas_Besar_Fuzzy_Systems.docx   Laporan (bisa diedit)
└── Laporan_Tugas_Besar_Fuzzy_Systems.pdf    Laporan versi PDF
```

## Alur Program

| Langkah | Fungsi | Keterangan |
|---|---|---|
| 1 | `baca_data` | Membaca 50 data pengaju dari `risiko_kredit.xlsx` |
| 2 | `fuzzification` | Menghitung derajat keanggotaan gaji dan persentase cicilan |
| 3 | `inferensi` | Mengevaluasi 9 aturan IF-THEN (MIN), lalu menggabungkan per himpunan output (MAX) |
| 4 | `defuzzification` | Menghitung skor risiko crisp dengan Centroid, dibulatkan 4 desimal |
| 5 | `tampilkan_peringkat` | Menampilkan 10 pengaju terbaik di terminal |
| 6 | `simpan_output` | Menyimpan 10 pengaju terbaik ke `peringkat.xlsx` |

Fungsi bantu `fungsi_bahu_kiri`, `fungsi_bahu_kanan`, `fungsi_segitiga`, dan `keanggotaan_output_risiko` menghitung derajat keanggotaan. Semua langkah dijalankan oleh `main`.

### Aturan Pengurutan (Kasus 1)

1. Skor risiko kredit terkecil.
2. Jika skor sama, persentase cicilan lebih kecil.
3. Jika masih sama, gaji lebih besar.

## Data Input

`risiko_kredit.xlsx` berisi 50 pengaju (P01 sampai P50) dengan tiga kolom: `ID`, `Gaji (juta rupiah/bulan)`, dan `Persentase cicilan terhadap gaji (%)`. Gaji berkisar 3,5 sampai 27,7 juta rupiah/bulan, sedangkan persentase cicilan berkisar 5% sampai 63%.

## Hasil

| Peringkat | ID | Gaji (juta rupiah/bulan) | Cicilan (%) | Skor |
|---:|---|---:|---:|---:|
| 1 | P40 | 25,5 | 5 | 9,2857 |
| 2 | P48 | 27,1 | 8 | 9,2857 |
| 3 | P39 | 27,7 | 10 | 9,2857 |
| 4 | P23 | 27,2 | 11 | 10,8131 |
| 5 | P49 | 17,2 | 14 | 27,6433 |
| 6 | P47 | 15,9 | 17 | 31,8245 |
| 7 | P18 | 12,5 | 12 | 32,0275 |
| 8 | P45 | 17,5 | 21 | 32,2490 |
| 9 | P30 | 8,7 | 7 | 39,5881 |
| 10 | P20 | 11,6 | 17 | 39,7423 |

P40, P48, dan P39 memiliki skor yang sama (9,2857), sehingga urutannya ditentukan oleh persentase cicilan yang lebih kecil. Analisis lengkap, termasuk skor yang sama di luar 10 besar, ada di laporan.

## Cara Menjalankan

Persyaratan: Python 3.8 atau lebih baru dan library `openpyxl` (hanya untuk membaca dan menulis file Excel).

```sh
pip install openpyxl
python fuzzy_risiko_kredit.py      # macOS/Linux: python3 fuzzy_risiko_kredit.py
```

Jalankan dari folder mana pun. Program mencari `risiko_kredit.xlsx` di folder yang sama dengan `fuzzy_risiko_kredit.py`, lalu menampilkan tabel berikut dan menulis `peringkat.xlsx` di folder itu juga.

```
======================================================================================
  10 PENGAJU PINJAMAN TERBAIK (SKOR RISIKO KREDIT TERKECIL - FUZZY MAMDANI)
======================================================================================
Peringkat |   ID   |  Gaji (jt/bln) |  Cicilan (%) |  Skor Risiko (CoG)
--------------------------------------------------------------------------------------
        1 |  P40   |           25.5 |           5% |             9.2857
        2 |  P48   |           27.1 |           8% |             9.2857
        ...
       10 |  P20   |           11.6 |          17% |            39.7423
======================================================================================
```

## Catatan

- Batas fungsi keanggotaan dan aturan adalah asumsi desain kelompok, bukan standar resmi perbankan. Alasan pemilihannya dijelaskan di laporan.
- `peringkat.xlsx` ditimpa setiap kali program dijalankan.
- Skor dibulatkan 4 desimal sebelum diurutkan.
- `Readme.txt` tetap disertakan karena diminta soal. README ini adalah ringkasan untuk halaman GitHub.

## Referensi

- Mamdani, E. H., & Assilian, S. (1975). An experiment in linguistic synthesis with a fuzzy logic controller. *International Journal of Man-Machine Studies, 7*(1), 1–13.
- Suyanto. (2022). *Fuzzy Systems* [Materi kuliah CSI-2E3 Kecerdasan Buatan, pekan 12–13]. S1 Data Sains, Fakultas Informatika, Universitas Telkom.
- Zadeh, L. A. (1965). Fuzzy sets. *Information and Control, 8*(3), 338–353.
