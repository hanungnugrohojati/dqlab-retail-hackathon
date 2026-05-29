# DQLab Retail Crisis and Recovery

Repository ini berisi solusi Python untuk soal **Hackathon DQLab Retail Crisis and Recovery**. Script utama akan membaca data transaksi penjualan dari file `data_penjualan.xlsx`, lalu menghasilkan insight produk **Rising Star**, rekomendasi **Potential Packaging**, dan dua visualisasi pertumbuhan produk.

## Table of Contents

1. [Ringkasan Project](#ringkasan-project)
2. [Output yang Dihasilkan](#output-yang-dihasilkan)
3. [Struktur Repository](#struktur-repository)
4. [Kebutuhan Environment](#kebutuhan-environment)
5. [Cara Instalasi Library](#cara-instalasi-library)
6. [Cara Menjalankan Script](#cara-menjalankan-script)
7. [Format Data Input](#format-data-input)
8. [Alur Analisis](#alur-analisis)
9. [Catatan Submit Hackathon](#catatan-submit-hackathon)
10. [Troubleshooting](#troubleshooting)

## Ringkasan Project

DQFresh Mart mengalami penurunan total penjualan, tetapi terdapat beberapa produk yang memiliki tren pertumbuhan tersembunyi. Project ini mencari produk yang memenuhi karakteristik **Rising Star**, yaitu produk yang moving average penjualannya naik konsisten tetapi tidak selalu terlihat dalam analisis top product biasa.

Selain itu, project ini juga mencari kombinasi produk yang berpotensi dijadikan bundling atau paket promosi menggunakan algoritma **Apriori** dan **association rules**.

## Output yang Dihasilkan

Saat script dijalankan dengan:

```bash
python solusi-retail.py
```

script akan menghasilkan tiga file berikut di working folder:

```text
retail_insight.xlsx
rising_star_index.png
rising_star_actual.png
```

Penjelasan output:

| File | Isi |
|---|---|
| `retail_insight.xlsx` | File Excel berisi sheet `Rising Star` dan `Potential Packaging` |
| `rising_star_index.png` | Grafik pertumbuhan relatif dengan normalisasi base 100 |
| `rising_star_actual.png` | Grafik nilai penjualan aktual produk rising star dan benchmark top sales |

## Struktur Repository

Struktur repository yang disarankan:

```text
.
├── solusi-retail.py
├── README.md
├── requirements.txt
├── .gitignore
├── .gitattributes
└── output/
    └── .gitkeep
```

File data `data_penjualan.xlsx` diletakkan di folder yang sama dengan `solusi-retail.py` saat script ingin dijalankan, tetapi tidak wajib di-commit ke GitHub jika dataset bersifat privat atau hanya untuk pengerjaan lokal.

## Kebutuhan Environment

Versi Python dan library yang digunakan mengikuti ketentuan soal:

| Komponen | Versi |
|---|---:|
| Python | 3.10 sampai 3.14 |
| pandas | 2.3.1 |
| matplotlib | 3.10.7 |
| mlxtend | 0.23.4 |
| openpyxl | 3.1.5 |

## Cara Instalasi Library

Disarankan menggunakan virtual environment atau Anaconda environment.

### Opsi 1: Menggunakan pip

```bash
python -m pip install -r requirements.txt
```

### Opsi 2: Install manual

```bash
python -m pip install pandas==2.3.1 matplotlib==3.10.7 mlxtend==0.23.4 openpyxl==3.1.5
```

### Opsi 3: Jika memakai Anaconda di Windows PowerShell

```powershell
conda activate base
python -m pip install -r requirements.txt
python solusi-retail.py
```

Jika command `python solusi-retail.py` masih mengarah ke Python lain, jalankan langsung dengan path Python Anaconda:

```powershell
& "C:\Users\<YourUsername>\anaconda3\python.exe" solusi-retail.py
```

## Cara Menjalankan Script

1. Pastikan file berikut berada di folder yang sama:

```text
solusi-retail.py
data_penjualan.xlsx
```

2. Jalankan script:

```bash
python solusi-retail.py
```

3. Jika berhasil, terminal akan menampilkan proses step-by-step seperti:

```text
[STEP 01] Mencari file transaksi di working folder
[STEP 02] Membaca file transaksi
[STEP 03] Menyiapkan dan membersihkan struktur data
[STEP 04] Membuat agregasi harian dan moving average 3 hari
[STEP 05] Mendeteksi produk Rising Star
[STEP 06] Membuat Potential Packaging dengan Apriori
[STEP 07] Menyimpan output Excel retail_insight.xlsx
[STEP 08] Membuat output grafik rising_star_index.png dan rising_star_actual.png
[STEP 09] Validasi output akhir
retail_insight.xlsx: ADA
rising_star_index.png: ADA
rising_star_actual.png: ADA
```

## Format Data Input

Script mencari file transaksi di working folder, terutama file:

```text
data_penjualan.xlsx
```

Kolom wajib pada dataset:

| Kolom | Keterangan |
|---|---|
| `nomor_struk` | Nomor invoice atau struk transaksi |
| `tgl_transaksi` | Tanggal transaksi |
| `kode_produk` | Kode produk |
| `nama_produk` | Nama produk |
| `jumlah_terjual` | Kuantitas produk terjual |
| `harga` | Harga satuan produk |
| `total_nilai` | Total nilai penjualan |

## Alur Analisis

Script utama memiliki alur berikut:

1. Membaca file transaksi dari working folder.
2. Validasi kolom wajib dan standardisasi tipe data.
3. Agregasi total nilai penjualan harian per produk.
4. Menghitung moving average 3 hari per produk.
5. Mendeteksi sesi tren naik minimal 12 hari berturut-turut.
6. Menghitung growth percentage produk rising star.
7. Membentuk basket transaksi berdasarkan nomor struk.
8. Menjalankan Apriori dengan minimum support 0.01.
9. Membentuk association rules dengan metric `lift` dan threshold minimal 1.
10. Memfilter rules yang melibatkan minimal satu produk rising star dan memiliki lift minimal 2.
11. Menyimpan hasil ke Excel.
12. Membuat grafik pertumbuhan relatif base 100.
13. Membuat grafik nilai penjualan aktual.

## Catatan Submit Hackathon

Untuk submit hackathon, yang dikirim melalui email hanya:

```text
solusi-retail.py
```

Jangan melampirkan file output berikut:

```text
retail_insight.xlsx
rising_star_index.png
rising_star_actual.png
data_penjualan.xlsx
```

Subjek email:

```text
Solusi hackathon untuk soal 'HACK-2026-PYTHON-01'
```

## Troubleshooting

### `ModuleNotFoundError: No module named 'openpyxl'`

Artinya Python yang dipakai belum memiliki library `openpyxl`. Jalankan:

```bash
python -m pip install openpyxl==3.1.5
```

atau install semua dependency:

```bash
python -m pip install -r requirements.txt
```

### `python solusi-retail.py` gagal, tetapi Anaconda berhasil

Cek Python yang aktif:

```powershell
where python
python --version
python -c "import sys; print(sys.executable)"
```

Jika bukan Python Anaconda, aktifkan environment:

```powershell
conda activate base
python solusi-retail.py
```

### File input tidak ditemukan

Pastikan `data_penjualan.xlsx` berada di folder yang sama dengan `solusi-retail.py` saat menjalankan script.
