# Bukti Perhitungan Manual Klasifikasi K-Nearest Neighbors (KNN, k=5) - Versi Final UAS
**Mata Kuliah**: Pengenalan Pola (Pattern Recognition)  
**Topik Proyek**: Klasifikasi Citra Biji Kacang (Almond, Mete, Pistachio) Berbasis Fitur Warna HSV dan Tekstur GLCM  

---

## 1. Konfigurasi Eksperimen & Hyperparameter
- **Dataset**: `dataset_fitur_hsv_glcm.xlsx` (158 sampel citra x 14 atribut: `Nama_File`, 12 Fitur Numerik, `Label`).
- **Dimensi Fitur**: 12 Fitur (6 HSV: Mean & Std Deviasi; 6 GLCM Haralick: Contrast, Dissimilarity, Homogeneity, Energy, Correlation, ASM).
- **Pembagian Data (Hold-Out)**: 80% Latih (126 citra) dan 20% Uji (32 citra) menggunakan `train_test_split(test_size=0.2, random_state=42)` tanpa stratifikasi.
- **Tuning Hyperparameter k**: 
  - Dilakukan HANYA pada 126 data latih dengan `StratifiedKFold(n_splits=5, shuffle=True, random_state=42)` dan `Pipeline(StandardScaler -> KNeighborsClassifier)`.
  - Grid pengujian: $k = 1, 2, \dots, 15$.
  - Hasil empiris: Seluruh $k \in [1, 15]$ menghasilkan rata-rata akurasi 100.00% (1.0000) dan standar deviasi 0.0000.
  - **Penetapan K_FINAL**: Ditetapkan **$k = 5$** karena bernilai ganjil (menghindari suara seri pada 3 kelas), lebih tahan terhadap noise dibandingkan $k=1$, dan konsisten dengan implementasi pada kode utama (`main.py`).
- **Fungsi Jarak & Pembobotan**: Euclidean Distance $d(x, y) = \sqrt{\sum (x_i - y_i)^2}$, pembobotan seragam (*uniform*).
- **Normalisasi Fitur**: Z-Score Standarisasi $z = (x - \mu) / \sigma$, parameter $\mu$ dan $\sigma$ dihitung **HANYA dari 126 data latih** (rumus `STDEVP` dengan pembagi $N$, $ddof=0$).
- **Aturan Pemutus Seri Voting**: Berdasarkan urutan alfabet kelas terawal (`Almond` < `Mete` < `Pistachio`), identik dengan algoritma scikit-learn.

---

## 2. Cara Menjalankan Skrip Otomasi
Jalankan skrip utama Python melalui terminal / command prompt:
```bash
python buat_bukti_manual.py
```
Skrip ini akan secara otomatis:
1. Membaca dataset dan membagi data secara konsisten (`dataset_split_train_test.xlsx`).
2. Menjalankan tuning parameter $k$ dan menetapkan `K_FINAL = 5`.
3. Melakukan evaluasi model hold-out dan validasi silang benchmark (`hasil_sklearn.xlsx`).
4. Menghasilkan visualisasi grafik beresolusi tinggi (300 DPI).
5. Membangun buku kerja Excel perhitungan manual lengkap dengan rumus hidup openpyxl (`Perhitungan_Manual_KNN.xlsx`).
6. Melakukan verifikasi otomatis melalui Microsoft Excel COM Engine.
7. Menyimpan seluruh catatan terminal ke `log_eksekusi.txt`.

---

## 3. Daftar Berkas Keluaran (Deliverables)
1. **`Perhitungan_Manual_KNN.xlsx`**: Buku kerja utama perhitungan manual berisi 11 lembar kerja:
   - `Ringkasan`: Konfigurasi sistem (sel B10 memuat nilai $k=5$), metadata sheet, dan alur metodologi.
   - `Tuning`: Tabel 5-fold CV untuk $k=1..15$ pada data latih, highlight baris $k=5$, status mengacu ke sel Ringkasan!$B$10.
   - `Data_Latih`: Data mentah 126 sampel latih (80%).
   - `Data_Uji`: Data mentah 32 sampel uji (20%).
   - `Normalisasi`: Parameter statistik data latih (`AVERAGE`, `STDEVP`), data latih & uji ternormalisasi, dan teori normalisasi.
   - `KNN_Satu_Sampel`: Demo interaktif 1 data uji (sel pemilih B5), jarak ke 126 data latih (`SQRT(SUMXMY2)`), 5 tetangga terdekat, proporsi mengacu ke sel K_FINAL, dan rincian kuadrat selisih 3 tetangga terdekat.
   - `Prediksi_Semua_Uji`: Matriks jarak lengkap 32x126, 5 label tetangga terdekat (SMALL 1..5), COUNTIF 5 label, voting alfabet, dan formula mengacu ke sel K_FINAL.
   - `Evaluasi`: Confusion matrix 3x3 (`COUNTIFS`), metrik per kelas (Precision, Recall, F1), rata-rata Macro & Weighted, serta selisih vs sklearn (0.0000).
   - `CV_Final`: Validasi silang 5-fold pada seluruh 158 data dengan $k=5$ (`AVERAGE`, `STDEVP`).
   - `Pembanding`: Komparasi model KNN ($k=5$) vs SVM (RBF, C=1) vs Random Forest (n=100) dengan catatan library.
   - `Analisis_Salah`: Investigasi evaluasi uji & analisis mendalam 3 sampel dengan margin pemisah spasial paling kritis.
2. **`dataset_split_train_test.xlsx`**: Dataset 158 baris dengan kolom penanda `Split` (`Latih` / `Uji`).
3. **`hasil_sklearn.xlsx`**: Rekapitulasi komparasi sklearn (prediksi uji, confusion matrix, classification report, tuning k, CV final, model benchmark).
4. **`tuning_k.png`**: Grafik kurva tuning rata-rata akurasi CV vs nilai $k$ dengan error bar standar deviasi (menandai $k=5$).
5. **`confusion_matrix.png`**: Grafik heatmap confusion matrix data uji (KNN, $k=5$).
6. **`metrik_per_kelas.png`**: Grafik bar perbandingan Precision, Recall, dan F1-Score per kelas (KNN, $k=5$).
7. **`log_eksekusi.txt`**: Rekaman log eksekusi terminal lengkap dari awal hingga verifikasi akhir.
8. **`README.md`**: Berkas dokumentasi ini.

---

## 4. Ringkasan Kinerja & Temuan Evaluasi
- **Akurasi Pengujian Hold-Out**: **100.00%** (32/32 data uji terklasifikasi sesuai label aslinya pada dataset ini).
- **Validasi Silang Final (5-Fold CV pada 158 Citra)**:
  - Rata-rata Akurasi: **100.00%** (1.0000)
  - Standar Deviasi Akurasi: **0.0000**
  - Rata-rata Macro-F1: **1.0000**
- **Perbandingan dengan Algoritma Benchmark**:
  - **KNN ($k=5$)**: Akurasi Hold-Out 100.00% | CV Akurasi 100.00% ± 0.0000
  - **SVM (RBF, C=1.0)**: Akurasi Hold-Out 100.00% | CV Akurasi 100.00% ± 0.0000
  - **Random Forest (n=100)**: Akurasi Hold-Out 100.00% | CV Akurasi 100.00% ± 0.0000
  *(Catatan: SVM dan Random Forest dihitung menggunakan library scikit-learn sebagai benchmark dan tidak diturunkan secara manual).*
- **Catatan Ruang Lingkup & Karakteristik Data**:
  Akurasi tinggi yang dicapai menunjukkan bahwa kombinasi fitur warna HSV dan tekstur GLCM pada dataset ini membuat ketiga kelas mudah dipisahkan. Namun, hasil pengujian ini hanya berlaku untuk kondisi dataset saat ini dan belum diuji pada citra dengan variasi pencahayaan ekstrem, bayangan, atau sudut pengambilan gambar di luar kondisi laboratorium.

---

## 5. Lingkungan & Versi Pustaka Python
Pengujian dan komputasi dijalankan pada lingkungan sistem:
- **Python**: 3.13.9
- **pandas**: 3.0.6
- **numpy**: 2.5.3
- **scikit-learn**: 1.9.1
- **openpyxl**: 3.1.5
- **matplotlib**: 3.11.2
