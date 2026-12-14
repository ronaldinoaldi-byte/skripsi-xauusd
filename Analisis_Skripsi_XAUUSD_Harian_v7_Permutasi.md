Analisis Skripsi: Prediksi Arah Pergerakan Harga Harian XAU/USD
================
Defaullo Andrean Ronaldino Benge (231064018)
15-12-2026

- [Petunjuk](#petunjuk)
- [Langkah 0. Persiapan](#langkah-0-persiapan)
- [Langkah 1. Input dan audit data (subbab
  4.1.1)](#langkah-1-input-dan-audit-data-subbab-411)
- [Langkah 2. Statistik deskriptif log return dan volatilitas (subbab
  4.1.2)](#langkah-2-statistik-deskriptif-log-return-dan-volatilitas-subbab-412)
  - [2a. Statistik per tahun dan statistik log
    return](#2a-statistik-per-tahun-dan-statistik-log-return)
  - [2b. Grafik log return harian dan volatilitas 20
    hari](#2b-grafik-log-return-harian-dan-volatilitas-20-hari)
  - [2c. Grafik harga penutupan
    harian](#2c-grafik-harga-penutupan-harian)
- [Langkah 3. Pembentukan variabel X dan Y (subbab
  4.2)](#langkah-3-pembentukan-variabel-x-dan-y-subbab-42)
  - [3a. 12 variabel teknikal](#3a-12-variabel-teknikal)
  - [3b. 8 variabel eksogen](#3b-8-variabel-eksogen)
  - [3c. Menggabungkan X dan Y](#3c-menggabungkan-x-dan-y)
- [Langkah 4. Pembagian data, standardisasi, lipatan, dan VIF (subbab
  4.3)](#langkah-4-pembagian-data-standardisasi-lipatan-dan-vif-subbab-43)
- [Langkah 5. Perubahan distribusi variabel X (subbab
  4.4)](#langkah-5-perubahan-distribusi-variabel-x-subbab-44)
  - [5a. PSI (persamaan 22)](#5a-psi-persamaan-22)
  - [5b. Uji Kolmogorov-Smirnov (persamaan
    23)](#5b-uji-kolmogorov-smirnov-persamaan-23)
  - [5c. Kelompok volatilitas](#5c-kelompok-volatilitas)
- [Langkah 6. Model individual satu per satu (subbab
  4.5)](#langkah-6-model-individual-satu-per-satu-subbab-45)
  - [6.1 Regresi logistik (LR)](#61-regresi-logistik-lr)
  - [6.2 Random forest (RF)](#62-random-forest-rf)
  - [6.3 Support vector machine kernel RBF
    (SVM)](#63-support-vector-machine-kernel-rbf-svm)
  - [6.4 XGBoost (XGB)](#64-xgboost-xgb)
- [Langkah 7. Ensemble satu per satu (subbab
  4.6)](#langkah-7-ensemble-satu-per-satu-subbab-46)
  - [7.1 Hard voting (HV)](#71-hard-voting-hv)
  - [7.2 Soft voting (SV)](#72-soft-voting-sv)
  - [7.3 Stacking (STK)](#73-stacking-stk)
- [Langkah 8. Perbandingan semua model, model pembanding, dan uji
  ensemble vs individual (subbab
  4.6.4)](#langkah-8-perbandingan-semua-model-model-pembanding-dan-uji-ensemble-vs-individual-subbab-464)
  - [8a. Hiperparameter terpilih](#8a-hiperparameter-terpilih)
  - [8b. Tabel perbandingan kinerja](#8b-tabel-perbandingan-kinerja)
  - [8c. Menyatukan peluang dan kelas
    prediksi](#8c-menyatukan-peluang-dan-kelas-prediksi)
  - [8d. Grafik MCC semua model](#8d-grafik-mcc-semua-model)
  - [8e. Fungsi uji permutasi](#8e-fungsi-uji-permutasi)
  - [8f. Uji permutasi berpasangan: ensemble vs model individual
    (static)](#8f-uji-permutasi-berpasangan-ensemble-vs-model-individual-static)
- [Langkah 9. Uji permutasi MCC: apakah model lebih baik daripada
  kebetulan? (subbab
  4.7)](#langkah-9-uji-permutasi-mcc-apakah-model-lebih-baik-daripada-kebetulan-subbab-47)
- [Langkah 10. Pengaruh awal periode data latih: uji antarskenario
  (subbab
  4.8)](#langkah-10-pengaruh-awal-periode-data-latih-uji-antarskenario-subbab-48)
- [Langkah 11. Perbandingan pendekatan static dan adaptive (subbab
  4.9)](#langkah-11-perbandingan-pendekatan-static-dan-adaptive-subbab-49)
  - [11a. Uji permutasi berpasangan: adaptive vs
    static](#11a-uji-permutasi-berpasangan-adaptive-vs-static)
  - [11b. Akurasi bergulir static dan
    adaptive](#11b-akurasi-bergulir-static-dan-adaptive)
  - [11c. Kinerja dan uji pada kelompok
    volatilitas](#11c-kinerja-dan-uji-pada-kelompok-volatilitas)
- [Langkah 12. Variabel yang berhubungan dengan arah pergerakan harga
  (subbab
  4.10)](#langkah-12-variabel-yang-berhubungan-dengan-arah-pergerakan-harga-subbab-410)
  - [12a. Uji Wald, uji rasio kemungkinan, dan odds ratio (persamaan
    51–54)](#12a-uji-wald-uji-rasio-kemungkinan-dan-odds-ratio-persamaan-5154)
  - [12b. Variable importance](#12b-variable-importance)
  - [12c. Nilai SHAP XGBoost (persamaan
    58)](#12c-nilai-shap-xgboost-persamaan-58)
  - [12d. Uji kepekaan tanpa tick
    volume](#12d-uji-kepekaan-tanpa-tick-volume)
- [Langkah 13. Ilustrasi evaluasi ekonomi (subbab
  4.11)](#langkah-13-ilustrasi-evaluasi-ekonomi-subbab-411)
- [Langkah 14. Ringkasan dan penyimpanan
  hasil](#langkah-14-ringkasan-dan-penyimpanan-hasil)

# Petunjuk

**Cara menjalankan**

1.  Taruh berkas ini satu folder dengan
    `Data_Mentah_Skripsi_XAUUSD_Harian.xlsx`.
2.  Pasang paket sekali saja dengan perintah di Langkah 0 (jalankan di
    Console).
3.  Tekan **Knit**. Seluruh proses memakan waktu sekitar 10 menit.
4.  Semua tabel tersimpan dalam satu berkas Excel
    `hasil_v7/Hasil_Analisis_Skripsi_XAUUSD.xlsx` (satu lembar untuk
    setiap tabel) dan grafik di folder `hasil_v7/gambar` (PNG).

**Urutan langkah** mengikuti urutan subbab pada Bab IV:

| Langkah | Isi | Subbab |
|----|----|----|
| 0 | Persiapan: paket dan fungsi bantu | – |
| 1 | Input dan audit data | 4.1.1 |
| 2 | Statistik deskriptif log return dan volatilitas | 4.1.2 |
| 3 | Pembentukan variabel X dan Y, distribusi Y, dan statistik deskriptif X | 4.2 |
| 4 | Pembagian data (skenario A, B, C), standardisasi, lipatan validasi silang, dan VIF | 4.3 |
| 5 | Perubahan distribusi: PSI, uji Kolmogorov-Smirnov, dan kelompok volatilitas | 4.4 |
| 6 | Model individual satu per satu: LR, RF, SVM, XGBoost | 4.5 |
| 7 | Ensemble satu per satu: hard voting, soft voting, stacking | 4.6.1–4.6.3 |
| 8 | Perbandingan semua model, model pembanding, dan uji ensemble vs individual | 4.6.4 |
| 9 | Uji permutasi MCC | 4.7 |
| 10 | Pengaruh awal periode data latih (uji antarskenario) | 4.8 |
| 11 | Static vs adaptive: uji berpasangan, akurasi bergulir, kelompok volatilitas | 4.9 |
| 12 | Variabel: uji Wald, uji rasio kemungkinan, odds ratio, variable importance, SHAP, uji kepekaan | 4.10 |
| 13 | Ilustrasi evaluasi ekonomi | 4.11 |
| 14 | Ringkasan dan penyimpanan hasil | – |

------------------------------------------------------------------------

# Langkah 0. Persiapan

Pasang paket **sekali saja** (salin ke Console R 4.5.0):

``` r
install.packages(c("readxl", "TTR", "zoo", "ranger", "e1071", "xgboost",
                   "pROC", "ggplot2", "knitr", "rmarkdown", "openxlsx"))
```

``` r
library(readxl)    # membaca Excel
library(TTR)       # indikator ATR dan MACD
library(zoo)       # perhitungan bergulir (rolling)
library(ranger)    # random forest
library(e1071)     # SVM
library(xgboost)   # XGBoost
library(pROC)      # ROC-AUC
library(ggplot2)   # grafik
library(knitr)     # tabel di laporan
library(openxlsx)  # menyimpan tabel ke Excel

set.seed(42)       # supaya hasil selalu sama
alpha  <- 0.05     # taraf signifikansi
B_perm <- 9999     # banyaknya pengacakan pada uji permutasi

dir.create("hasil_v7/gambar", recursive = TRUE, showWarnings = FALSE)
```

Fungsi bantu yang dipakai berulang kali:

``` r
# Semua tabel dikumpulkan di sini, lalu disimpan ke satu berkas Excel pada Langkah 14
tabel_excel <- list()
simpan_tabel <- function(tabel, nama) {
  tabel_excel[[nama]] <<- tabel
}

# Simpan grafik ke PNG (lebar 14 cm = lebar teks halaman skripsi)
simpan_gambar <- function(grafik, nama, tinggi = 4) {
  ggsave(paste0("hasil_v7/gambar/", nama, ".png"), grafik, width = 5.5, height = tinggi, dpi = 300)
}

# Tema grafik: latar putih, huruf serif, warna kontras agar tetap terbaca bila dicetak hitam-putih
tema <- theme_bw(base_family = "serif", base_size = 11) +
  theme(panel.grid.minor = element_blank(), legend.position = "bottom")
warna_pendekatan <- c("Static" = "#0B3C8C", "Adaptive" = "#D55E00")

# Keputusan uji
keputusan <- function(p) ifelse(p < alpha, "Tolak H0", "Gagal tolak H0")

# Matthews correlation coefficient (MCC)
mcc <- function(aktual, prediksi) {
  TP <- sum(aktual == 1 & prediksi == 1)
  TN <- sum(aktual == 0 & prediksi == 0)
  FP <- sum(aktual == 0 & prediksi == 1)
  FN <- sum(aktual == 1 & prediksi == 0)
  penyebut <- sqrt(as.numeric(TP + FP) * (TP + FN) * (TN + FP) * (TN + FN))
  if (penyebut == 0) return(0)
  (TP * TN - FP * FN) / penyebut
}

# Log loss: hanya dipakai sebagai kriteria memilih hiperparameter (subbab 2.3.7)
log_loss <- function(aktual, peluang) {
  peluang <- pmin(pmax(peluang, 1e-6), 1 - 1e-6)
  -mean(aktual * log(peluang) + (1 - aktual) * log(1 - peluang))
}

# Matriks konfusi dari Y aktual (0/1) dan peluang bullish (ambang 0,5)
matriks_konfusi <- function(aktual, peluang) {
  table(Aktual = factor(aktual, levels = c(1, 0)),
        Prediksi = factor(ifelse(peluang > 0.5, 1, 0), levels = c(1, 0)))
}

# Ukuran kinerja (subbab 2.5.4) dari Y aktual (0/1) dan peluang bullish
hitung_metrik <- function(aktual, peluang, ada_peluang = TRUE) {
  prediksi <- ifelse(peluang > 0.5, 1, 0)
  TP <- sum(aktual == 1 & prediksi == 1); TN <- sum(aktual == 0 & prediksi == 0)
  FP <- sum(aktual == 0 & prediksi == 1); FN <- sum(aktual == 1 & prediksi == 0)
  recall       <- TP / (TP + FN)
  spesifisitas <- TN / (TN + FP)
  presisi      <- ifelse(TP + FP > 0, TP / (TP + FP), 0)
  data.frame(n = length(aktual), TP, FN, FP, TN,
             Akurasi = (TP + TN) / length(aktual),
             Balanced_accuracy = (recall + spesifisitas) / 2,
             MCC = mcc(aktual, prediksi),
             ROC_AUC = if (ada_peluang) as.numeric(auc(aktual, peluang, levels = c(0, 1), direction = "<", quiet = TRUE)) else NA,
             Presisi = presisi, Recall = recall,
             F1 = ifelse(presisi + recall > 0, 2 * presisi * recall / (presisi + recall), 0))
}
kolom_tampil <- c("Model", "Skenario", "Pendekatan", "Akurasi", "Balanced_accuracy", "MCC", "ROC_AUC")
```

------------------------------------------------------------------------

# Langkah 1. Input dan audit data (subbab 4.1.1)

**Yang dilakukan:** membaca 4 lembar Excel, lalu memeriksa periode,
duplikasi, nilai hilang, konsistensi OHLC, selang antarhari, spread, dan
kecocokan tanggal antardata.

``` r
file_data <- "Data_Mentah_Skripsi_XAUUSD_Harian.xlsx"

emas  <- as.data.frame(read_excel(file_data, sheet = "XAUUSD_D1"))
eur   <- as.data.frame(read_excel(file_data, sheet = "EURUSD_D1"))
jpy   <- as.data.frame(read_excel(file_data, sheet = "USDJPY_D1"))
yield <- as.data.frame(read_excel(file_data, sheet = "Imbal_Hasil_Riil"))

emas$Tanggal  <- as.Date(emas$Tanggal)
eur$Tanggal   <- as.Date(eur$Tanggal)
jpy$Tanggal   <- as.Date(jpy$Tanggal)
yield$Tanggal <- as.Date(yield$Tanggal)

# urutkan dari tanggal paling lama
emas  <- emas[order(emas$Tanggal), ]
eur   <- eur[order(eur$Tanggal), ]
jpy   <- jpy[order(jpy$Tanggal), ]
yield <- yield[order(yield$Tanggal), ]

head(emas, 3)
```

    ##      Tanggal    Open    High
    ## 1 2022-01-03 1830.63 1831.82
    ## 2 2022-01-04 1802.46 1816.74
    ## 3 2022-01-05 1813.84 1829.60
    ##       Low   Close TickVolume
    ## 1 1798.32 1801.20      87227
    ## 2 1798.51 1814.36      95966
    ## 3 1808.32 1810.53      91086
    ##   Spread_median_poin
    ## 1                  5
    ## 2                  5
    ## 3                  5

``` r
n <- nrow(emas)
selang <- as.numeric(diff(emas$Tanggal))
ohlc_salah <- emas$High < pmax(emas$Open, emas$Close) | emas$Low > pmin(emas$Open, emas$Close)

audit <- data.frame(
  Pemeriksaan = c("Jumlah hari", "Tanggal awal", "Tanggal akhir", "Tanggal ganda", "Nilai hilang",
                  "OHLC tidak konsisten", "Selang 1 hari", "Selang 3 hari (akhir pekan)",
                  "Selang lain (hari libur)", "Median spread (poin)", "Maksimum spread (poin)",
                  "Candle doji", "Hari tanpa data EUR/USD", "Hari tanpa data USD/JPY"),
  Hasil = c(n, format(min(emas$Tanggal)), format(max(emas$Tanggal)),
            sum(duplicated(emas$Tanggal)), sum(is.na(emas)), sum(ohlc_salah),
            sum(selang == 1), sum(selang == 3), sum(!selang %in% c(1, 3)),
            median(emas$Spread_median_poin), max(emas$Spread_median_poin), sum(emas$Close == emas$Open),
            sum(!emas$Tanggal %in% eur$Tanggal), sum(!emas$Tanggal %in% jpy$Tanggal)))
kable(audit, caption = "Audit data")
```

| Pemeriksaan                 | Hasil      |
|:----------------------------|:-----------|
| Jumlah hari                 | 1237       |
| Tanggal awal                | 2022-01-03 |
| Tanggal akhir               | 2026-10-16 |
| Tanggal ganda               | 0          |
| Nilai hilang                | 0          |
| OHLC tidak konsisten        | 0          |
| Selang 1 hari               | 983        |
| Selang 3 hari (akhir pekan) | 240        |
| Selang lain (hari libur)    | 13         |
| Median spread (poin)        | 5          |
| Maksimum spread (poin)      | 33         |
| Candle doji                 | 0          |
| Hari tanpa data EUR/USD     | 0          |
| Hari tanpa data USD/JPY     | 0          |

Audit data

``` r
simpan_tabel(audit, "1_audit_data")
```

------------------------------------------------------------------------

# Langkah 2. Statistik deskriptif log return dan volatilitas (subbab 4.1.2)

## 2a. Statistik per tahun dan statistik log return

Kemencengan dan kurtosis dihitung dengan persamaan (21) di Bab II.

``` r
emas$log_return <- c(NA, diff(log(emas$Close)))
emas$bullish    <- as.integer(emas$Close > emas$Open)
emas$tahun      <- format(emas$Tanggal, "%Y")

kemencengan <- function(r) { rc <- r - mean(r); mean(rc^3) / mean(rc^2)^1.5 }
kurtosis    <- function(r) { rc <- r - mean(r); mean(rc^4) / mean(rc^2)^2 }

per_tahun <- data.frame()
for (th in unique(emas$tahun)) {
  z <- emas[emas$tahun == th, ]
  r_th <- na.omit(z$log_return)
  per_tahun <- rbind(per_tahun, data.frame(
    Tahun = th, Jumlah_hari = nrow(z), Persen_bullish = 100 * mean(z$bullish),
    Rata_rata = mean(r_th), Simpangan_baku = sd(r_th), Kemencengan = kemencengan(r_th),
    Kurtosis = kurtosis(r_th), Minimum = min(r_th), Maksimum = max(r_th),
    Close_awal = z$Close[1], Close_akhir = z$Close[nrow(z)]))
}
kable(per_tahun, digits = 4, caption = "Statistik log return per tahun")
```

| Tahun | Jumlah_hari | Persen_bullish | Rata_rata | Simpangan_baku | Kemencengan | Kurtosis | Minimum | Maksimum | Close_awal | Close_akhir |
|:---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| 2022 | 258 | 51.9380 | 0.0000 | 0.0093 | 0.0544 | 3.7930 | -0.0286 | 0.0310 | 1801.20 | 1823.55 |
| 2023 | 257 | 49.4163 | 0.0005 | 0.0083 | 0.4919 | 5.0555 | -0.0248 | 0.0352 | 1839.47 | 2063.03 |
| 2024 | 259 | 54.8263 | 0.0009 | 0.0095 | -0.6759 | 4.3683 | -0.0353 | 0.0206 | 2058.91 | 2624.43 |
| 2025 | 258 | 56.9767 | 0.0019 | 0.0120 | -0.5072 | 5.5818 | -0.0546 | 0.0345 | 2657.98 | 4318.82 |
| 2026 | 205 | 58.0488 | -0.0002 | 0.0186 | -0.6594 | 5.9543 | -0.0939 | 0.0599 | 4332.35 | 4168.77 |

Statistik log return per tahun

``` r
simpan_tabel(per_tahun, "2_statistik_per_tahun")

r <- diff(log(emas$Close))     # log return harian
statistik_r <- data.frame(
  Statistik = c("n", "Rata-rata", "Simpangan baku", "Kemencengan", "Kurtosis", "Kurtosis berlebih",
                "Minimum", "Maksimum", "Persen hari bullish"),
  Nilai = c(length(r), mean(r), sd(r), kemencengan(r), kurtosis(r), kurtosis(r) - 3,
            min(r), max(r), 100 * mean(emas$bullish)))
kable(statistik_r, digits = 6, caption = "Statistik log return harian seluruh periode")
```

| Statistik           |       Nilai |
|:--------------------|------------:|
| n                   | 1236.000000 |
| Rata-rata           |    0.000679 |
| Simpangan baku      |    0.011770 |
| Kemencengan         |   -0.610843 |
| Kurtosis            |    8.402302 |
| Kurtosis berlebih   |    5.402302 |
| Minimum             |   -0.093898 |
| Maksimum            |    0.059917 |
| Persen hari bullish |   54.082458 |

Statistik log return harian seluruh periode

``` r
simpan_tabel(statistik_r, "2_statistik_log_return")

cat("Tanggal log return terendah :", format(emas$Tanggal[which.min(emas$log_return)]), "\n")
```

    ## Tanggal log return terendah : 2026-01-30

``` r
cat("Tanggal log return tertinggi:", format(emas$Tanggal[which.max(emas$log_return)]), "\n")
```

    ## Tanggal log return tertinggi: 2026-02-03

## 2b. Grafik log return harian dan volatilitas 20 hari

``` r
emas$vol20_persen <- 100 * rollapplyr(emas$log_return, 20, sd, fill = NA)

data_grafik_r <- rbind(
  data.frame(Tanggal = emas$Tanggal, Nilai = 100 * emas$log_return, Panel = "(a) Log return harian (%)"),
  data.frame(Tanggal = emas$Tanggal, Nilai = emas$vol20_persen,     Panel = "(b) Simpangan baku log return 20 hari (%)"))
g_return <- ggplot(na.omit(data_grafik_r), aes(Tanggal, Nilai)) +
  geom_line(colour = "#0B3C8C", linewidth = 0.4) +
  facet_wrap(~ Panel, ncol = 1, scales = "free_y") +
  labs(x = "Tanggal", y = NULL) + tema
g_return
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/langkah-2b-1.png)<!-- -->

``` r
simpan_gambar(g_return, "IV_1_log_return_volatilitas", tinggi = 4.8)
```

## 2c. Grafik harga penutupan harian

``` r
g_harga <- ggplot(emas, aes(Tanggal, Close)) +
  geom_line(colour = "#0B3C8C", linewidth = 0.5) +
  labs(x = "Tanggal", y = "Harga penutupan (USD/troy ounce)") + tema
g_harga
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/langkah-2c-1.png)<!-- -->

``` r
simpan_gambar(g_harga, "IV_harga_penutupan", tinggi = 3.2)
```

------------------------------------------------------------------------

# Langkah 3. Pembentukan variabel X dan Y (subbab 4.2)

- **Y** = arah pergerakan harga hari t+1: 1 jika Close \> Open
  (bullish), 0 jika tidak.
- **X** = 20 variabel yang hanya memakai data sampai hari t (Tabel
  III.5).

## 3a. 12 variabel teknikal

``` r
O  <- emas$Open
H  <- emas$High
L  <- emas$Low
C  <- emas$Close
TV <- as.numeric(emas$TickVolume)

# fungsi bantu
sd_bergulir <- function(x, w) rollapplyr(x, w, sd, fill = NA)              # SD w hari terakhir
momentum    <- function(k) c(rep(NA, k), log(C[(k + 1):n] / C[1:(n - k)]))  # ln(C_t / C_(t-k))

logret   <- c(NA, diff(log(C)))
mom2     <- momentum(2)
mom5     <- momentum(5)
mom10    <- momentum(10)
mom20    <- momentum(20)
vol20    <- sd_bergulir(logret, 20)
volratio <- sd_bergulir(logret, 5) / vol20
atr14rel <- ATR(cbind(H, L, C), n = 14, maType = "SMA")[, "atr"] / C
macd     <- MACD(C, nFast = 12, nSlow = 26, nSig = 9, maType = "EMA")[, "macd"] / C
rentang  <- ifelse(H - L == 0, NA, H - L)
losh     <- (pmin(O, C) - L) / rentang
relvol   <- TV / rollmeanr(TV, 20, fill = NA)
dlogvol  <- c(NA, diff(log(TV)))
```

## 3b. 8 variabel eksogen

- Kurs: harga penutupan terakhir yang tersedia pada tanggal emas.
- Imbal hasil riil: nilai bertanggal **sebelum** hari t.

``` r
# EUR/USD dan USD/JPY pada tanggal emas
pos_eur <- findInterval(emas$Tanggal, eur$Tanggal)
pos_jpy <- findInterval(emas$Tanggal, jpy$Tanggal)
pos_eur[pos_eur == 0] <- NA
pos_jpy[pos_jpy == 0] <- NA
EURUSD <- eur$Close[pos_eur]
USDJPY <- jpy$Close[pos_jpy]

perubahan_log <- function(v, k) c(rep(NA, k), log(v[(k + 1):n] / v[1:(n - k)]))
eur_ret   <- perubahan_log(EURUSD, 1)
eur_mom5  <- perubahan_log(EURUSD, 5)
jpy_ret   <- perubahan_log(USDJPY, 1)
jpy_mom20 <- perubahan_log(USDJPY, 20)

# Imbal hasil riil: ambil rilis terakhir sebelum hari t
pos_y <- findInterval(emas$Tanggal - 1, yield$Tanggal)
pos_y[pos_y == 0] <- NA
y10   <- yield[["10 YR"]]
m_y   <- length(y10)
ry10     <- y10[pos_y]
ry10_d1  <- (y10 - c(NA, y10[1:(m_y - 1)]))[pos_y]
ry10_d5  <- (y10 - c(rep(NA, 5), y10[1:(m_y - 5)]))[pos_y]
ry_slope <- (yield[["30 YR"]] - yield[["5 YR"]])[pos_y]
```

## 3c. Menggabungkan X dan Y

Baris t berisi X hari t dan Y hari t+1. Baris pemanasan (X belum
lengkap) dibuang.

``` r
nama_x <- c("logret", "mom2", "mom5", "mom10", "mom20", "macd", "vol20", "volratio", "atr14rel",
            "losh", "relvol", "dlogvol", "eur_ret", "eur_mom5", "jpy_ret", "jpy_mom20",
            "ry10", "ry10_d1", "ry10_d5", "ry_slope")
x_teknikal <- nama_x[1:12]

semua_x <- data.frame(logret, mom2, mom5, mom10, mom20, macd, vol20, volratio, atr14rel,
                      losh, relvol, dlogvol, eur_ret, eur_mom5, jpy_ret, jpy_mom20,
                      ry10, ry10_d1, ry10_d5, ry_slope)
semua_x <- as.data.frame(lapply(semua_x, as.numeric))
semua_x[sapply(semua_x, is.infinite)] <- NA

data_model <- data.frame(
  tanggal_x    = emas$Tanggal[1:(n - 1)],                        # tanggal hari t
  tanggal      = emas$Tanggal[2:n],                              # tanggal hari t+1
  Y            = as.integer(emas$Close[2:n] > emas$Open[2:n]),
  persistensi  = as.integer(emas$Close[1:(n - 1)] > emas$Open[1:(n - 1)]),  # arah hari t
  open_besok   = emas$Open[2:n],
  close_besok  = emas$Close[2:n],
  spread_besok = emas$Spread_median_poin[2:n],
  semua_x[1:(n - 1), ])
data_model <- data_model[complete.cases(data_model), ]
rownames(data_model) <- NULL

X <- data_model[, nama_x]
Y <- data_model$Y

cat("Jumlah baris siap model:", nrow(data_model), "\n")
```

    ## Jumlah baris siap model: 1211

``` r
cat("Baris pertama: X tanggal", format(data_model$tanggal_x[1]), "-> Y tanggal", format(data_model$tanggal[1]), "\n")
```

    ## Baris pertama: X tanggal 2022-02-07 -> Y tanggal 2022-02-08

``` r
cat("Baris pemanasan yang dibuang:", (n - 1) - nrow(data_model), "\n")
```

    ## Baris pemanasan yang dibuang: 25

``` r
# Distribusi Y (0 = bearish, 1 = bullish)
distribusi_y <- data.frame(Y = c("0 (bearish)", "1 (bullish)"), Jumlah = as.vector(table(Y)),
                           Persen = round(100 * as.vector(prop.table(table(Y))), 2))
print(distribusi_y)
```

    ##             Y Jumlah Persen
    ## 1 0 (bearish)    556  45.91
    ## 2 1 (bullish)    655  54.09

``` r
simpan_tabel(distribusi_y, "3_distribusi_Y")

# Contoh hasil pembentukan variabel: tiga baris pertama (X hari t, Y hari t+1)
contoh_xy <- data.frame(Variabel = c("Tanggal X (hari t)", "Tanggal Y (hari t+1)", nama_x, "Y"),
                        rbind(format(data_model$tanggal_x[1:3]), format(data_model$tanggal[1:3]),
                              t(signif(as.matrix(X[1:3, ]), 4)), Y[1:3]))
names(contoh_xy) <- c("Variabel", "Baris 1", "Baris 2", "Baris 3")
print(contoh_xy, row.names = FALSE)
```

    ##              Variabel    Baris 1
    ##    Tanggal X (hari t) 2022-02-07
    ##  Tanggal Y (hari t+1) 2022-02-08
    ##                logret   0.006967
    ##                  mom2   0.008606
    ##                  mom5    0.01305
    ##                 mom10   -0.01238
    ##                 mom20    0.01038
    ##                  macd -9.469e-05
    ##                 vol20   0.006792
    ##              volratio     0.4311
    ##              atr14rel      0.011
    ##                  losh    0.04395
    ##                relvol     0.9781
    ##               dlogvol   -0.01744
    ##               eur_ret -0.0008299
    ##              eur_mom5     0.0184
    ##               jpy_ret -0.0007904
    ##             jpy_mom20 -0.0009727
    ##                  ry10      -0.48
    ##               ry10_d1       0.08
    ##               ry10_d5       0.18
    ##              ry_slope       1.06
    ##                     Y          1
    ##     Baris 2    Baris 3
    ##  2022-02-08 2022-02-09
    ##  2022-02-09 2022-02-10
    ##    0.003044   0.003739
    ##     0.01001   0.006783
    ##     0.01386    0.01429
    ##    -0.01179   0.007684
    ##    0.002522   0.003679
    ##  -5.284e-05 -3.239e-06
    ##    0.006374   0.006403
    ##      0.4588     0.4608
    ##     0.01019    0.01012
    ##      0.4332    0.09214
    ##      0.8487     0.7885
    ##     -0.1449   -0.07643
    ##    -0.00224   0.000613
    ##     0.01274    0.01054
    ##    0.003842 -4.328e-05
    ##    0.002123   0.007821
    ##       -0.48      -0.46
    ##           0       0.02
    ##        0.17       0.16
    ##        1.04       1.01
    ##           1          0

``` r
simpan_tabel(contoh_xy, "3_contoh_baris_XY")

statdes_x <- data.frame(Variabel = nama_x,
                        Kelompok = ifelse(nama_x %in% x_teknikal, "Teknikal", "Eksogen"),
                        Rata_rata = sapply(X, mean), Simpangan_baku = sapply(X, sd),
                        Minimum = sapply(X, min), Median = sapply(X, median), Maksimum = sapply(X, max))
kable(statdes_x, digits = 5, row.names = FALSE, caption = "Statistik deskriptif 20 variabel X")
```

| Variabel  | Kelompok | Rata_rata | Simpangan_baku |  Minimum |   Median | Maksimum |
|:----------|:---------|----------:|---------------:|---------:|---------:|---------:|
| logret    | Teknikal |   0.00069 |        0.01185 | -0.09390 |  0.00100 |  0.05992 |
| mom2      | Teknikal |   0.00137 |        0.01665 | -0.14329 |  0.00131 |  0.07790 |
| mom5      | Teknikal |   0.00345 |        0.02543 | -0.12767 |  0.00348 |  0.11412 |
| mom10     | Teknikal |   0.00684 |        0.03508 | -0.15379 |  0.00499 |  0.15754 |
| mom20     | Teknikal |   0.01384 |        0.04879 | -0.17111 |  0.01115 |  0.22172 |
| macd      | Teknikal |   0.00016 |        0.00045 | -0.00117 |  0.00020 |  0.00121 |
| vol20     | Teknikal |   0.01076 |        0.00498 |  0.00381 |  0.00938 |  0.03638 |
| volratio  | Teknikal |   0.95172 |        0.32093 |  0.23252 |  0.94389 |  2.07085 |
| atr14rel  | Teknikal |   0.01655 |        0.00724 |  0.00657 |  0.01438 |  0.05827 |
| losh      | Teknikal |   0.25929 |        0.19089 |  0.00000 |  0.22437 |  0.89264 |
| relvol    | Teknikal |   1.02078 |        0.30696 |  0.26596 |  0.99892 |  3.97740 |
| dlogvol   | Teknikal |   0.00099 |        0.20699 | -1.28665 | -0.00380 |  1.51035 |
| eur_ret   | Eksogen  |  -0.00002 |        0.00481 | -0.01856 | -0.00014 |  0.02248 |
| eur_mom5  | Eksogen  |  -0.00006 |        0.01045 | -0.04231 | -0.00047 |  0.04612 |
| jpy_ret   | Eksogen  |   0.00026 |        0.00642 | -0.03872 |  0.00076 |  0.02091 |
| jpy_mom20 | Eksogen  |   0.00529 |        0.02946 | -0.11156 |  0.00872 |  0.08011 |
| ry10      | Eksogen  |   1.65929 |        0.70278 | -1.04000 |  1.87000 |  2.95000 |
| ry10_d1   | Eksogen  |   0.00240 |        0.05731 | -0.27000 |  0.00000 |  0.30000 |
| ry10_d5   | Eksogen  |   0.01472 |        0.11878 | -0.44000 |  0.01000 |  0.64000 |
| ry_slope  | Eksogen  |   0.53846 |        0.48467 | -0.40000 |  0.45000 |  1.43000 |

Statistik deskriptif 20 variabel X

``` r
simpan_tabel(statdes_x, "3_statistik_variabel_X")
```

------------------------------------------------------------------------

# Langkah 4. Pembagian data, standardisasi, lipatan, dan VIF (subbab 4.3)

Setiap skenario dibagi 90:10 secara kronologis (90% awal = latih, 10%
akhir = uji).

``` r
mulai <- c(A = "2022-01-01", B = "2024-01-01", C = "2025-01-01")
skenario <- names(mulai)

baris_latih <- list()
baris_uji   <- list()
info_skenario <- data.frame()

for (s in skenario) {
  hari_s      <- emas$Tanggal[emas$Tanggal >= as.Date(mulai[s])]   # semua hari skenario s
  akhir_latih <- hari_s[floor(0.9 * length(hari_s))]              # hari terakhir data latih

  baris_latih[[s]] <- which(data_model$tanggal >= as.Date(mulai[s]) & data_model$tanggal <= akhir_latih)
  baris_uji[[s]]   <- which(data_model$tanggal > akhir_latih)

  info_skenario <- rbind(info_skenario, data.frame(
    Skenario = s, Hari_latih = sum(hari_s <= akhir_latih), Hari_uji = sum(hari_s > akhir_latih),
    Awal_latih = min(hari_s), Akhir_latih = akhir_latih, Awal_uji = min(hari_s[hari_s > akhir_latih]),
    Baris_latih_model = length(baris_latih[[s]]), Baris_uji_model = length(baris_uji[[s]]),
    Persen_bullish_latih = 100 * mean(Y[baris_latih[[s]]]),
    Persen_bullish_uji   = 100 * mean(Y[baris_uji[[s]]]),
    SD_logret_latih = sd(X$logret[baris_latih[[s]]]),
    SD_logret_uji   = sd(X$logret[baris_uji[[s]]])))
}
kable(info_skenario, digits = 4, caption = "Pembagian data per skenario")
```

| Skenario | Hari_latih | Hari_uji | Awal_latih | Akhir_latih | Awal_uji | Baris_latih_model | Baris_uji_model | Persen_bullish_latih | Persen_bullish_uji | SD_logret_latih | SD_logret_uji |
|:---|---:|---:|:---|:---|:---|---:|---:|---:|---:|---:|---:|
| A | 1113 | 124 | 2022-01-03 | 2026-04-27 | 2026-04-28 | 1087 | 124 | 53.8178 | 56.4516 | 0.0114 | 0.0151 |
| B | 649 | 73 | 2024-01-02 | 2026-07-07 | 2026-07-08 | 649 | 73 | 56.0863 | 60.2740 | 0.0133 | 0.0148 |
| C | 416 | 47 | 2025-01-02 | 2026-08-12 | 2026-08-13 | 416 | 47 | 57.2115 | 59.5745 | 0.0154 | 0.0148 |

Pembagian data per skenario

``` r
simpan_tabel(info_skenario, "4_pembagian_data")

# Periode uji bersama (= periode uji C), dipakai untuk membandingkan skenario
uji_bersama <- baris_uji$C
```

**Data latih dan data uji untuk model.** X distandardisasi memakai
rata-rata dan SD data latih skenario masing-masing (persamaan 25). Y
dijadikan faktor (0 = bearish, 1 = bullish).

``` r
data_latih <- list(); data_uji <- list()     # data frame: Y (faktor) + 20 X terstandardisasi
y_latih    <- list(); y_uji    <- list()     # Y dalam angka 0/1 (untuk menghitung metrik)
for (s in skenario) {
  X_latih <- X[baris_latih[[s]], ]
  X_uji   <- X[baris_uji[[s]], ]
  rata <- colMeans(X_latih)
  sb   <- apply(X_latih, 2, sd)
  data_latih[[s]] <- data.frame(Y = factor(Y[baris_latih[[s]]], levels = c(0, 1)), scale(X_latih, rata, sb))
  data_uji[[s]]   <- data.frame(Y = factor(Y[baris_uji[[s]]],   levels = c(0, 1)), scale(X_uji,   rata, sb))
  y_latih[[s]] <- Y[baris_latih[[s]]]
  y_uji[[s]]   <- Y[baris_uji[[s]]]
}
head(data_latih$A[, 1:6])
```

    ##   Y     logret        mom2
    ## 1 1  0.5332377  0.42173239
    ## 2 1  0.1894365  0.50832868
    ## 3 0  0.2503224  0.30938562
    ## 4 1 -0.3703836 -0.08427389
    ## 5 1  1.4552631  0.76302755
    ## 6 0  0.5221168  1.39062428
    ##        mom5       mom10
    ## 1 0.3504991 -0.62567352
    ## 2 0.3834286 -0.60835002
    ## 3 0.4011219 -0.03580462
    ## 4 0.3096452  0.22591014
    ## 5 0.9546018  0.82394736
    ## 6 0.9494379  0.93820339
    ##        mom20
    ## 1 -0.1564662
    ## 2 -0.3274978
    ## 3 -0.3023141
    ## 4 -0.3342120
    ## 5  0.1085699
    ## 6  0.2387496

**Lipatan validasi silang dan blok adaptive** (persamaan 38 dan 43).

- Validasi silang berjendela memanjang: data validasi selalu **sesudah**
  data latihnya. 3 lipatan untuk penyetelan hiperparameter, 5 lipatan
  untuk prediksi out-of-fold (stacking).
- Pendekatan adaptive membagi data uji menjadi blok 20 hari.

``` r
buat_lipatan <- function(n_baris, k) {
  ukuran <- floor(n_baris / (k + 1))
  lipatan <- list()
  for (i in 1:k) {
    akhir <- n_baris - (k - i + 1) * ukuran
    lipatan[[i]] <- list(latih = 1:akhir, validasi = (akhir + 1):(akhir + ukuran))
  }
  lipatan
}

lipatan3 <- list(); lipatan5 <- list(); blok <- list()
for (s in skenario) {
  lipatan3[[s]] <- buat_lipatan(nrow(data_latih[[s]]), 3)
  lipatan5[[s]] <- buat_lipatan(nrow(data_latih[[s]]), 5)
  n_uji <- nrow(data_uji[[s]])
  blok[[s]] <- split(1:n_uji, ceiling((1:n_uji) / 20))    # blok 1 = hari uji 1-20, dst.
}

info_lipatan <- data.frame()
for (s in skenario) {
  info_lipatan <- rbind(info_lipatan, data.frame(
    Skenario = s,
    Ukuran_latih_3_lipatan = paste(sapply(lipatan3[[s]], function(f) length(f$latih)), collapse = "; "),
    Ukuran_validasi_3 = length(lipatan3[[s]][[1]]$validasi),
    Ukuran_latih_5_lipatan = paste(sapply(lipatan5[[s]], function(f) length(f$latih)), collapse = "; "),
    Ukuran_validasi_5 = length(lipatan5[[s]][[1]]$validasi),
    Jumlah_blok_adaptive = length(blok[[s]]),
    Ukuran_blok = paste(sapply(blok[[s]], length), collapse = "; ")))
}
kable(info_lipatan, caption = "Lipatan validasi silang dan blok adaptive")
```

| Skenario | Ukuran_latih_3_lipatan | Ukuran_validasi_3 | Ukuran_latih_5_lipatan | Ukuran_validasi_5 | Jumlah_blok_adaptive | Ukuran_blok |
|:---|:---|---:|:---|---:|---:|:---|
| A | 274; 545; 816 | 271 | 182; 363; 544; 725; 906 | 181 | 7 | 20; 20; 20; 20; 20; 20; 4 |
| B | 163; 325; 487 | 162 | 109; 217; 325; 433; 541 | 108 | 4 | 20; 20; 20; 13 |
| C | 104; 208; 312 | 104 | 71; 140; 209; 278; 347 | 69 | 3 | 20; 20; 7 |

Lipatan validasi silang dan blok adaptive

``` r
simpan_tabel(info_lipatan, "4_lipatan_blok")
```

VIF (persamaan 26) dihitung pada data latih skenario A. VIF \> 10 =
multikolinearitas berat.

``` r
X_A <- as.data.frame(scale(X[baris_latih$A, ]))
vif <- data.frame(Variabel = nama_x, VIF = NA)
for (i in 1:20) {
  R2_i <- summary(lm(X_A[, i] ~ ., data = X_A[, -i]))$r.squared
  vif$VIF[i] <- 1 / (1 - R2_i)
}
vif <- vif[order(-vif$VIF), ]
kable(vif, digits = 2, row.names = FALSE, caption = "VIF (data latih skenario A)")
```

| Variabel  |  VIF |
|:----------|-----:|
| atr14rel  | 7.15 |
| vol20     | 6.53 |
| mom20     | 4.45 |
| macd      | 3.75 |
| mom10     | 3.08 |
| mom2      | 2.92 |
| mom5      | 2.92 |
| logret    | 2.40 |
| eur_ret   | 1.74 |
| jpy_mom20 | 1.68 |
| ry_slope  | 1.68 |
| eur_mom5  | 1.63 |
| ry10_d5   | 1.55 |
| jpy_ret   | 1.49 |
| ry10_d1   | 1.39 |
| relvol    | 1.30 |
| dlogvol   | 1.26 |
| volratio  | 1.18 |
| ry10      | 1.12 |
| losh      | 1.06 |

VIF (data latih skenario A)

``` r
simpan_tabel(vif, "4_vif")

korelasi <- round(cor(X[baris_latih$A, ]), 3)
simpan_tabel(data.frame(Variabel = rownames(korelasi), korelasi), "4_korelasi_X")
```

------------------------------------------------------------------------

# Langkah 5. Perubahan distribusi variabel X (subbab 4.4)

## 5a. PSI (persamaan 22)

PSI \< 0,1 stabil; 0,1–0,25 bergeser sedang; \> 0,25 bergeser besar.

``` r
hitung_psi <- function(acuan, banding) {
  batas <- unique(quantile(acuan, seq(0, 1, 0.1)))
  batas[1] <- -Inf
  batas[length(batas)] <- Inf
  a <- pmax(table(cut(acuan,   batas)) / length(acuan),   1e-4)
  b <- pmax(table(cut(banding, batas)) / length(banding), 1e-4)
  sum((b - a) * log(b / a))
}

psi <- data.frame(Variabel = nama_x, Kelompok = ifelse(nama_x %in% x_teknikal, "Teknikal", "Eksogen"))
for (s in skenario) {
  psi[[paste0("PSI_", s)]] <- NA
  for (v in nama_x) {
    psi[psi$Variabel == v, paste0("PSI_", s)] <- hitung_psi(X[baris_latih[[s]], v], X[baris_uji[[s]], v])
  }
}
kable(psi, digits = 3, caption = "PSI data latih vs data uji")
```

| Variabel  | Kelompok | PSI_A | PSI_B | PSI_C |
|:----------|:---------|------:|------:|------:|
| logret    | Teknikal | 0.287 | 0.182 | 0.776 |
| mom2      | Teknikal | 0.515 | 0.220 | 0.341 |
| mom5      | Teknikal | 0.299 | 0.297 | 0.339 |
| mom10     | Teknikal | 0.711 | 0.455 | 1.244 |
| mom20     | Teknikal | 1.133 | 0.858 | 0.764 |
| macd      | Teknikal | 1.579 | 1.435 | 1.775 |
| vol20     | Teknikal | 5.877 | 6.063 | 4.297 |
| volratio  | Teknikal | 0.146 | 0.193 | 0.431 |
| atr14rel  | Teknikal | 6.841 | 6.147 | 4.887 |
| losh      | Teknikal | 0.090 | 0.116 | 0.205 |
| relvol    | Teknikal | 0.155 | 0.242 | 0.844 |
| dlogvol   | Teknikal | 0.163 | 0.334 | 0.323 |
| eur_ret   | Eksogen  | 0.340 | 0.241 | 0.282 |
| eur_mom5  | Eksogen  | 0.239 | 0.280 | 0.534 |
| jpy_ret   | Eksogen  | 0.777 | 0.428 | 0.486 |
| jpy_mom20 | Eksogen  | 1.787 | 1.150 | 1.273 |
| ry10      | Eksogen  | 5.237 | 8.343 | 8.411 |
| ry10_d1   | Eksogen  | 0.197 | 0.166 | 0.211 |
| ry10_d5   | Eksogen  | 0.891 | 1.054 | 1.097 |
| ry_slope  | Eksogen  | 4.556 | 6.226 | 5.698 |

PSI data latih vs data uji

``` r
simpan_tabel(psi, "5_psi")

data_psi <- data.frame()
for (s in skenario) data_psi <- rbind(data_psi, data.frame(Variabel = psi$Variabel, Skenario = s, PSI = psi[[paste0("PSI_", s)]]))
data_psi$Variabel <- factor(data_psi$Variabel, levels = rev(nama_x))
g_psi <- ggplot(data_psi, aes(Variabel, PSI, fill = Skenario)) +
  geom_col(position = position_dodge(width = 0.8), width = 0.75, colour = "black", linewidth = 0.2) +
  geom_hline(yintercept = c(0.1, 0.25), linetype = c("dotted", "dashed")) +
  scale_fill_manual(values = c(A = "#0B3C8C", B = "#E69F00", C = "#BFBFBF")) +
  scale_y_sqrt(breaks = c(0.1, 0.25, 1, 2, 4, 8)) +
  coord_flip() + labs(x = NULL, y = "PSI (skala akar)") + tema
g_psi
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/langkah-5a-1.png)<!-- -->

``` r
simpan_gambar(g_psi, "IV_2_psi", tinggi = 6)
```

## 5b. Uji Kolmogorov-Smirnov (persamaan 23)

- H0: distribusi variabel X pada data latih = pada data uji. H1:
  berbeda.
- Nilai-p dikoreksi Holm atas 20 variabel di setiap skenario.

``` r
uji_ks <- data.frame()
for (s in skenario) {
  for (v in nama_x) {
    u <- ks.test(X[baris_latih[[s]], v], X[baris_uji[[s]], v])
    uji_ks <- rbind(uji_ks, data.frame(Skenario = s, Variabel = v, D = u$statistic, p = u$p.value))
  }
}
uji_ks$p_Holm <- ave(uji_ks$p, uji_ks$Skenario, FUN = function(p) p.adjust(p, "holm"))
uji_ks$Keputusan <- keputusan(uji_ks$p_Holm)
rownames(uji_ks) <- NULL
kable(uji_ks, digits = 4, caption = "Uji Kolmogorov-Smirnov data latih vs data uji")
```

| Skenario | Variabel  |      D |      p | p_Holm | Keputusan      |
|:---------|:----------|-------:|-------:|-------:|:---------------|
| A        | logret    | 0.1709 | 0.0030 | 0.0224 | Tolak H0       |
| A        | mom2      | 0.2446 | 0.0000 | 0.0000 | Tolak H0       |
| A        | mom5      | 0.2225 | 0.0000 | 0.0004 | Tolak H0       |
| A        | mom10     | 0.3307 | 0.0000 | 0.0000 | Tolak H0       |
| A        | mom20     | 0.4125 | 0.0000 | 0.0000 | Tolak H0       |
| A        | macd      | 0.4809 | 0.0000 | 0.0000 | Tolak H0       |
| A        | vol20     | 0.7918 | 0.0000 | 0.0000 | Tolak H0       |
| A        | volratio  | 0.1155 | 0.1025 | 0.4101 | Gagal tolak H0 |
| A        | atr14rel  | 0.8466 | 0.0000 | 0.0000 | Tolak H0       |
| A        | losh      | 0.0897 | 0.3326 | 0.5753 | Gagal tolak H0 |
| A        | relvol    | 0.0933 | 0.2876 | 0.5753 | Gagal tolak H0 |
| A        | dlogvol   | 0.1031 | 0.1877 | 0.5631 | Gagal tolak H0 |
| A        | eur_ret   | 0.1505 | 0.0130 | 0.0777 | Gagal tolak H0 |
| A        | eur_mom5  | 0.1816 | 0.0013 | 0.0116 | Tolak H0       |
| A        | jpy_ret   | 0.1718 | 0.0028 | 0.0224 | Tolak H0       |
| A        | jpy_mom20 | 0.2830 | 0.0000 | 0.0000 | Tolak H0       |
| A        | ry10      | 0.6943 | 0.0000 | 0.0000 | Tolak H0       |
| A        | ry10_d1   | 0.1206 | 0.0783 | 0.3915 | Gagal tolak H0 |
| A        | ry10_d5   | 0.2149 | 0.0001 | 0.0007 | Tolak H0       |
| A        | ry_slope  | 0.5842 | 0.0000 | 0.0000 | Tolak H0       |
| B        | logret    | 0.1283 | 0.2305 | 1.0000 | Gagal tolak H0 |
| B        | mom2      | 0.2208 | 0.0033 | 0.0400 | Tolak H0       |
| B        | mom5      | 0.1334 | 0.1931 | 1.0000 | Gagal tolak H0 |
| B        | mom10     | 0.2119 | 0.0055 | 0.0609 | Gagal tolak H0 |
| B        | mom20     | 0.3118 | 0.0000 | 0.0001 | Tolak H0       |
| B        | macd      | 0.3932 | 0.0000 | 0.0000 | Tolak H0       |
| B        | vol20     | 0.6703 | 0.0000 | 0.0000 | Tolak H0       |
| B        | volratio  | 0.1260 | 0.2486 | 1.0000 | Gagal tolak H0 |
| B        | atr14rel  | 0.6843 | 0.0000 | 0.0000 | Tolak H0       |
| B        | losh      | 0.1316 | 0.2061 | 1.0000 | Gagal tolak H0 |
| B        | relvol    | 0.1335 | 0.1927 | 1.0000 | Gagal tolak H0 |
| B        | dlogvol   | 0.1428 | 0.1374 | 0.9887 | Gagal tolak H0 |
| B        | eur_ret   | 0.1335 | 0.1927 | 1.0000 | Gagal tolak H0 |
| B        | eur_mom5  | 0.1667 | 0.0521 | 0.5208 | Gagal tolak H0 |
| B        | jpy_ret   | 0.1593 | 0.0714 | 0.6430 | Gagal tolak H0 |
| B        | jpy_mom20 | 0.2663 | 0.0002 | 0.0024 | Tolak H0       |
| B        | ry10      | 0.9817 | 0.0000 | 0.0000 | Tolak H0       |
| B        | ry10_d1   | 0.1456 | 0.1236 | 0.9887 | Gagal tolak H0 |
| B        | ry10_d5   | 0.2806 | 0.0001 | 0.0009 | Tolak H0       |
| B        | ry_slope  | 0.4499 | 0.0000 | 0.0000 | Tolak H0       |
| C        | logret    | 0.1306 | 0.4676 | 1.0000 | Gagal tolak H0 |
| C        | mom2      | 0.2273 | 0.0254 | 0.2542 | Gagal tolak H0 |
| C        | mom5      | 0.2498 | 0.0103 | 0.1232 | Gagal tolak H0 |
| C        | mom10     | 0.3317 | 0.0002 | 0.0028 | Tolak H0       |
| C        | mom20     | 0.3115 | 0.0006 | 0.0077 | Tolak H0       |
| C        | macd      | 0.2249 | 0.0279 | 0.2542 | Gagal tolak H0 |
| C        | vol20     | 0.4739 | 0.0000 | 0.0000 | Tolak H0       |
| C        | volratio  | 0.1468 | 0.3223 | 1.0000 | Gagal tolak H0 |
| C        | atr14rel  | 0.4639 | 0.0000 | 0.0000 | Tolak H0       |
| C        | losh      | 0.1460 | 0.3293 | 1.0000 | Gagal tolak H0 |
| C        | relvol    | 0.2199 | 0.0336 | 0.2692 | Gagal tolak H0 |
| C        | dlogvol   | 0.0891 | 0.8908 | 1.0000 | Gagal tolak H0 |
| C        | eur_ret   | 0.2120 | 0.0449 | 0.3145 | Gagal tolak H0 |
| C        | eur_mom5  | 0.2815 | 0.0025 | 0.0323 | Tolak H0       |
| C        | jpy_ret   | 0.1400 | 0.3795 | 1.0000 | Gagal tolak H0 |
| C        | jpy_mom20 | 0.3670 | 0.0000 | 0.0004 | Tolak H0       |
| C        | ry10      | 0.9423 | 0.0000 | 0.0000 | Tolak H0       |
| C        | ry10_d1   | 0.1404 | 0.3755 | 1.0000 | Gagal tolak H0 |
| C        | ry10_d5   | 0.2360 | 0.0181 | 0.1990 | Gagal tolak H0 |
| C        | ry_slope  | 0.7019 | 0.0000 | 0.0000 | Tolak H0       |

Uji Kolmogorov-Smirnov data latih vs data uji

``` r
simpan_tabel(uji_ks, "5_uji_ks")
print(table(uji_ks$Skenario, uji_ks$Keputusan))
```

    ##    
    ##     Gagal tolak H0 Tolak H0
    ##   A              6       14
    ##   B             11        9
    ##   C             12        8

## 5c. Kelompok volatilitas

Hari uji dibagi menjadi rendah, sedang, tinggi menurut vol20:

- ambang dari **data latih** → melihat pergeseran kondisi pasar;
- ambang dari **periode uji** (tertil) → dipakai untuk membandingkan
  kinerja antarkelompok.

``` r
kelompok_latih <- list()
kelompok_uji   <- list()
info_kelompok  <- data.frame()

for (s in skenario) {
  vol_latih <- X$vol20[baris_latih[[s]]]
  vol_uji   <- X$vol20[baris_uji[[s]]]
  ambang_latih <- quantile(vol_latih, c(1/3, 2/3))
  ambang_uji   <- quantile(vol_uji,   c(1/3, 2/3))
  kelompok_latih[[s]] <- cut(vol_uji, c(-Inf, ambang_latih, Inf), labels = c("Rendah", "Sedang", "Tinggi"))
  kelompok_uji[[s]]   <- cut(vol_uji, c(-Inf, ambang_uji,   Inf), labels = c("Rendah", "Sedang", "Tinggi"))

  info_kelompok <- rbind(info_kelompok,
    data.frame(Skenario = s, Ambang = "Data latih", Batas_bawah = ambang_latih[1], Batas_atas = ambang_latih[2],
               t(as.vector(table(kelompok_latih[[s]])))),
    data.frame(Skenario = s, Ambang = "Periode uji", Batas_bawah = ambang_uji[1], Batas_atas = ambang_uji[2],
               t(as.vector(table(kelompok_uji[[s]])))))
}
names(info_kelompok)[5:7] <- c("Rendah", "Sedang", "Tinggi")
rownames(info_kelompok) <- NULL
kable(info_kelompok, digits = 5, caption = "Ambang vol20 dan jumlah hari uji per kelompok volatilitas")
```

| Skenario | Ambang      | Batas_bawah | Batas_atas | Rendah | Sedang | Tinggi |
|:---------|:------------|------------:|-----------:|-------:|-------:|-------:|
| A        | Data latih  |     0.00778 |    0.01037 |      0 |      0 |    124 |
| A        | Periode uji |     0.01349 |    0.01562 |     42 |     41 |     41 |
| B        | Data latih  |     0.00834 |    0.01254 |      0 |      0 |     73 |
| B        | Periode uji |     0.01422 |    0.01522 |     25 |     24 |     24 |
| C        | Data latih  |     0.00906 |    0.01547 |      0 |     28 |     19 |
| C        | Periode uji |     0.01435 |    0.01578 |     16 |     15 |     16 |

Ambang vol20 dan jumlah hari uji per kelompok volatilitas

``` r
simpan_tabel(info_kelompok, "5_kelompok_volatilitas")
```

------------------------------------------------------------------------

# Langkah 6. Model individual satu per satu (subbab 4.5)

Setiap model dikerjakan sendiri-sendiri pada skenario A, B, dan C:

- **static**: dilatih sekali pada data latih, lalu memprediksi seluruh
  data uji;
- **adaptive**: dilatih ulang setiap 20 hari uji dengan data latih +
  data uji yang labelnya sudah teramati;
- **out-of-fold**: prediksi pada data latih (5 lipatan), dipakai nanti
  untuk stacking;
- **tanpa tick volume**: tanpa relvol dan dlogvol, dipakai nanti untuk
  uji kepekaan.

Hasil setiap model langsung ditampilkan: matriks konfusi dan ukuran
kinerja.

## 6.1 Regresi logistik (LR)

Regresi logistik biasa dengan `glm()`. Tidak ada hiperparameter.

``` r
lr_static <- list(); lr_adaptive <- list(); lr_oof <- list(); lr_tanpa_tv <- list()
model_lr_static <- list()

for (s in skenario) {
  latih <- data_latih[[s]]
  uji   <- data_uji[[s]]

  # static
  model_lr_static[[s]] <- glm(Y ~ ., data = latih, family = binomial)
  lr_static[[s]] <- predict(model_lr_static[[s]], uji, type = "response")

  # adaptive (blok pertama sama dengan static)
  lr_adaptive[[s]] <- lr_static[[s]]
  for (posisi in blok[[s]][-1]) {
    data_baru <- rbind(latih, uji[1:(posisi[1] - 1), ])
    model_a <- glm(Y ~ ., data = data_baru, family = binomial)
    lr_adaptive[[s]][posisi] <- predict(model_a, uji[posisi, ], type = "response")
  }

  # out-of-fold
  lr_oof[[s]] <- rep(NA, nrow(latih))
  for (f in lipatan5[[s]]) {
    model_f <- glm(Y ~ ., data = latih[f$latih, ], family = binomial)
    lr_oof[[s]][f$validasi] <- predict(model_f, latih[f$validasi, ], type = "response")
  }

  # tanpa tick volume
  model_tv <- glm(Y ~ . - relvol - dlogvol, data = latih, family = binomial)
  lr_tanpa_tv[[s]] <- predict(model_tv, uji, type = "response")
}
summary(model_lr_static$A)
```

    ## 
    ## Call:
    ## glm(formula = Y ~ ., family = binomial, data = latih)
    ## 
    ## Coefficients:
    ##             Estimate Std. Error
    ## (Intercept)  0.15882    0.06191
    ## logret      -0.03126    0.09708
    ## mom2        -0.04246    0.10759
    ## mom5         0.25205    0.10854
    ## mom10       -0.14297    0.10980
    ## mom20       -0.36259    0.13421
    ## macd         0.17040    0.12106
    ## vol20        0.04259    0.16352
    ## volratio     0.13083    0.06769
    ## atr14rel    -0.12535    0.17183
    ## losh         0.05864    0.06363
    ## relvol       0.06885    0.07140
    ## dlogvol     -0.01486    0.06938
    ## eur_ret      0.11531    0.08200
    ## eur_mom5    -0.12980    0.07963
    ## jpy_ret      0.18722    0.07625
    ## jpy_mom20   -0.12209    0.08047
    ## ry10         0.10409    0.06552
    ## ry10_d1      0.15854    0.07359
    ## ry10_d5     -0.03152    0.07732
    ## ry_slope     0.20044    0.08072
    ##             z value Pr(>|z|)   
    ## (Intercept)   2.565   0.0103 * 
    ## logret       -0.322   0.7474   
    ## mom2         -0.395   0.6931   
    ## mom5          2.322   0.0202 * 
    ## mom10        -1.302   0.1929   
    ## mom20        -2.702   0.0069 **
    ## macd          1.408   0.1592   
    ## vol20         0.260   0.7945   
    ## volratio      1.933   0.0533 . 
    ## atr14rel     -0.729   0.4657   
    ## losh          0.922   0.3568   
    ## relvol        0.964   0.3349   
    ## dlogvol      -0.214   0.8304   
    ## eur_ret       1.406   0.1597   
    ## eur_mom5     -1.630   0.1031   
    ## jpy_ret       2.455   0.0141 * 
    ## jpy_mom20    -1.517   0.1292   
    ## ry10          1.589   0.1121   
    ## ry10_d1       2.154   0.0312 * 
    ## ry10_d5      -0.408   0.6835   
    ## ry_slope      2.483   0.0130 * 
    ## ---
    ## Signif. codes:  
    ##   0 '***' 0.001 '**' 0.01 '*'
    ##   0.05 '.' 0.1 ' ' 1
    ## 
    ## (Dispersion parameter for binomial family taken to be 1)
    ## 
    ##     Null deviance: 1500.6  on 1086  degrees of freedom
    ## Residual deviance: 1464.1  on 1066  degrees of freedom
    ## AIC: 1506.1
    ## 
    ## Number of Fisher Scoring iterations: 4

Hasil LR:

``` r
kinerja_LR <- data.frame()
for (s in skenario) {
  cat("\n=== LR, skenario", s, ", static ===\n");   print(matriks_konfusi(y_uji[[s]], lr_static[[s]]))
  cat("\n=== LR, skenario", s, ", adaptive ===\n"); print(matriks_konfusi(y_uji[[s]], lr_adaptive[[s]]))
  kinerja_LR <- rbind(kinerja_LR,
    data.frame(Model = "LR", Skenario = s, Pendekatan = "Static",   hitung_metrik(y_uji[[s]], lr_static[[s]])),
    data.frame(Model = "LR", Skenario = s, Pendekatan = "Adaptive", hitung_metrik(y_uji[[s]], lr_adaptive[[s]])))
}
```

    ## 
    ## === LR, skenario A , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 59 11
    ##      0 46  8
    ## 
    ## === LR, skenario A , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 58 12
    ##      0 43 11
    ## 
    ## === LR, skenario B , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 31 13
    ##      0 19 10
    ## 
    ## === LR, skenario B , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 31 13
    ##      0 20  9
    ## 
    ## === LR, skenario C , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 11 17
    ##      0  8 11
    ## 
    ## === LR, skenario C , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 15 13
    ##      0 10  9

``` r
kable(kinerja_LR[, kolom_tampil], digits = 4, row.names = FALSE, caption = "Kinerja LR pada data uji")
```

| Model | Skenario | Pendekatan | Akurasi | Balanced_accuracy |     MCC | ROC_AUC |
|:------|:---------|:-----------|--------:|------------------:|--------:|--------:|
| LR    | A        | Static     |  0.5403 |            0.4955 | -0.0124 |  0.5611 |
| LR    | A        | Adaptive   |  0.5565 |            0.5161 |  0.0412 |  0.5537 |
| LR    | B        | Static     |  0.5616 |            0.5247 |  0.0520 |  0.5533 |
| LR    | B        | Adaptive   |  0.5479 |            0.5074 |  0.0159 |  0.5494 |
| LR    | C        | Static     |  0.4681 |            0.4859 | -0.0282 |  0.5226 |
| LR    | C        | Adaptive   |  0.5106 |            0.5047 |  0.0092 |  0.5150 |

Kinerja LR pada data uji

## 6.2 Random forest (RF)

`ranger()` dengan `probability = TRUE`. Hiperparameter: jumlah pohon,
kedalaman maksimum, ukuran simpul minimum.

**Penyetelan hiperparameter:** 6 kombinasi acak dari 18 kombinasi,
dinilai dengan log loss validasi silang 3 lipatan.

``` r
set.seed(42)
grid_rf <- expand.grid(num.trees = c(200, 300), max.depth = c(4, 6, 8), min.node.size = c(20, 50, 100))
grid_rf <- grid_rf[sample(nrow(grid_rf), 6), ]

setel_rf <- data.frame()
hp_rf <- list()
for (s in skenario) {
  latih <- data_latih[[s]]
  for (i in 1:nrow(grid_rf)) {
    nilai <- c()
    for (f in lipatan3[[s]]) {
      model <- ranger(Y ~ ., data = latih[f$latih, ], probability = TRUE, seed = 42,
                      num.trees = grid_rf$num.trees[i], max.depth = grid_rf$max.depth[i],
                      min.node.size = grid_rf$min.node.size[i])
      p <- predict(model, latih[f$validasi, ])$predictions[, "1"]
      nilai <- c(nilai, log_loss(y_latih[[s]][f$validasi], p))
    }
    setel_rf <- rbind(setel_rf, data.frame(Skenario = s, grid_rf[i, ], log_loss = mean(nilai)))
  }
  hasil_s <- setel_rf[setel_rf$Skenario == s, ]
  hp_rf[[s]] <- hasil_s[which.min(hasil_s$log_loss), ]          # kombinasi terbaik
}
rownames(setel_rf) <- NULL
kable(setel_rf, digits = 5, caption = "Penyetelan RF")
```

| Skenario | num.trees | max.depth | min.node.size | log_loss |
|:---------|----------:|----------:|--------------:|---------:|
| A        |       200 |         8 |           100 |  0.68988 |
| A        |       200 |         8 |            20 |  0.69298 |
| A        |       200 |         4 |            20 |  0.69136 |
| A        |       200 |         6 |            50 |  0.69005 |
| A        |       300 |         6 |            50 |  0.69102 |
| A        |       300 |         6 |            20 |  0.69326 |
| B        |       200 |         8 |           100 |  0.68857 |
| B        |       200 |         8 |            20 |  0.69443 |
| B        |       200 |         4 |            20 |  0.68883 |
| B        |       200 |         6 |            50 |  0.69095 |
| B        |       300 |         6 |            50 |  0.68926 |
| B        |       300 |         6 |            20 |  0.69109 |
| C        |       200 |         8 |           100 |  0.69200 |
| C        |       200 |         8 |            20 |  0.71442 |
| C        |       200 |         4 |            20 |  0.71114 |
| C        |       200 |         6 |            50 |  0.70685 |
| C        |       300 |         6 |            50 |  0.70424 |
| C        |       300 |         6 |            20 |  0.71363 |

Penyetelan RF

``` r
simpan_tabel(setel_rf, "6_2_RF_penyetelan")
```

**Pelatihan dan prediksi** dengan hiperparameter terpilih (importance
Gini dihitung pada model static):

``` r
rf_static <- list(); rf_adaptive <- list(); rf_oof <- list(); rf_tanpa_tv <- list()
model_rf_static <- list()

for (s in skenario) {
  latih <- data_latih[[s]]
  uji   <- data_uji[[s]]
  hp    <- hp_rf[[s]]

  # static
  model_rf_static[[s]] <- ranger(Y ~ ., data = latih, probability = TRUE, seed = 42, importance = "impurity",
                                 num.trees = hp$num.trees, max.depth = hp$max.depth, min.node.size = hp$min.node.size)
  rf_static[[s]] <- predict(model_rf_static[[s]], uji)$predictions[, "1"]

  # adaptive
  rf_adaptive[[s]] <- rf_static[[s]]
  for (posisi in blok[[s]][-1]) {
    data_baru <- rbind(latih, uji[1:(posisi[1] - 1), ])
    model_a <- ranger(Y ~ ., data = data_baru, probability = TRUE, seed = 42,
                      num.trees = hp$num.trees, max.depth = hp$max.depth, min.node.size = hp$min.node.size)
    rf_adaptive[[s]][posisi] <- predict(model_a, uji[posisi, ])$predictions[, "1"]
  }

  # out-of-fold
  rf_oof[[s]] <- rep(NA, nrow(latih))
  for (f in lipatan5[[s]]) {
    model_f <- ranger(Y ~ ., data = latih[f$latih, ], probability = TRUE, seed = 42,
                      num.trees = hp$num.trees, max.depth = hp$max.depth, min.node.size = hp$min.node.size)
    rf_oof[[s]][f$validasi] <- predict(model_f, latih[f$validasi, ])$predictions[, "1"]
  }

  # tanpa tick volume
  model_tv <- ranger(Y ~ . - relvol - dlogvol, data = latih, probability = TRUE, seed = 42,
                     num.trees = hp$num.trees, max.depth = hp$max.depth, min.node.size = hp$min.node.size)
  rf_tanpa_tv[[s]] <- predict(model_tv, uji)$predictions[, "1"]
}
model_rf_static$A
```

    ## Ranger result
    ## 
    ## Call:
    ##  ranger(Y ~ ., data = latih, probability = TRUE, seed = 42, importance = "impurity",      num.trees = hp$num.trees, max.depth = hp$max.depth, min.node.size = hp$min.node.size) 
    ## 
    ## Type:                             Probability estimation 
    ## Number of trees:                  200 
    ## Sample size:                      1087 
    ## Number of independent variables:  20 
    ## Mtry:                             4 
    ## Target node size:                 100 
    ## Variable importance mode:         impurity 
    ## Splitrule:                        gini 
    ## OOB prediction error (Brier s.):  0.2492474

Hasil RF:

``` r
kinerja_RF <- data.frame()
for (s in skenario) {
  cat("\n=== RF, skenario", s, ", static ===\n");   print(matriks_konfusi(y_uji[[s]], rf_static[[s]]))
  cat("\n=== RF, skenario", s, ", adaptive ===\n"); print(matriks_konfusi(y_uji[[s]], rf_adaptive[[s]]))
  kinerja_RF <- rbind(kinerja_RF,
    data.frame(Model = "RF", Skenario = s, Pendekatan = "Static",   hitung_metrik(y_uji[[s]], rf_static[[s]])),
    data.frame(Model = "RF", Skenario = s, Pendekatan = "Adaptive", hitung_metrik(y_uji[[s]], rf_adaptive[[s]])))
}
```

    ## 
    ## === RF, skenario A , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 64  6
    ##      0 49  5
    ## 
    ## === RF, skenario A , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 64  6
    ##      0 46  8
    ## 
    ## === RF, skenario B , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 36  8
    ##      0 20  9
    ## 
    ## === RF, skenario B , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 37  7
    ##      0 18 11
    ## 
    ## === RF, skenario C , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 26  2
    ##      0 16  3
    ## 
    ## === RF, skenario C , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 26  2
    ##      0 15  4

``` r
kable(kinerja_RF[, kolom_tampil], digits = 4, row.names = FALSE, caption = "Kinerja RF pada data uji")
```

| Model | Skenario | Pendekatan | Akurasi | Balanced_accuracy |    MCC | ROC_AUC |
|:------|:---------|:-----------|--------:|------------------:|-------:|--------:|
| RF    | A        | Static     |  0.5565 |            0.5034 | 0.0120 |  0.5937 |
| RF    | A        | Adaptive   |  0.5806 |            0.5312 | 0.0978 |  0.5947 |
| RF    | B        | Static     |  0.6164 |            0.5643 | 0.1488 |  0.6309 |
| RF    | B        | Adaptive   |  0.6575 |            0.6101 | 0.2500 |  0.6497 |
| RF    | C        | Static     |  0.6170 |            0.5432 | 0.1376 |  0.7312 |
| RF    | C        | Adaptive   |  0.6383 |            0.5695 | 0.2046 |  0.7030 |

Kinerja RF pada data uji

## 6.3 Support vector machine kernel RBF (SVM)

`svm()` dengan `kernel = "radial"` dan `probability = TRUE` (peluang
dari penskalaan Platt). Hiperparameter: cost dan gamma (1/20 = 1/p
adalah nilai bawaan e1071).

**Penyetelan hiperparameter:** keempat kombinasi, dinilai dengan log
loss validasi silang 3 lipatan.

``` r
grid_svm <- expand.grid(cost = c(0.1, 1), gamma = c(1 / 20, 0.01))

setel_svm <- data.frame()
hp_svm <- list()
for (s in skenario) {
  latih <- data_latih[[s]]
  for (i in 1:nrow(grid_svm)) {
    nilai <- c()
    for (f in lipatan3[[s]]) {
      set.seed(42)
      model <- svm(Y ~ ., data = latih[f$latih, ], kernel = "radial", probability = TRUE,
                   cost = grid_svm$cost[i], gamma = grid_svm$gamma[i])
      p <- attr(predict(model, latih[f$validasi, ], probability = TRUE), "probabilities")[, "1"]
      nilai <- c(nilai, log_loss(y_latih[[s]][f$validasi], p))
    }
    setel_svm <- rbind(setel_svm, data.frame(Skenario = s, grid_svm[i, ], log_loss = mean(nilai)))
  }
  hasil_s <- setel_svm[setel_svm$Skenario == s, ]
  hp_svm[[s]] <- hasil_s[which.min(hasil_s$log_loss), ]
}
rownames(setel_svm) <- NULL
kable(setel_svm, digits = 5, caption = "Penyetelan SVM")
```

| Skenario | cost | gamma | log_loss |
|:---------|-----:|------:|---------:|
| A        |  0.1 |  0.05 |  0.69515 |
| A        |  1.0 |  0.05 |  0.69240 |
| A        |  0.1 |  0.01 |  0.69348 |
| A        |  1.0 |  0.01 |  0.69133 |
| B        |  0.1 |  0.05 |  0.69445 |
| B        |  1.0 |  0.05 |  0.68786 |
| B        |  0.1 |  0.01 |  0.71330 |
| B        |  1.0 |  0.01 |  0.70640 |
| C        |  0.1 |  0.05 |  0.68446 |
| C        |  1.0 |  0.05 |  0.68344 |
| C        |  0.1 |  0.01 |  0.68415 |
| C        |  1.0 |  0.01 |  0.68286 |

Penyetelan SVM

``` r
simpan_tabel(setel_svm, "6_3_SVM_penyetelan")
```

**Pelatihan dan prediksi** dengan hiperparameter terpilih:

``` r
svm_static <- list(); svm_adaptive <- list(); svm_oof <- list(); svm_tanpa_tv <- list()
model_svm_static <- list()

for (s in skenario) {
  latih <- data_latih[[s]]
  uji   <- data_uji[[s]]
  hp    <- hp_svm[[s]]

  # static
  set.seed(42)
  model_svm_static[[s]] <- svm(Y ~ ., data = latih, kernel = "radial", probability = TRUE, cost = hp$cost, gamma = hp$gamma)
  svm_static[[s]] <- attr(predict(model_svm_static[[s]], uji, probability = TRUE), "probabilities")[, "1"]

  # adaptive
  svm_adaptive[[s]] <- svm_static[[s]]
  for (posisi in blok[[s]][-1]) {
    data_baru <- rbind(latih, uji[1:(posisi[1] - 1), ])
    set.seed(42)
    model_a <- svm(Y ~ ., data = data_baru, kernel = "radial", probability = TRUE, cost = hp$cost, gamma = hp$gamma)
    svm_adaptive[[s]][posisi] <- attr(predict(model_a, uji[posisi, ], probability = TRUE), "probabilities")[, "1"]
  }

  # out-of-fold
  svm_oof[[s]] <- rep(NA, nrow(latih))
  for (f in lipatan5[[s]]) {
    set.seed(42)
    model_f <- svm(Y ~ ., data = latih[f$latih, ], kernel = "radial", probability = TRUE, cost = hp$cost, gamma = hp$gamma)
    svm_oof[[s]][f$validasi] <- attr(predict(model_f, latih[f$validasi, ], probability = TRUE), "probabilities")[, "1"]
  }

  # tanpa tick volume
  set.seed(42)
  model_tv <- svm(Y ~ . - relvol - dlogvol, data = latih, kernel = "radial", probability = TRUE,
                  cost = hp$cost, gamma = hp$gamma)
  svm_tanpa_tv[[s]] <- attr(predict(model_tv, uji, probability = TRUE), "probabilities")[, "1"]
}
model_svm_static$A
```

    ## 
    ## Call:
    ## svm(formula = Y ~ ., data = latih, 
    ##     kernel = "radial", probability = TRUE, 
    ##     cost = hp$cost, gamma = hp$gamma)
    ## 
    ## 
    ## Parameters:
    ##    SVM-Type:  C-classification 
    ##  SVM-Kernel:  radial 
    ##        cost:  1 
    ## 
    ## Number of Support Vectors:  1015

Hasil SVM:

``` r
kinerja_SVM <- data.frame()
for (s in skenario) {
  cat("\n=== SVM, skenario", s, ", static ===\n");   print(matriks_konfusi(y_uji[[s]], svm_static[[s]]))
  cat("\n=== SVM, skenario", s, ", adaptive ===\n"); print(matriks_konfusi(y_uji[[s]], svm_adaptive[[s]]))
  kinerja_SVM <- rbind(kinerja_SVM,
    data.frame(Model = "SVM", Skenario = s, Pendekatan = "Static",   hitung_metrik(y_uji[[s]], svm_static[[s]])),
    data.frame(Model = "SVM", Skenario = s, Pendekatan = "Adaptive", hitung_metrik(y_uji[[s]], svm_adaptive[[s]])))
}
```

    ## 
    ## === SVM, skenario A , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 68  2
    ##      0 52  2
    ## 
    ## === SVM, skenario A , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 70  0
    ##      0 53  1
    ## 
    ## === SVM, skenario B , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 43  1
    ##      0 27  2
    ## 
    ## === SVM, skenario B , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 44  0
    ##      0 28  1
    ## 
    ## === SVM, skenario C , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 28  0
    ##      0 19  0
    ## 
    ## === SVM, skenario C , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 27  1
    ##      0 18  1

``` r
kable(kinerja_SVM[, kolom_tampil], digits = 4, row.names = FALSE, caption = "Kinerja SVM pada data uji")
```

| Model | Skenario | Pendekatan | Akurasi | Balanced_accuracy |    MCC | ROC_AUC |
|:------|:---------|:-----------|--------:|------------------:|-------:|--------:|
| SVM   | A        | Static     |  0.5645 |            0.5042 | 0.0238 |  0.5354 |
| SVM   | A        | Adaptive   |  0.5726 |            0.5093 | 0.1027 |  0.4870 |
| SVM   | B        | Static     |  0.6164 |            0.5231 | 0.1140 |  0.5596 |
| SVM   | B        | Adaptive   |  0.6164 |            0.5172 | 0.1452 |  0.5776 |
| SVM   | C        | Static     |  0.5957 |            0.5000 | 0.0000 |  0.4530 |
| SVM   | C        | Adaptive   |  0.5957 |            0.5085 | 0.0411 |  0.4511 |

Kinerja SVM pada data uji

## 6.4 XGBoost (XGB)

`xgb.train()` dengan `objective = "binary:logistic"`. XGBoost
membutuhkan X berupa matriks, jadi dibuat dua fungsi kecil:
`latih_xgb()` dan `peluang_xgb()`. Hiperparameter: nrounds (jumlah
pohon), max_depth, eta (learning rate), subsample.

**Penyetelan hiperparameter:** 6 kombinasi acak, dinilai dengan log loss
validasi silang 3 lipatan.

``` r
latih_xgb <- function(data, hp) {
  xgb.train(params = list(objective = "binary:logistic", max_depth = hp$max_depth,
                          eta = hp$eta, subsample = hp$subsample, seed = 42, nthread = 2),
            data = xgb.DMatrix(as.matrix(data[, -1]), label = as.numeric(data$Y == "1")),
            nrounds = hp$nrounds, verbose = 0)
}
peluang_xgb <- function(model, data) predict(model, xgb.DMatrix(as.matrix(data[, -1])))

set.seed(42)
grid_xgb <- expand.grid(nrounds = c(200, 400), max_depth = c(2, 3, 4), eta = c(0.01, 0.05, 0.1), subsample = c(0.7, 1))
grid_xgb <- grid_xgb[sample(nrow(grid_xgb), 6), ]

setel_xgb <- data.frame()
hp_xgb <- list()
for (s in skenario) {
  latih <- data_latih[[s]]
  for (i in 1:nrow(grid_xgb)) {
    nilai <- c()
    for (f in lipatan3[[s]]) {
      model <- latih_xgb(latih[f$latih, ], grid_xgb[i, ])
      p <- peluang_xgb(model, latih[f$validasi, ])
      nilai <- c(nilai, log_loss(y_latih[[s]][f$validasi], p))
    }
    setel_xgb <- rbind(setel_xgb, data.frame(Skenario = s, grid_xgb[i, ], log_loss = mean(nilai)))
  }
  hasil_s <- setel_xgb[setel_xgb$Skenario == s, ]
  hp_xgb[[s]] <- hasil_s[which.min(hasil_s$log_loss), ]
}
rownames(setel_xgb) <- NULL
kable(setel_xgb, digits = 5, caption = "Penyetelan XGBoost")
```

| Skenario | nrounds | max_depth |  eta | subsample | log_loss |
|:---------|--------:|----------:|-----:|----------:|---------:|
| A        |     200 |         2 | 0.01 |       0.7 |  0.69265 |
| A        |     200 |         2 | 0.05 |       1.0 |  0.72510 |
| A        |     400 |         3 | 0.05 |       0.7 |  0.83408 |
| A        |     400 |         4 | 0.10 |       0.7 |  1.00808 |
| A        |     400 |         2 | 0.05 |       1.0 |  0.79295 |
| A        |     200 |         4 | 0.10 |       0.7 |  0.89167 |
| B        |     200 |         2 | 0.01 |       0.7 |  0.68642 |
| B        |     200 |         2 | 0.05 |       1.0 |  0.73425 |
| B        |     400 |         3 | 0.05 |       0.7 |  0.84190 |
| B        |     400 |         4 | 0.10 |       0.7 |  0.98363 |
| B        |     400 |         2 | 0.05 |       1.0 |  0.78752 |
| B        |     200 |         4 | 0.10 |       0.7 |  0.87840 |
| C        |     200 |         2 | 0.01 |       0.7 |  0.70820 |
| C        |     200 |         2 | 0.05 |       1.0 |  0.83240 |
| C        |     400 |         3 | 0.05 |       0.7 |  1.01479 |
| C        |     400 |         4 | 0.10 |       0.7 |  1.20419 |
| C        |     400 |         2 | 0.05 |       1.0 |  0.96690 |
| C        |     200 |         4 | 0.10 |       0.7 |  1.04675 |

Penyetelan XGBoost

``` r
simpan_tabel(setel_xgb, "6_4_XGB_penyetelan")
```

**Pelatihan dan prediksi** dengan hiperparameter terpilih:

``` r
xgb_static <- list(); xgb_adaptive <- list(); xgb_oof <- list(); xgb_tanpa_tv <- list()
model_xgb_static <- list()      # disimpan untuk importance gain dan SHAP (Langkah 12)

for (s in skenario) {
  latih <- data_latih[[s]]
  uji   <- data_uji[[s]]
  hp    <- hp_xgb[[s]]

  # static
  model_xgb_static[[s]] <- latih_xgb(latih, hp)
  xgb_static[[s]] <- peluang_xgb(model_xgb_static[[s]], uji)

  # adaptive
  xgb_adaptive[[s]] <- xgb_static[[s]]
  for (posisi in blok[[s]][-1]) {
    data_baru <- rbind(latih, uji[1:(posisi[1] - 1), ])
    model_a <- latih_xgb(data_baru, hp)
    xgb_adaptive[[s]][posisi] <- peluang_xgb(model_a, uji[posisi, ])
  }

  # out-of-fold
  xgb_oof[[s]] <- rep(NA, nrow(latih))
  for (f in lipatan5[[s]]) {
    model_f <- latih_xgb(latih[f$latih, ], hp)
    xgb_oof[[s]][f$validasi] <- peluang_xgb(model_f, latih[f$validasi, ])
  }

  # tanpa tick volume
  kolom <- setdiff(names(latih), c("relvol", "dlogvol"))
  model_tv <- latih_xgb(latih[, kolom], hp)
  xgb_tanpa_tv[[s]] <- peluang_xgb(model_tv, uji[, kolom])
}
model_xgb_static$A
```

    ## ##### xgb.Booster
    ## call:
    ##   xgb.train(params = list(objective = "binary:logistic", max_depth = hp$max_depth, 
    ##     eta = hp$eta, subsample = hp$subsample, seed = 42, nthread = 2), 
    ##     data = xgb.DMatrix(as.matrix(data[, -1]), label = as.numeric(data$Y == 
    ##         "1")), nrounds = hp$nrounds, verbose = 0)
    ## # of features: 20 
    ## # of rounds:  200

Hasil XGBoost:

``` r
kinerja_XGB <- data.frame()
for (s in skenario) {
  cat("\n=== XGB, skenario", s, ", static ===\n");   print(matriks_konfusi(y_uji[[s]], xgb_static[[s]]))
  cat("\n=== XGB, skenario", s, ", adaptive ===\n"); print(matriks_konfusi(y_uji[[s]], xgb_adaptive[[s]]))
  kinerja_XGB <- rbind(kinerja_XGB,
    data.frame(Model = "XGB", Skenario = s, Pendekatan = "Static",   hitung_metrik(y_uji[[s]], xgb_static[[s]])),
    data.frame(Model = "XGB", Skenario = s, Pendekatan = "Adaptive", hitung_metrik(y_uji[[s]], xgb_adaptive[[s]])))
}
```

    ## 
    ## === XGB, skenario A , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 67  3
    ##      0 53  1
    ## 
    ## === XGB, skenario A , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 68  2
    ##      0 51  3
    ## 
    ## === XGB, skenario B , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 38  6
    ##      0 22  7
    ## 
    ## === XGB, skenario B , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 38  6
    ##      0 24  5
    ## 
    ## === XGB, skenario C , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 24  4
    ##      0 18  1
    ## 
    ## === XGB, skenario C , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 24  4
    ##      0 15  4

``` r
kable(kinerja_XGB[, kolom_tampil], digits = 4, row.names = FALSE, caption = "Kinerja XGBoost pada data uji")
```

| Model | Skenario | Pendekatan | Akurasi | Balanced_accuracy |     MCC | ROC_AUC |
|:------|:---------|:-----------|--------:|------------------:|--------:|--------:|
| XGB   | A        | Static     |  0.5484 |            0.4878 | -0.0683 |  0.6209 |
| XGB   | A        | Adaptive   |  0.5726 |            0.5135 |  0.0680 |  0.6265 |
| XGB   | B        | Static     |  0.6164 |            0.5525 |  0.1343 |  0.6567 |
| XGB   | B        | Adaptive   |  0.5890 |            0.5180 |  0.0493 |  0.6724 |
| XGB   | C        | Static     |  0.5319 |            0.4549 | -0.1436 |  0.7011 |
| XGB   | C        | Adaptive   |  0.5957 |            0.5338 |  0.0884 |  0.6823 |

Kinerja XGBoost pada data uji

------------------------------------------------------------------------

# Langkah 7. Ensemble satu per satu (subbab 4.6)

Ketiga ensemble dibentuk dari peluang keempat model di Langkah 6.

## 7.1 Hard voting (HV)

Setiap model memberi satu suara (bullish jika peluang \> 0,5). Ensemble
memilih bullish jika suara bullish lebih dari 2 dari 4; seri 2–2 =
bearish (persamaan 40). HV tidak menghasilkan peluang, sehingga ROC-AUC
tidak dihitung.

``` r
hv_static <- list(); hv_adaptive <- list()
for (s in skenario) {
  suara_static   <- (lr_static[[s]] > 0.5) + (rf_static[[s]] > 0.5) + (svm_static[[s]] > 0.5) + (xgb_static[[s]] > 0.5)
  suara_adaptive <- (lr_adaptive[[s]] > 0.5) + (rf_adaptive[[s]] > 0.5) + (svm_adaptive[[s]] > 0.5) + (xgb_adaptive[[s]] > 0.5)
  hv_static[[s]]   <- suara_static / 4          # proporsi suara bullish; bullish jika > 0,5
  hv_adaptive[[s]] <- suara_adaptive / 4
}

kinerja_HV <- data.frame()
for (s in skenario) {
  cat("\n=== HV, skenario", s, ", static ===\n");   print(matriks_konfusi(y_uji[[s]], hv_static[[s]]))
  cat("\n=== HV, skenario", s, ", adaptive ===\n"); print(matriks_konfusi(y_uji[[s]], hv_adaptive[[s]]))
  kinerja_HV <- rbind(kinerja_HV,
    data.frame(Model = "HV", Skenario = s, Pendekatan = "Static",   hitung_metrik(y_uji[[s]], hv_static[[s]], FALSE)),
    data.frame(Model = "HV", Skenario = s, Pendekatan = "Adaptive", hitung_metrik(y_uji[[s]], hv_adaptive[[s]], FALSE)))
}
```

    ## 
    ## === HV, skenario A , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 66  4
    ##      0 52  2
    ## 
    ## === HV, skenario A , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 68  2
    ##      0 50  4
    ## 
    ## === HV, skenario B , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 37  7
    ##      0 22  7
    ## 
    ## === HV, skenario B , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 37  7
    ##      0 22  7
    ## 
    ## === HV, skenario C , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 24  4
    ##      0 17  2
    ## 
    ## === HV, skenario C , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 24  4
    ##      0 15  4

``` r
kable(kinerja_HV[, kolom_tampil], digits = 4, row.names = FALSE, caption = "Kinerja hard voting pada data uji")
```

| Model | Skenario | Pendekatan | Akurasi | Balanced_accuracy |     MCC | ROC_AUC |
|:------|:---------|:-----------|--------:|------------------:|--------:|:--------|
| HV    | A        | Static     |  0.5484 |            0.4899 | -0.0465 | NA      |
| HV    | A        | Adaptive   |  0.5806 |            0.5228 |  0.1051 | NA      |
| HV    | B        | Static     |  0.6027 |            0.5411 |  0.1023 | NA      |
| HV    | B        | Adaptive   |  0.6027 |            0.5411 |  0.1023 | NA      |
| HV    | C        | Static     |  0.5532 |            0.4812 | -0.0553 | NA      |
| HV    | C        | Adaptive   |  0.5957 |            0.5338 |  0.0884 | NA      |

Kinerja hard voting pada data uji

## 7.2 Soft voting (SV)

Peluang ensemble = rata-rata peluang keempat model dengan bobot sama
(persamaan 41).

``` r
sv_static <- list(); sv_adaptive <- list()
for (s in skenario) {
  sv_static[[s]]   <- (lr_static[[s]] + rf_static[[s]] + svm_static[[s]] + xgb_static[[s]]) / 4
  sv_adaptive[[s]] <- (lr_adaptive[[s]] + rf_adaptive[[s]] + svm_adaptive[[s]] + xgb_adaptive[[s]]) / 4
}

kinerja_SV <- data.frame()
for (s in skenario) {
  cat("\n=== SV, skenario", s, ", static ===\n");   print(matriks_konfusi(y_uji[[s]], sv_static[[s]]))
  cat("\n=== SV, skenario", s, ", adaptive ===\n"); print(matriks_konfusi(y_uji[[s]], sv_adaptive[[s]]))
  kinerja_SV <- rbind(kinerja_SV,
    data.frame(Model = "SV", Skenario = s, Pendekatan = "Static",   hitung_metrik(y_uji[[s]], sv_static[[s]])),
    data.frame(Model = "SV", Skenario = s, Pendekatan = "Adaptive", hitung_metrik(y_uji[[s]], sv_adaptive[[s]])))
}
```

    ## 
    ## === SV, skenario A , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 65  5
    ##      0 51  3
    ## 
    ## === SV, skenario A , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 67  3
    ##      0 49  5
    ## 
    ## === SV, skenario B , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 36  8
    ##      0 21  8
    ## 
    ## === SV, skenario B , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 37  7
    ##      0 22  7
    ## 
    ## === SV, skenario C , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 25  3
    ##      0 16  3
    ## 
    ## === SV, skenario C , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 25  3
    ##      0 16  3

``` r
kable(kinerja_SV[, kolom_tampil], digits = 4, row.names = FALSE, caption = "Kinerja soft voting pada data uji")
```

| Model | Skenario | Pendekatan | Akurasi | Balanced_accuracy |     MCC | ROC_AUC |
|:------|:---------|:-----------|--------:|------------------:|--------:|--------:|
| SV    | A        | Static     |  0.5484 |            0.4921 | -0.0320 |  0.5833 |
| SV    | A        | Adaptive   |  0.5806 |            0.5249 |  0.1004 |  0.5728 |
| SV    | B        | Static     |  0.6027 |            0.5470 |  0.1112 |  0.6082 |
| SV    | B        | Adaptive   |  0.6027 |            0.5411 |  0.1023 |  0.6230 |
| SV    | C        | Static     |  0.5957 |            0.5254 |  0.0746 |  0.6617 |
| SV    | C        | Adaptive   |  0.5957 |            0.5254 |  0.0746 |  0.6278 |

Kinerja soft voting pada data uji

## 7.3 Stacking (STK)

Meta-learner = regresi logistik dengan peluang keempat model sebagai
prediktor (persamaan 42).

- **Static**: meta-learner dilatih dari prediksi out-of-fold pada data
  latih.
- **Adaptive**: setiap blok, meta-learner dilatih ulang dengan tambahan
  prediksi adaptive yang labelnya sudah teramati.

``` r
stk_static <- list(); stk_adaptive <- list(); koef_meta <- data.frame(); meta_static <- list()
for (s in skenario) {
  # data untuk meta-learner: Y data latih + prediksi out-of-fold keempat model
  data_meta <- data.frame(Y = y_latih[[s]], LR = lr_oof[[s]], RF = rf_oof[[s]], SVM = svm_oof[[s]], XGB = xgb_oof[[s]])
  data_meta <- na.omit(data_meta)                  # baris awal tidak punya prediksi out-of-fold

  # static
  meta_static[[s]] <- glm(Y ~ ., data = data_meta, family = binomial)
  pred_static <- data.frame(LR = lr_static[[s]], RF = rf_static[[s]], SVM = svm_static[[s]], XGB = xgb_static[[s]])
  stk_static[[s]] <- predict(meta_static[[s]], pred_static, type = "response")
  koef_meta <- rbind(koef_meta, data.frame(Skenario = s, Baris_OOF = nrow(data_meta), t(coef(meta_static[[s]]))))

  # adaptive
  pred_adaptive <- data.frame(LR = lr_adaptive[[s]], RF = rf_adaptive[[s]], SVM = svm_adaptive[[s]], XGB = xgb_adaptive[[s]])
  stk_adaptive[[s]] <- rep(NA, nrow(pred_adaptive))
  for (posisi in blok[[s]]) {
    sudah <- seq_len(posisi[1] - 1)                # hari uji yang labelnya sudah teramati
    data_meta_a <- rbind(data_meta, data.frame(Y = y_uji[[s]][sudah], pred_adaptive[sudah, ]))
    meta_a <- glm(Y ~ ., data = data_meta_a, family = binomial)
    stk_adaptive[[s]][posisi] <- predict(meta_a, pred_adaptive[posisi, ], type = "response")
  }
}
summary(meta_static$A)
```

    ## 
    ## Call:
    ## glm(formula = Y ~ ., family = binomial, data = data_meta)
    ## 
    ## Coefficients:
    ##             Estimate Std. Error
    ## (Intercept)   0.7185     1.3282
    ## LR            0.7163     0.4843
    ## RF            2.7120     2.4289
    ## SVM          -2.0971     2.9749
    ## XGB          -2.3133     2.4353
    ##             z value Pr(>|z|)
    ## (Intercept)   0.541    0.589
    ## LR            1.479    0.139
    ## RF            1.117    0.264
    ## SVM          -0.705    0.481
    ## XGB          -0.950    0.342
    ## 
    ## (Dispersion parameter for binomial family taken to be 1)
    ## 
    ##     Null deviance: 1247.3  on 904  degrees of freedom
    ## Residual deviance: 1242.0  on 900  degrees of freedom
    ## AIC: 1252
    ## 
    ## Number of Fisher Scoring iterations: 4

``` r
kable(koef_meta, digits = 4, row.names = FALSE, caption = "Koefisien meta-learner stacking (static)")
```

| Skenario | Baris_OOF | X.Intercept. |      LR |      RF |     SVM |     XGB |
|:---------|----------:|-------------:|--------:|--------:|--------:|--------:|
| A        |       905 |       0.7185 |  0.7163 |  2.7120 | -2.0971 | -2.3133 |
| B        |       540 |       0.6173 |  0.3247 |  0.4738 | -1.8848 |  0.4340 |
| C        |       345 |       2.3226 | -0.0374 | -2.8050 | -1.6297 |  0.8481 |

Koefisien meta-learner stacking (static)

``` r
simpan_tabel(koef_meta, "7_3_STK_koefisien_meta")

kinerja_STK <- data.frame()
for (s in skenario) {
  cat("\n=== STK, skenario", s, ", static ===\n");   print(matriks_konfusi(y_uji[[s]], stk_static[[s]]))
  cat("\n=== STK, skenario", s, ", adaptive ===\n"); print(matriks_konfusi(y_uji[[s]], stk_adaptive[[s]]))
  kinerja_STK <- rbind(kinerja_STK,
    data.frame(Model = "STK", Skenario = s, Pendekatan = "Static",   hitung_metrik(y_uji[[s]], stk_static[[s]])),
    data.frame(Model = "STK", Skenario = s, Pendekatan = "Adaptive", hitung_metrik(y_uji[[s]], stk_adaptive[[s]])))
}
```

    ## 
    ## === STK, skenario A , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 70  0
    ##      0 54  0
    ## 
    ## === STK, skenario A , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 70  0
    ##      0 52  2
    ## 
    ## === STK, skenario B , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 44  0
    ##      0 29  0
    ## 
    ## === STK, skenario B , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 43  1
    ##      0 29  0
    ## 
    ## === STK, skenario C , static ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 28  0
    ##      0 19  0
    ## 
    ## === STK, skenario C , adaptive ===
    ##       Prediksi
    ## Aktual  1  0
    ##      1 28  0
    ##      0 19  0

``` r
kable(kinerja_STK[, kolom_tampil], digits = 4, row.names = FALSE, caption = "Kinerja stacking pada data uji")
```

| Model | Skenario | Pendekatan | Akurasi | Balanced_accuracy |     MCC | ROC_AUC |
|:------|:---------|:-----------|--------:|------------------:|--------:|--------:|
| STK   | A        | Static     |  0.5645 |            0.5000 |  0.0000 |  0.5376 |
| STK   | A        | Adaptive   |  0.5806 |            0.5185 |  0.1458 |  0.5635 |
| STK   | B        | Static     |  0.6027 |            0.5000 |  0.0000 |  0.6121 |
| STK   | B        | Adaptive   |  0.5890 |            0.4886 | -0.0957 |  0.6034 |
| STK   | C        | Static     |  0.5957 |            0.5000 |  0.0000 |  0.2613 |
| STK   | C        | Adaptive   |  0.5957 |            0.5000 |  0.0000 |  0.3985 |

Kinerja stacking pada data uji

------------------------------------------------------------------------

# Langkah 8. Perbandingan semua model, model pembanding, dan uji ensemble vs individual (subbab 4.6.4)

Dua pembanding ditambahkan (subbab 2.5.3): **mayoritas** (selalu menebak
kelas terbanyak data latih) dan **persistensi** (mengulang arah hari t).

## 8a. Hiperparameter terpilih

``` r
tabel_hp <- data.frame()
for (s in skenario) {
  tabel_hp <- rbind(tabel_hp,
    data.frame(Skenario = s, Model = "LR",  Hiperparameter = "-", Log_loss_CV = NA),
    data.frame(Skenario = s, Model = "RF",  Hiperparameter = paste0("num.trees = ", hp_rf[[s]]$num.trees,
               "; max.depth = ", hp_rf[[s]]$max.depth, "; min.node.size = ", hp_rf[[s]]$min.node.size),
               Log_loss_CV = hp_rf[[s]]$log_loss),
    data.frame(Skenario = s, Model = "SVM", Hiperparameter = paste0("cost = ", hp_svm[[s]]$cost,
               "; gamma = ", hp_svm[[s]]$gamma), Log_loss_CV = hp_svm[[s]]$log_loss),
    data.frame(Skenario = s, Model = "XGB", Hiperparameter = paste0("nrounds = ", hp_xgb[[s]]$nrounds,
               "; max_depth = ", hp_xgb[[s]]$max_depth, "; eta = ", hp_xgb[[s]]$eta,
               "; subsample = ", hp_xgb[[s]]$subsample), Log_loss_CV = hp_xgb[[s]]$log_loss))
}
kable(tabel_hp, digits = 5, row.names = FALSE, caption = "Hiperparameter terpilih")
```

| Skenario | Model | Hiperparameter | Log_loss_CV |
|:---|:---|:---|---:|
| A | LR | \- | NA |
| A | RF | num.trees = 200; max.depth = 8; min.node.size = 100 | 0.68988 |
| A | SVM | cost = 1; gamma = 0.01 | 0.69133 |
| A | XGB | nrounds = 200; max_depth = 2; eta = 0.01; subsample = 0.7 | 0.69265 |
| B | LR | \- | NA |
| B | RF | num.trees = 200; max.depth = 8; min.node.size = 100 | 0.68857 |
| B | SVM | cost = 1; gamma = 0.05 | 0.68786 |
| B | XGB | nrounds = 200; max_depth = 2; eta = 0.01; subsample = 0.7 | 0.68642 |
| C | LR | \- | NA |
| C | RF | num.trees = 200; max.depth = 8; min.node.size = 100 | 0.69200 |
| C | SVM | cost = 1; gamma = 0.01 | 0.68286 |
| C | XGB | nrounds = 200; max_depth = 2; eta = 0.01; subsample = 0.7 | 0.70820 |

Hiperparameter terpilih

``` r
simpan_tabel(tabel_hp, "8_hiperparameter_terpilih")
```

## 8b. Tabel perbandingan kinerja

``` r
kinerja <- rbind(kinerja_LR, kinerja_RF, kinerja_SVM, kinerja_XGB, kinerja_HV, kinerja_SV, kinerja_STK)
for (s in skenario) {
  kelas_mayoritas <- ifelse(mean(y_latih[[s]]) > 0.5, 1, 0)
  kinerja <- rbind(kinerja,
    data.frame(Model = "Mayoritas", Skenario = s, Pendekatan = "Pembanding",
               hitung_metrik(y_uji[[s]], rep(kelas_mayoritas, length(y_uji[[s]])), FALSE)),
    data.frame(Model = "Persistensi", Skenario = s, Pendekatan = "Pembanding",
               hitung_metrik(y_uji[[s]], data_model$persistensi[baris_uji[[s]]], FALSE)))
}
kinerja <- kinerja[order(kinerja$Skenario, match(kinerja$Pendekatan, c("Static", "Adaptive", "Pembanding"))), ]
rownames(kinerja) <- NULL
kable(kinerja[, kolom_tampil], digits = 4, caption = "Perbandingan kinerja semua model pada data uji")
```

| Model       | Skenario | Pendekatan | Akurasi | Balanced_accuracy |     MCC | ROC_AUC |
|:------------|:---------|:-----------|--------:|------------------:|--------:|--------:|
| LR          | A        | Static     |  0.5403 |            0.4955 | -0.0124 |  0.5611 |
| RF          | A        | Static     |  0.5565 |            0.5034 |  0.0120 |  0.5937 |
| SVM         | A        | Static     |  0.5645 |            0.5042 |  0.0238 |  0.5354 |
| XGB         | A        | Static     |  0.5484 |            0.4878 | -0.0683 |  0.6209 |
| HV          | A        | Static     |  0.5484 |            0.4899 | -0.0465 |      NA |
| SV          | A        | Static     |  0.5484 |            0.4921 | -0.0320 |  0.5833 |
| STK         | A        | Static     |  0.5645 |            0.5000 |  0.0000 |  0.5376 |
| LR          | A        | Adaptive   |  0.5565 |            0.5161 |  0.0412 |  0.5537 |
| RF          | A        | Adaptive   |  0.5806 |            0.5312 |  0.0978 |  0.5947 |
| SVM         | A        | Adaptive   |  0.5726 |            0.5093 |  0.1027 |  0.4870 |
| XGB         | A        | Adaptive   |  0.5726 |            0.5135 |  0.0680 |  0.6265 |
| HV          | A        | Adaptive   |  0.5806 |            0.5228 |  0.1051 |      NA |
| SV          | A        | Adaptive   |  0.5806 |            0.5249 |  0.1004 |  0.5728 |
| STK         | A        | Adaptive   |  0.5806 |            0.5185 |  0.1458 |  0.5635 |
| Mayoritas   | A        | Pembanding |  0.5645 |            0.5000 |  0.0000 |      NA |
| Persistensi | A        | Pembanding |  0.4597 |            0.4516 | -0.0966 |      NA |
| LR          | B        | Static     |  0.5616 |            0.5247 |  0.0520 |  0.5533 |
| RF          | B        | Static     |  0.6164 |            0.5643 |  0.1488 |  0.6309 |
| SVM         | B        | Static     |  0.6164 |            0.5231 |  0.1140 |  0.5596 |
| XGB         | B        | Static     |  0.6164 |            0.5525 |  0.1343 |  0.6567 |
| HV          | B        | Static     |  0.6027 |            0.5411 |  0.1023 |      NA |
| SV          | B        | Static     |  0.6027 |            0.5470 |  0.1112 |  0.6082 |
| STK         | B        | Static     |  0.6027 |            0.5000 |  0.0000 |  0.6121 |
| LR          | B        | Adaptive   |  0.5479 |            0.5074 |  0.0159 |  0.5494 |
| RF          | B        | Adaptive   |  0.6575 |            0.6101 |  0.2500 |  0.6497 |
| SVM         | B        | Adaptive   |  0.6164 |            0.5172 |  0.1452 |  0.5776 |
| XGB         | B        | Adaptive   |  0.5890 |            0.5180 |  0.0493 |  0.6724 |
| HV          | B        | Adaptive   |  0.6027 |            0.5411 |  0.1023 |      NA |
| SV          | B        | Adaptive   |  0.6027 |            0.5411 |  0.1023 |  0.6230 |
| STK         | B        | Adaptive   |  0.5890 |            0.4886 | -0.0957 |  0.6034 |
| Mayoritas   | B        | Pembanding |  0.6027 |            0.5000 |  0.0000 |      NA |
| Persistensi | B        | Pembanding |  0.4384 |            0.4165 | -0.1660 |      NA |
| LR          | C        | Static     |  0.4681 |            0.4859 | -0.0282 |  0.5226 |
| RF          | C        | Static     |  0.6170 |            0.5432 |  0.1376 |  0.7312 |
| SVM         | C        | Static     |  0.5957 |            0.5000 |  0.0000 |  0.4530 |
| XGB         | C        | Static     |  0.5319 |            0.4549 | -0.1436 |  0.7011 |
| HV          | C        | Static     |  0.5532 |            0.4812 | -0.0553 |      NA |
| SV          | C        | Static     |  0.5957 |            0.5254 |  0.0746 |  0.6617 |
| STK         | C        | Static     |  0.5957 |            0.5000 |  0.0000 |  0.2613 |
| LR          | C        | Adaptive   |  0.5106 |            0.5047 |  0.0092 |  0.5150 |
| RF          | C        | Adaptive   |  0.6383 |            0.5695 |  0.2046 |  0.7030 |
| SVM         | C        | Adaptive   |  0.5957 |            0.5085 |  0.0411 |  0.4511 |
| XGB         | C        | Adaptive   |  0.5957 |            0.5338 |  0.0884 |  0.6823 |
| HV          | C        | Adaptive   |  0.5957 |            0.5338 |  0.0884 |      NA |
| SV          | C        | Adaptive   |  0.5957 |            0.5254 |  0.0746 |  0.6278 |
| STK         | C        | Adaptive   |  0.5957 |            0.5000 |  0.0000 |  0.3985 |
| Mayoritas   | C        | Pembanding |  0.5957 |            0.5000 |  0.0000 |      NA |
| Persistensi | C        | Pembanding |  0.4043 |            0.3816 | -0.2368 |      NA |

Perbandingan kinerja semua model pada data uji

``` r
simpan_tabel(kinerja, "8_kinerja_semua_model")
```

## 8c. Menyatukan peluang dan kelas prediksi

``` r
nama_model  <- c("LR", "RF", "SVM", "XGB")
semua_model <- c(nama_model, "HV", "SV", "STK")
peluang_static <- list(); peluang_adaptive <- list(); peluang_tanpa_tv <- list()
for (s in skenario) {
  peluang_static[[s]] <- cbind(LR = lr_static[[s]], RF = rf_static[[s]], SVM = svm_static[[s]], XGB = xgb_static[[s]],
                               HV = hv_static[[s]], SV = sv_static[[s]], STK = stk_static[[s]])
  peluang_adaptive[[s]] <- cbind(LR = lr_adaptive[[s]], RF = rf_adaptive[[s]], SVM = svm_adaptive[[s]], XGB = xgb_adaptive[[s]],
                                 HV = hv_adaptive[[s]], SV = sv_adaptive[[s]], STK = stk_adaptive[[s]])
  peluang_tanpa_tv[[s]] <- cbind(LR = lr_tanpa_tv[[s]], RF = rf_tanpa_tv[[s]], SVM = svm_tanpa_tv[[s]], XGB = xgb_tanpa_tv[[s]])
}
peluang <- list(Static = peluang_static, Adaptive = peluang_adaptive)
kelas <- function(pd, s, m) as.integer(peluang[[pd]][[s]][, m] > 0.5)

# Prediksi harian skenario A untuk lampiran
prediksi_A <- data.frame(Tanggal_t1 = data_model$tanggal[baris_uji$A], Y_aktual = y_uji$A,
                         round(peluang_static$A, 4))
names(prediksi_A)[3:9] <- paste0(names(prediksi_A)[3:9], "_static")
simpan_tabel(prediksi_A, "8_peluang_harian_skenario_A")
head(prediksi_A)
```

    ##      Tanggal_t1 Y_aktual
    ## 1088 2026-04-28        0
    ## 1089 2026-04-29        0
    ## 1090 2026-04-30        1
    ## 1091 2026-05-01        0
    ## 1092 2026-05-04        0
    ## 1093 2026-05-05        1
    ##      LR_static RF_static
    ## 1088    0.5006    0.6107
    ## 1089    0.6331    0.6787
    ## 1090    0.6387    0.6593
    ## 1091    0.5327    0.5136
    ## 1092    0.6603    0.5516
    ## 1093    0.6631    0.6296
    ##      SVM_static XGB_static
    ## 1088     0.5518     0.5789
    ## 1089     0.5754     0.6274
    ## 1090     0.5734     0.6455
    ## 1091     0.5410     0.5398
    ## 1092     0.5728     0.5335
    ## 1093     0.5734     0.6110
    ##      HV_static SV_static
    ## 1088         1    0.5605
    ## 1089         1    0.6286
    ## 1090         1    0.6292
    ## 1091         1    0.5318
    ## 1092         1    0.5796
    ## 1093         1    0.6193
    ##      STK_static
    ## 1088     0.5590
    ## 1089     0.5878
    ## 1090     0.5667
    ## 1091     0.5274
    ## 1092     0.5627
    ## 1093     0.5708

## 8d. Grafik MCC semua model

``` r
data_mcc <- kinerja[kinerja$Pendekatan != "Pembanding", ]
data_mcc$Model <- factor(data_mcc$Model, levels = rev(semua_model))
data_mcc$Pendekatan <- factor(data_mcc$Pendekatan, levels = c("Static", "Adaptive"))
data_mcc$Skenario <- paste("Skenario", data_mcc$Skenario)
g_mcc <- ggplot(data_mcc, aes(MCC, Model, colour = Pendekatan, shape = Pendekatan)) +
  geom_vline(xintercept = 0, linetype = "dashed") +
  geom_point(size = 2.8) +
  facet_wrap(~ Skenario, nrow = 1) +
  scale_colour_manual(values = warna_pendekatan) + scale_shape_manual(values = c(Static = 16, Adaptive = 17)) +
  labs(x = "MCC pada data uji", y = NULL, colour = NULL, shape = NULL) + tema
g_mcc
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/gabung-grafik-mcc-1.png)<!-- -->

``` r
simpan_gambar(g_mcc, "IV_3_mcc_semua_model", tinggi = 3.8)
```

**Grafik akurasi semua model dan akurasi model mayoritas.**

``` r
garis_mayoritas <- kinerja[kinerja$Model == "Mayoritas", c("Skenario", "Akurasi")]
garis_mayoritas$Skenario <- paste("Skenario", garis_mayoritas$Skenario)
g_akurasi <- ggplot(data_mcc, aes(Akurasi, Model, colour = Pendekatan, shape = Pendekatan)) +
  geom_vline(data = garis_mayoritas, aes(xintercept = Akurasi), linetype = "dashed") +
  geom_vline(xintercept = 0.5, linetype = "dotted") +
  geom_point(size = 2.8) +
  facet_wrap(~ Skenario, nrow = 1) +
  scale_colour_manual(values = warna_pendekatan) + scale_shape_manual(values = c(Static = 16, Adaptive = 17)) +
  labs(x = "Akurasi pada data uji", y = NULL, colour = NULL, shape = NULL) + tema
g_akurasi
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/gabung-grafik-akurasi-1.png)<!-- -->

``` r
simpan_gambar(g_akurasi, "IV_akurasi_vs_mayoritas", tinggi = 3.8)
```

## 8e. Fungsi uji permutasi

Fungsi uji (subbab 2.5.5):

- **Uji permutasi MCC** (persamaan 47): label data uji diacak `B_perm`
  kali terhadap prediksi yang tetap. Satu arah: nilai-p = (1 + banyaknya
  MCC acak ≥ MCC model) / (B + 1).
- **Uji permutasi berpasangan** (persamaan 48): prediksi dua model
  ditukar per hari dengan peluang 1/2. Dua arah: nilai-p = (1 +
  banyaknya \|D acak\| ≥ \|D\|) / (B + 1).
- Nilai-p dikoreksi Holm di dalam setiap kelompok uji (persamaan 49).

``` r
uji_permutasi_mcc <- function(aktual, pred, B = B_perm) {
  mcc_obs  <- mcc(aktual, pred)
  mcc_acak <- replicate(B, mcc(sample(aktual), pred))
  data.frame(MCC = mcc_obs, Rata_MCC_acak = mean(mcc_acak), Persentil_95_acak = quantile(mcc_acak, 0.95),
             p = (1 + sum(mcc_acak >= mcc_obs - 1e-12)) / (B + 1))
}

uji_permutasi_berpasangan <- function(aktual, pred_a, pred_b, B = B_perm) {
  D <- mcc(aktual, pred_a) - mcc(aktual, pred_b)
  D_acak <- replicate(B, {
    tukar <- sample(c(TRUE, FALSE), length(aktual), replace = TRUE)
    mcc(aktual, ifelse(tukar, pred_b, pred_a)) - mcc(aktual, ifelse(tukar, pred_a, pred_b))
  })
  data.frame(MCC_A = mcc(aktual, pred_a), MCC_B = mcc(aktual, pred_b), D = D,
             Hari_berbeda = sum(pred_a != pred_b),
             p = (1 + sum(abs(D_acak) >= abs(D) - 1e-12)) / (B + 1))
}

tambah_holm <- function(tabel) {
  tabel$p_Holm    <- p.adjust(tabel$p, "holm")
  tabel$Keputusan <- keputusan(tabel$p_Holm)
  rownames(tabel) <- NULL
  tabel
}
```

## 8f. Uji permutasi berpasangan: ensemble vs model individual (static)

- H0: kinerja ensemble dan model individual sama. H1: berbeda.

``` r
set.seed(42)
uji_ensemble <- data.frame()
for (s in skenario) for (e in c("HV", "SV", "STK")) for (m in nama_model) {
  uji_ensemble <- rbind(uji_ensemble, data.frame(Skenario = s, Model_A = e, Model_B = m,
                        uji_permutasi_berpasangan(y_uji[[s]], kelas("Static", s, e), kelas("Static", s, m))))
}
uji_ensemble <- tambah_holm(uji_ensemble)
kable(uji_ensemble, digits = 4, caption = "Uji permutasi berpasangan: ensemble vs model individual (static)")
```

| Skenario | Model_A | Model_B | MCC_A | MCC_B | D | Hari_berbeda | p | p_Holm | Keputusan |
|:---|:---|:---|---:|---:|---:|---:|---:|---:|:---|
| A | HV | LR | -0.0465 | -0.0124 | -0.0341 | 15 | 0.7652 | 1 | Gagal tolak H0 |
| A | HV | RF | -0.0465 | 0.0120 | -0.0585 | 5 | 0.4404 | 1 | Gagal tolak H0 |
| A | HV | SVM | -0.0465 | 0.0238 | -0.0702 | 2 | 0.4940 | 1 | Gagal tolak H0 |
| A | HV | XGB | -0.0465 | -0.0683 | 0.0218 | 2 | 1.0000 | 1 | Gagal tolak H0 |
| A | SV | LR | -0.0320 | -0.0124 | -0.0197 | 13 | 0.8299 | 1 | Gagal tolak H0 |
| A | SV | RF | -0.0320 | 0.0120 | -0.0440 | 7 | 0.6563 | 1 | Gagal tolak H0 |
| A | SV | SVM | -0.0320 | 0.0238 | -0.0558 | 4 | 0.6206 | 1 | Gagal tolak H0 |
| A | SV | XGB | -0.0320 | -0.0683 | 0.0363 | 4 | 0.7623 | 1 | Gagal tolak H0 |
| A | STK | LR | 0.0000 | -0.0124 | 0.0124 | 19 | 0.9113 | 1 | Gagal tolak H0 |
| A | STK | RF | 0.0000 | 0.0120 | -0.0120 | 11 | 0.9686 | 1 | Gagal tolak H0 |
| A | STK | SVM | 0.0000 | 0.0238 | -0.0238 | 4 | 0.7544 | 1 | Gagal tolak H0 |
| A | STK | XGB | 0.0000 | -0.0683 | 0.0683 | 4 | 0.6211 | 1 | Gagal tolak H0 |
| B | HV | LR | 0.1023 | 0.0520 | 0.0503 | 15 | 0.6793 | 1 | Gagal tolak H0 |
| B | HV | RF | 0.1023 | 0.1488 | -0.0465 | 5 | 0.6228 | 1 | Gagal tolak H0 |
| B | HV | SVM | 0.1023 | 0.1140 | -0.0117 | 11 | 1.0000 | 1 | Gagal tolak H0 |
| B | HV | XGB | 0.1023 | 0.1343 | -0.0320 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| B | SV | LR | 0.1112 | 0.0520 | 0.0592 | 13 | 0.5960 | 1 | Gagal tolak H0 |
| B | SV | RF | 0.1112 | 0.1488 | -0.0376 | 9 | 0.8202 | 1 | Gagal tolak H0 |
| B | SV | SVM | 0.1112 | 0.1140 | -0.0027 | 13 | 1.0000 | 1 | Gagal tolak H0 |
| B | SV | XGB | 0.1112 | 0.1343 | -0.0231 | 3 | 1.0000 | 1 | Gagal tolak H0 |
| B | STK | LR | 0.0000 | 0.0520 | -0.0520 | 23 | 0.7988 | 1 | Gagal tolak H0 |
| B | STK | RF | 0.0000 | 0.1488 | -0.1488 | 17 | 0.3638 | 1 | Gagal tolak H0 |
| B | STK | SVM | 0.0000 | 0.1140 | -0.1140 | 3 | 0.4986 | 1 | Gagal tolak H0 |
| B | STK | XGB | 0.0000 | 0.1343 | -0.1343 | 13 | 0.5816 | 1 | Gagal tolak H0 |
| C | HV | LR | -0.0553 | -0.0282 | -0.0271 | 22 | 0.8591 | 1 | Gagal tolak H0 |
| C | HV | RF | -0.0553 | 0.1376 | -0.1929 | 3 | 0.2479 | 1 | Gagal tolak H0 |
| C | HV | SVM | -0.0553 | 0.0000 | -0.0553 | 6 | 0.8136 | 1 | Gagal tolak H0 |
| C | HV | XGB | -0.0553 | -0.1436 | 0.0883 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| C | SV | LR | 0.0746 | -0.0282 | 0.1028 | 22 | 0.6594 | 1 | Gagal tolak H0 |
| C | SV | RF | 0.0746 | 0.1376 | -0.0630 | 3 | 1.0000 | 1 | Gagal tolak H0 |
| C | SV | SVM | 0.0746 | 0.0000 | 0.0746 | 6 | 0.7113 | 1 | Gagal tolak H0 |
| C | SV | XGB | 0.0746 | -0.1436 | 0.2182 | 3 | 0.2487 | 1 | Gagal tolak H0 |
| C | STK | LR | 0.0000 | -0.0282 | 0.0282 | 28 | 0.8819 | 1 | Gagal tolak H0 |
| C | STK | RF | 0.0000 | 0.1376 | -0.1376 | 5 | 0.4330 | 1 | Gagal tolak H0 |
| C | STK | SVM | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | STK | XGB | 0.0000 | -0.1436 | 0.1436 | 5 | 0.3706 | 1 | Gagal tolak H0 |

Uji permutasi berpasangan: ensemble vs model individual (static)

``` r
simpan_tabel(uji_ensemble, "9b_uji_ensemble_vs_individual")
cat("H0 ditolak sebelum koreksi:", sum(uji_ensemble$p < alpha), "| setelah Holm:", sum(uji_ensemble$p_Holm < alpha), "dari", nrow(uji_ensemble), "\n")
```

    ## H0 ditolak sebelum koreksi: 0 | setelah Holm: 0 dari 36

------------------------------------------------------------------------

# Langkah 9. Uji permutasi MCC: apakah model lebih baik daripada kebetulan? (subbab 4.7)

- H0: prediksi model saling bebas dengan label aktual. H1: MCC model
  lebih besar daripada yang dapat terjadi karena kebetulan.

``` r
set.seed(42)
uji_mcc <- data.frame()
for (pd in c("Static", "Adaptive")) for (s in skenario) for (m in semua_model) {
  uji_mcc <- rbind(uji_mcc, data.frame(Pendekatan = pd, Skenario = s, Model = m,
                                       uji_permutasi_mcc(y_uji[[s]], kelas(pd, s, m))))
}
uji_mcc <- tambah_holm(uji_mcc)
kable(uji_mcc, digits = 4, caption = "Uji permutasi MCC (B = 9.999)")
```

| Pendekatan | Skenario | Model | MCC | Rata_MCC_acak | Persentil_95_acak | p | p_Holm | Keputusan |
|:---|:---|:---|---:|---:|---:|---:|---:|:---|
| Static | A | LR | -0.0124 | -0.0025 | 0.1682 | 0.6375 | 1 | Gagal tolak H0 |
| Static | A | RF | 0.0120 | 0.0007 | 0.1264 | 0.5755 | 1 | Gagal tolak H0 |
| Static | A | SVM | 0.0238 | 0.0003 | 0.1158 | 0.5856 | 1 | Gagal tolak H0 |
| Static | A | XGB | -0.0683 | 0.0001 | 0.1158 | 0.9049 | 1 | Gagal tolak H0 |
| Static | A | HV | -0.0465 | -0.0004 | 0.1809 | 0.8240 | 1 | Gagal tolak H0 |
| Static | A | SV | -0.0320 | -0.0004 | 0.1666 | 0.7587 | 1 | Gagal tolak H0 |
| Static | A | STK | 0.0000 | 0.0000 | 0.0000 | 1.0000 | 1 | Gagal tolak H0 |
| Static | B | LR | 0.0520 | 0.0008 | 0.1725 | 0.4222 | 1 | Gagal tolak H0 |
| Static | B | RF | 0.1488 | 0.0005 | 0.2150 | 0.1620 | 1 | Gagal tolak H0 |
| Static | B | SVM | 0.1140 | 0.0004 | 0.2550 | 0.3467 | 1 | Gagal tolak H0 |
| Static | B | XGB | 0.1343 | 0.0005 | 0.2075 | 0.2019 | 1 | Gagal tolak H0 |
| Static | B | HV | 0.1023 | -0.0011 | 0.1734 | 0.2754 | 1 | Gagal tolak H0 |
| Static | B | SV | 0.1112 | -0.0008 | 0.1789 | 0.2509 | 1 | Gagal tolak H0 |
| Static | B | STK | 0.0000 | 0.0000 | 0.0000 | 1.0000 | 1 | Gagal tolak H0 |
| Static | C | LR | -0.0282 | -0.0002 | 0.2368 | 0.6880 | 1 | Gagal tolak H0 |
| Static | C | RF | 0.1376 | 0.0000 | 0.2782 | 0.3143 | 1 | Gagal tolak H0 |
| Static | C | SVM | 0.0000 | 0.0000 | 0.0000 | 1.0000 | 1 | Gagal tolak H0 |
| Static | C | XGB | -0.1436 | 0.0009 | 0.2782 | 0.9380 | 1 | Gagal tolak H0 |
| Static | C | HV | -0.0553 | 0.0002 | 0.2046 | 0.7876 | 1 | Gagal tolak H0 |
| Static | C | SV | 0.0746 | -0.0014 | 0.2046 | 0.4623 | 1 | Gagal tolak H0 |
| Static | C | STK | 0.0000 | 0.0000 | 0.0000 | 1.0000 | 1 | Gagal tolak H0 |
| Adaptive | A | LR | 0.0412 | -0.0004 | 0.1667 | 0.4103 | 1 | Gagal tolak H0 |
| Adaptive | A | RF | 0.0978 | 0.0002 | 0.1492 | 0.2201 | 1 | Gagal tolak H0 |
| Adaptive | A | SVM | 0.1027 | 0.0004 | 0.1027 | 0.4376 | 1 | Gagal tolak H0 |
| Adaptive | A | XGB | 0.0680 | 0.0002 | 0.1507 | 0.3739 | 1 | Gagal tolak H0 |
| Adaptive | A | HV | 0.1051 | 0.0008 | 0.1809 | 0.2277 | 1 | Gagal tolak H0 |
| Adaptive | A | SV | 0.1004 | 0.0010 | 0.1666 | 0.2338 | 1 | Gagal tolak H0 |
| Adaptive | A | STK | 0.1458 | -0.0006 | 0.1458 | 0.1807 | 1 | Gagal tolak H0 |
| Adaptive | B | LR | 0.0159 | 0.0002 | 0.1989 | 0.5451 | 1 | Gagal tolak H0 |
| Adaptive | B | RF | 0.2500 | -0.0004 | 0.1851 | 0.0307 | 1 | Gagal tolak H0 |
| Adaptive | B | SVM | 0.1452 | -0.0028 | 0.1452 | 0.3859 | 1 | Gagal tolak H0 |
| Adaptive | B | XGB | 0.0493 | -0.0002 | 0.2058 | 0.4574 | 1 | Gagal tolak H0 |
| Adaptive | B | HV | 0.1023 | -0.0011 | 0.1734 | 0.2777 | 1 | Gagal tolak H0 |
| Adaptive | B | SV | 0.1023 | 0.0018 | 0.1734 | 0.2835 | 1 | Gagal tolak H0 |
| Adaptive | B | STK | -0.0957 | 0.0014 | 0.1452 | 1.0000 | 1 | Gagal tolak H0 |
| Adaptive | C | LR | 0.0092 | 0.0022 | 0.2699 | 0.5948 | 1 | Gagal tolak H0 |
| Adaptive | C | RF | 0.2046 | -0.0009 | 0.2046 | 0.1681 | 1 | Gagal tolak H0 |
| Adaptive | C | SVM | 0.0411 | 0.0005 | 0.2559 | 0.6509 | 1 | Gagal tolak H0 |
| Adaptive | C | XGB | 0.0884 | 0.0019 | 0.2037 | 0.4171 | 1 | Gagal tolak H0 |
| Adaptive | C | HV | 0.0884 | 0.0002 | 0.2037 | 0.4122 | 1 | Gagal tolak H0 |
| Adaptive | C | SV | 0.0746 | -0.0005 | 0.2046 | 0.4585 | 1 | Gagal tolak H0 |
| Adaptive | C | STK | 0.0000 | 0.0000 | 0.0000 | 1.0000 | 1 | Gagal tolak H0 |

Uji permutasi MCC (B = 9.999)

``` r
simpan_tabel(uji_mcc, "9a_uji_permutasi_MCC")
cat("H0 ditolak sebelum koreksi:", sum(uji_mcc$p < alpha), "| setelah Holm:", sum(uji_mcc$p_Holm < alpha), "dari", nrow(uji_mcc), "\n")
```

    ## H0 ditolak sebelum koreksi: 1 | setelah Holm: 0 dari 42

**Grafik nilai p uji permutasi MCC.**

``` r
data_p <- uji_mcc
data_p$Model <- factor(data_p$Model, levels = rev(semua_model))
data_p$Pendekatan <- factor(data_p$Pendekatan, levels = c("Static", "Adaptive"))
data_p$Skenario <- paste("Skenario", data_p$Skenario)
g_p <- ggplot(data_p, aes(p, Model, colour = Pendekatan, shape = Pendekatan)) +
  geom_vline(xintercept = alpha, linetype = "dashed") +
  geom_point(size = 2.8) +
  facet_wrap(~ Skenario, nrow = 1) +
  scale_x_continuous(limits = c(0, 1), breaks = c(0.05, 0.5, 1)) +
  scale_colour_manual(values = warna_pendekatan) + scale_shape_manual(values = c(Static = 16, Adaptive = 17)) +
  labs(x = "Nilai p uji permutasi MCC (sebelum koreksi Holm)", y = NULL, colour = NULL, shape = NULL) + tema
g_p
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/grafik-p-permutasi-1.png)<!-- -->

``` r
simpan_gambar(g_p, "IV_p_permutasi_mcc", tinggi = 3.8)
```

------------------------------------------------------------------------

# Langkah 10. Pengaruh awal periode data latih: uji antarskenario (subbab 4.8)

- Dibandingkan pada periode uji bersama (= periode uji C, 47 hari).
- H0: kinerja model sama antara dua skenario. H1: berbeda.

``` r
kelas_bersama  <- function(s, m) kelas("Static", s, m)[match(uji_bersama, baris_uji[[s]])]
aktual_bersama <- Y[uji_bersama]

set.seed(42)
uji_skenario <- data.frame()
for (m in semua_model) for (pasangan in list(c("A", "B"), c("A", "C"), c("B", "C"))) {
  uji_skenario <- rbind(uji_skenario, data.frame(Model = m, Pasangan = paste(pasangan, collapse = "-"),
                        uji_permutasi_berpasangan(aktual_bersama, kelas_bersama(pasangan[1], m), kelas_bersama(pasangan[2], m))))
}
uji_skenario <- tambah_holm(uji_skenario)
kable(uji_skenario, digits = 4, caption = "Uji permutasi berpasangan antarskenario (periode uji C)")
```

| Model | Pasangan |   MCC_A |   MCC_B |       D | Hari_berbeda |      p | p_Holm | Keputusan      |
|:------|:---------|--------:|--------:|--------:|-------------:|-------:|-------:|:---------------|
| LR    | A-B      | -0.0428 |  0.0115 | -0.0543 |            3 | 0.7498 | 1.0000 | Gagal tolak H0 |
| LR    | A-C      | -0.0428 | -0.0282 | -0.0146 |           12 | 1.0000 | 1.0000 | Gagal tolak H0 |
| LR    | B-C      |  0.0115 | -0.0282 |  0.0397 |           11 | 0.7071 | 1.0000 | Gagal tolak H0 |
| RF    | A-B      | -0.0553 |  0.1500 | -0.2053 |            3 | 0.2516 | 1.0000 | Gagal tolak H0 |
| RF    | A-C      | -0.0553 |  0.1376 | -0.1929 |            5 | 0.3701 | 1.0000 | Gagal tolak H0 |
| RF    | B-C      |  0.1500 |  0.1376 |  0.0124 |            6 | 0.8068 | 1.0000 | Gagal tolak H0 |
| SVM   | A-B      | -0.0377 |  0.0411 | -0.0789 |            1 | 1.0000 | 1.0000 | Gagal tolak H0 |
| SVM   | A-C      | -0.0377 |  0.0000 | -0.0377 |            3 | 1.0000 | 1.0000 | Gagal tolak H0 |
| SVM   | B-C      |  0.0411 |  0.0000 |  0.0411 |            2 | 1.0000 | 1.0000 | Gagal tolak H0 |
| XGB   | A-B      | -0.1737 |  0.2074 | -0.3810 |            8 | 0.0759 | 1.0000 | Gagal tolak H0 |
| XGB   | A-C      | -0.1737 | -0.1436 | -0.0301 |            3 | 1.0000 | 1.0000 | Gagal tolak H0 |
| XGB   | B-C      |  0.2074 | -0.1436 |  0.3510 |            7 | 0.0448 | 0.9408 | Gagal tolak H0 |
| HV    | A-B      | -0.0959 |  0.2074 | -0.3032 |            6 | 0.0614 | 1.0000 | Gagal tolak H0 |
| HV    | A-C      | -0.0959 | -0.0553 | -0.0406 |            6 | 1.0000 | 1.0000 | Gagal tolak H0 |
| HV    | B-C      |  0.2074 | -0.0553 |  0.2626 |            8 | 0.1786 | 1.0000 | Gagal tolak H0 |
| SV    | A-B      | -0.0553 |  0.1691 | -0.2244 |            9 | 0.1974 | 1.0000 | Gagal tolak H0 |
| SV    | A-C      | -0.0553 |  0.0746 | -0.1299 |           10 | 0.6512 | 1.0000 | Gagal tolak H0 |
| SV    | B-C      |  0.1691 |  0.0746 |  0.0945 |            7 | 0.4681 | 1.0000 | Gagal tolak H0 |
| STK   | A-B      |  0.0000 |  0.0000 |  0.0000 |            0 | 1.0000 | 1.0000 | Gagal tolak H0 |
| STK   | A-C      |  0.0000 |  0.0000 |  0.0000 |            0 | 1.0000 | 1.0000 | Gagal tolak H0 |
| STK   | B-C      |  0.0000 |  0.0000 |  0.0000 |            0 | 1.0000 | 1.0000 | Gagal tolak H0 |

Uji permutasi berpasangan antarskenario (periode uji C)

``` r
simpan_tabel(uji_skenario, "9c_uji_antarskenario")
cat("H0 ditolak sebelum koreksi:", sum(uji_skenario$p < alpha), "| setelah Holm:", sum(uji_skenario$p_Holm < alpha), "dari", nrow(uji_skenario), "\n")
```

    ## H0 ditolak sebelum koreksi: 1 | setelah Holm: 0 dari 21

------------------------------------------------------------------------

# Langkah 11. Perbandingan pendekatan static dan adaptive (subbab 4.9)

## 11a. Uji permutasi berpasangan: adaptive vs static

- H0: kinerja pendekatan adaptive dan static sama. H1: berbeda.

``` r
set.seed(42)
uji_adaptive <- data.frame()
for (s in skenario) for (m in semua_model) {
  uji_adaptive <- rbind(uji_adaptive, data.frame(Skenario = s, Model = m,
                        uji_permutasi_berpasangan(y_uji[[s]], kelas("Adaptive", s, m), kelas("Static", s, m))))
}
names(uji_adaptive)[names(uji_adaptive) == "MCC_A"] <- "MCC_adaptive"
names(uji_adaptive)[names(uji_adaptive) == "MCC_B"] <- "MCC_static"
uji_adaptive <- tambah_holm(uji_adaptive)
kable(uji_adaptive, digits = 4, caption = "Uji permutasi berpasangan adaptive vs static")
```

| Skenario | Model | MCC_adaptive | MCC_static | D | Hari_berbeda | p | p_Holm | Keputusan |
|:---|:---|---:|---:|---:|---:|---:|---:|:---|
| A | LR | 0.0412 | -0.0124 | 0.0536 | 4 | 0.2546 | 1 | Gagal tolak H0 |
| A | RF | 0.0978 | 0.0120 | 0.0858 | 9 | 0.2552 | 1 | Gagal tolak H0 |
| A | SVM | 0.1027 | 0.0238 | 0.0789 | 3 | 0.5064 | 1 | Gagal tolak H0 |
| A | XGB | 0.0680 | -0.0683 | 0.1363 | 3 | 0.2461 | 1 | Gagal tolak H0 |
| A | HV | 0.1051 | -0.0465 | 0.1516 | 4 | 0.1284 | 1 | Gagal tolak H0 |
| A | SV | 0.1004 | -0.0320 | 0.1324 | 4 | 0.1209 | 1 | Gagal tolak H0 |
| A | STK | 0.1458 | 0.0000 | 0.1458 | 2 | 0.5019 | 1 | Gagal tolak H0 |
| B | LR | 0.0159 | 0.0520 | -0.0361 | 3 | 0.7431 | 1 | Gagal tolak H0 |
| B | RF | 0.2500 | 0.1488 | 0.1012 | 3 | 0.2545 | 1 | Gagal tolak H0 |
| B | SVM | 0.1452 | 0.1140 | 0.0312 | 2 | 1.0000 | 1 | Gagal tolak H0 |
| B | XGB | 0.0493 | 0.1343 | -0.0850 | 4 | 0.6210 | 1 | Gagal tolak H0 |
| B | HV | 0.1023 | 0.1023 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | SV | 0.1023 | 0.1112 | -0.0090 | 2 | 1.0000 | 1 | Gagal tolak H0 |
| B | STK | -0.0957 | 0.0000 | -0.0957 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| C | LR | 0.0092 | -0.0282 | 0.0374 | 6 | 0.6819 | 1 | Gagal tolak H0 |
| C | RF | 0.2046 | 0.1376 | 0.0669 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| C | SVM | 0.0411 | 0.0000 | 0.0411 | 2 | 1.0000 | 1 | Gagal tolak H0 |
| C | XGB | 0.0884 | -0.1436 | 0.2320 | 3 | 0.2489 | 1 | Gagal tolak H0 |
| C | HV | 0.0884 | -0.0553 | 0.1436 | 2 | 0.5012 | 1 | Gagal tolak H0 |
| C | SV | 0.0746 | 0.0746 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | STK | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |

Uji permutasi berpasangan adaptive vs static

``` r
simpan_tabel(uji_adaptive, "9d_uji_adaptive_vs_static")
cat("H0 ditolak sebelum koreksi:", sum(uji_adaptive$p < alpha), "| setelah Holm:", sum(uji_adaptive$p_Holm < alpha), "dari", nrow(uji_adaptive), "\n")
```

    ## H0 ditolak sebelum koreksi: 0 | setelah Holm: 0 dari 21

## 11b. Akurasi bergulir static dan adaptive

Akurasi bergulir 20 hari (persamaan 24) untuk soft voting, static dan
adaptive.

``` r
data_grafik <- data.frame()
for (s in skenario) {
  for (pd in c("Static", "Adaptive")) {
    benar <- as.numeric(kelas(pd, s, "SV") == y_uji[[s]])
    data_grafik <- rbind(data_grafik, data.frame(Skenario = paste("Skenario", s), Pendekatan = pd,
                         Tanggal = data_model$tanggal[baris_uji[[s]]],
                         Akurasi = rollmeanr(benar, 20, fill = NA)))
  }
}
data_grafik$Pendekatan <- factor(data_grafik$Pendekatan, levels = c("Static", "Adaptive"))
g_bergulir <- ggplot(na.omit(data_grafik), aes(Tanggal, Akurasi, colour = Pendekatan, linetype = Pendekatan)) +
  geom_line(linewidth = 0.7) + geom_hline(yintercept = 0.5, linetype = "dotted") +
  facet_wrap(~ Skenario, ncol = 1) +
  scale_colour_manual(values = warna_pendekatan) + scale_linetype_manual(values = c(Static = "solid", Adaptive = "longdash")) +
  labs(x = "Tanggal", y = "Akurasi bergulir 20 hari (soft voting)", colour = NULL, linetype = NULL) + tema
g_bergulir
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/gabung-bergulir-1.png)<!-- -->

``` r
simpan_gambar(g_bergulir, "IV_4_akurasi_bergulir", tinggi = 5.5)

ringkas_bergulir <- aggregate(Akurasi ~ Skenario + Pendekatan, data = na.omit(data_grafik),
                              FUN = function(a) c(Minimum = min(a), Maksimum = max(a)))
ringkas_bergulir <- do.call(data.frame, ringkas_bergulir)
kable(ringkas_bergulir, digits = 3, caption = "Rentang akurasi bergulir 20 hari")
```

| Skenario   | Pendekatan | Akurasi.Minimum | Akurasi.Maksimum |
|:-----------|:-----------|----------------:|-----------------:|
| Skenario A | Static     |            0.40 |             0.70 |
| Skenario B | Static     |            0.50 |             0.75 |
| Skenario C | Static     |            0.55 |             0.65 |
| Skenario A | Adaptive   |            0.45 |             0.75 |
| Skenario B | Adaptive   |            0.55 |             0.75 |
| Skenario C | Adaptive   |            0.55 |             0.65 |

Rentang akurasi bergulir 20 hari

``` r
simpan_tabel(ringkas_bergulir, "8_akurasi_bergulir")
```

## 11c. Kinerja dan uji pada kelompok volatilitas

**Akurasi dan MCC per kelompok** (tertil vol20 periode uji), static dan
adaptive.

``` r
kinerja_kelompok <- data.frame()
for (pd in c("Static", "Adaptive")) for (s in skenario) for (m in semua_model) for (k in c("Rendah", "Sedang", "Tinggi")) {
  pilih <- kelompok_uji[[s]] == k
  pred  <- kelas(pd, s, m)[pilih]
  akt   <- y_uji[[s]][pilih]
  kinerja_kelompok <- rbind(kinerja_kelompok, data.frame(Pendekatan = pd, Skenario = s, Model = m, Kelompok = k,
                            n = sum(pilih), Persen_bullish = 100 * mean(akt),
                            Akurasi = mean(pred == akt), MCC = mcc(akt, pred)))
}
kable(kinerja_kelompok[kinerja_kelompok$Skenario == "A", ], digits = 4, row.names = FALSE,
      caption = "Kinerja per kelompok volatilitas (skenario A)")
```

| Pendekatan | Skenario | Model | Kelompok |   n | Persen_bullish | Akurasi |     MCC |
|:-----------|:---------|:------|:---------|----:|---------------:|--------:|--------:|
| Static     | A        | LR    | Rendah   |  42 |        50.0000 |  0.5000 |  0.0000 |
| Static     | A        | LR    | Sedang   |  41 |        58.5366 |  0.5854 |  0.0853 |
| Static     | A        | LR    | Tinggi   |  41 |        60.9756 |  0.5366 | -0.0619 |
| Static     | A        | RF    | Rendah   |  42 |        50.0000 |  0.5476 |  0.2236 |
| Static     | A        | RF    | Sedang   |  41 |        58.5366 |  0.5610 | -0.0464 |
| Static     | A        | RF    | Tinggi   |  41 |        60.9756 |  0.5610 | -0.0483 |
| Static     | A        | SVM   | Rendah   |  42 |        50.0000 |  0.5238 |  0.1562 |
| Static     | A        | SVM   | Sedang   |  41 |        58.5366 |  0.6098 |  0.1879 |
| Static     | A        | SVM   | Tinggi   |  41 |        60.9756 |  0.5610 | -0.1812 |
| Static     | A        | XGB   | Rendah   |  42 |        50.0000 |  0.5238 |  0.1562 |
| Static     | A        | XGB   | Sedang   |  41 |        58.5366 |  0.5610 | -0.1331 |
| Static     | A        | XGB   | Tinggi   |  41 |        60.9756 |  0.5610 | -0.1812 |
| Static     | A        | HV    | Rendah   |  42 |        50.0000 |  0.5238 |  0.1562 |
| Static     | A        | HV    | Sedang   |  41 |        58.5366 |  0.5854 |  0.0392 |
| Static     | A        | HV    | Tinggi   |  41 |        60.9756 |  0.5366 | -0.2248 |
| Static     | A        | SV    | Rendah   |  42 |        50.0000 |  0.5238 |  0.1562 |
| Static     | A        | SV    | Sedang   |  41 |        58.5366 |  0.5854 |  0.0392 |
| Static     | A        | SV    | Tinggi   |  41 |        60.9756 |  0.5366 | -0.1453 |
| Static     | A        | STK   | Rendah   |  42 |        50.0000 |  0.5000 |  0.0000 |
| Static     | A        | STK   | Sedang   |  41 |        58.5366 |  0.5854 |  0.0000 |
| Static     | A        | STK   | Tinggi   |  41 |        60.9756 |  0.6098 |  0.0000 |
| Adaptive   | A        | LR    | Rendah   |  42 |        50.0000 |  0.5476 |  0.1622 |
| Adaptive   | A        | LR    | Sedang   |  41 |        58.5366 |  0.6098 |  0.1517 |
| Adaptive   | A        | LR    | Tinggi   |  41 |        60.9756 |  0.5122 | -0.1051 |
| Adaptive   | A        | RF    | Rendah   |  42 |        50.0000 |  0.5714 |  0.2206 |
| Adaptive   | A        | RF    | Sedang   |  41 |        58.5366 |  0.5854 |  0.0570 |
| Adaptive   | A        | RF    | Tinggi   |  41 |        60.9756 |  0.5854 |  0.0075 |
| Adaptive   | A        | SVM   | Rendah   |  42 |        50.0000 |  0.5238 |  0.1562 |
| Adaptive   | A        | SVM   | Sedang   |  41 |        58.5366 |  0.5854 |  0.0000 |
| Adaptive   | A        | SVM   | Tinggi   |  41 |        60.9756 |  0.6098 |  0.0000 |
| Adaptive   | A        | XGB   | Rendah   |  42 |        50.0000 |  0.5476 |  0.2236 |
| Adaptive   | A        | XGB   | Sedang   |  41 |        58.5366 |  0.5854 |  0.0000 |
| Adaptive   | A        | XGB   | Tinggi   |  41 |        60.9756 |  0.5854 | -0.0328 |
| Adaptive   | A        | HV    | Rendah   |  42 |        50.0000 |  0.5476 |  0.2236 |
| Adaptive   | A        | HV    | Sedang   |  41 |        58.5366 |  0.6098 |  0.1879 |
| Adaptive   | A        | HV    | Tinggi   |  41 |        60.9756 |  0.5854 | -0.0328 |
| Adaptive   | A        | SV    | Rendah   |  42 |        50.0000 |  0.5476 |  0.2236 |
| Adaptive   | A        | SV    | Sedang   |  41 |        58.5366 |  0.6098 |  0.1879 |
| Adaptive   | A        | SV    | Tinggi   |  41 |        60.9756 |  0.5854 |  0.0075 |
| Adaptive   | A        | STK   | Rendah   |  42 |        50.0000 |  0.5238 |  0.1562 |
| Adaptive   | A        | STK   | Sedang   |  41 |        58.5366 |  0.5854 |  0.0000 |
| Adaptive   | A        | STK   | Tinggi   |  41 |        60.9756 |  0.6341 |  0.1976 |

Kinerja per kelompok volatilitas (skenario A)

``` r
simpan_tabel(kinerja_kelompok, "9e_kinerja_per_kelompok")

data_kel <- kinerja_kelompok[kinerja_kelompok$Model %in% c("LR", "XGB", "SV", "STK"), ]
data_kel$Pendekatan <- factor(data_kel$Pendekatan, levels = c("Static", "Adaptive"))
data_kel$Kelompok <- factor(data_kel$Kelompok, levels = c("Rendah", "Sedang", "Tinggi"))
data_kel$Model <- factor(data_kel$Model, levels = c("LR", "XGB", "SV", "STK"))
data_kel$Skenario <- paste("Skenario", data_kel$Skenario)
g_kel <- ggplot(data_kel, aes(Kelompok, Akurasi, fill = Pendekatan)) +
  geom_col(position = position_dodge(width = 0.8), width = 0.75, colour = "black", linewidth = 0.2) +
  geom_hline(yintercept = 0.5, linetype = "dotted") +
  facet_grid(Model ~ Skenario) +
  scale_fill_manual(values = c(Static = "#0B3C8C", Adaptive = "#F0B37E")) +
  labs(x = "Kelompok volatilitas", y = "Akurasi", fill = NULL) + tema
g_kel
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/kelompok-kinerja-1.png)<!-- -->

``` r
simpan_gambar(g_kel, "IV_5_akurasi_kelompok_volatilitas", tinggi = 6)
```

**Uji homogenitas khi-kuadrat** (persamaan 50).

- H0: peluang prediksi benar sama pada kelompok rendah, sedang, tinggi.
  H1: berbeda pada sekurang-kurangnya satu kelompok.

``` r
uji_kelompok <- data.frame()
for (pd in c("Static", "Adaptive")) for (s in skenario) for (m in semua_model) {
  benar <- factor(kelas(pd, s, m) == y_uji[[s]], levels = c(TRUE, FALSE))
  tab   <- table(kelompok_uji[[s]], benar)
  u     <- suppressWarnings(chisq.test(tab))
  akurasi <- tab[, "TRUE"] / rowSums(tab)
  uji_kelompok <- rbind(uji_kelompok, data.frame(Pendekatan = pd, Skenario = s, Model = m,
                        Akurasi_rendah = akurasi["Rendah"], Akurasi_sedang = akurasi["Sedang"],
                        Akurasi_tinggi = akurasi["Tinggi"], Khi_kuadrat = unname(u$statistic),
                        E_minimum = min(u$expected), p = u$p.value))
}
uji_kelompok <- tambah_holm(uji_kelompok)
kable(uji_kelompok, digits = 4, caption = "Uji homogenitas khi-kuadrat antarkelompok volatilitas")
```

| Pendekatan | Skenario | Model | Akurasi_rendah | Akurasi_sedang | Akurasi_tinggi | Khi_kuadrat | E_minimum | p | p_Holm | Keputusan |
|:---|:---|:---|---:|---:|---:|---:|---:|---:|---:|:---|
| Static | A | LR | 0.5000 | 0.5854 | 0.5366 | 0.6122 | 18.8468 | 0.7363 | 1 | Gagal tolak H0 |
| Static | A | RF | 0.5476 | 0.5610 | 0.5610 | 0.0201 | 18.1855 | 0.9900 | 1 | Gagal tolak H0 |
| Static | A | SVM | 0.5238 | 0.6098 | 0.5610 | 0.6265 | 17.8548 | 0.7311 | 1 | Gagal tolak H0 |
| Static | A | XGB | 0.5238 | 0.5610 | 0.5610 | 0.1549 | 18.5161 | 0.9255 | 1 | Gagal tolak H0 |
| Static | A | HV | 0.5238 | 0.5854 | 0.5366 | 0.3519 | 18.5161 | 0.8387 | 1 | Gagal tolak H0 |
| Static | A | SV | 0.5238 | 0.5854 | 0.5366 | 0.3519 | 18.5161 | 0.8387 | 1 | Gagal tolak H0 |
| Static | A | STK | 0.5000 | 0.5854 | 0.6098 | 1.1249 | 17.8548 | 0.5698 | 1 | Gagal tolak H0 |
| Static | B | LR | 0.5600 | 0.6667 | 0.4583 | 2.1159 | 10.5205 | 0.3472 | 1 | Gagal tolak H0 |
| Static | B | RF | 0.6000 | 0.7500 | 0.5000 | 3.2155 | 9.2055 | 0.2003 | 1 | Gagal tolak H0 |
| Static | B | SVM | 0.5600 | 0.6667 | 0.6250 | 0.6003 | 9.2055 | 0.7407 | 1 | Gagal tolak H0 |
| Static | B | XGB | 0.5600 | 0.7500 | 0.5417 | 2.7150 | 9.2055 | 0.2573 | 1 | Gagal tolak H0 |
| Static | B | HV | 0.5600 | 0.7500 | 0.5000 | 3.4223 | 9.5342 | 0.1807 | 1 | Gagal tolak H0 |
| Static | B | SV | 0.5600 | 0.7083 | 0.5417 | 1.6822 | 9.5342 | 0.4312 | 1 | Gagal tolak H0 |
| Static | B | STK | 0.5200 | 0.6250 | 0.6667 | 1.1740 | 9.5342 | 0.5560 | 1 | Gagal tolak H0 |
| Static | C | LR | 0.5625 | 0.5333 | 0.3125 | 2.3849 | 7.0213 | 0.3035 | 1 | Gagal tolak H0 |
| Static | C | RF | 0.5625 | 0.6000 | 0.6875 | 0.5560 | 5.7447 | 0.7573 | 1 | Gagal tolak H0 |
| Static | C | SVM | 0.5625 | 0.6000 | 0.6250 | 0.1314 | 6.0638 | 0.9364 | 1 | Gagal tolak H0 |
| Static | C | XGB | 0.5625 | 0.5333 | 0.5000 | 0.1257 | 7.0213 | 0.9391 | 1 | Gagal tolak H0 |
| Static | C | HV | 0.5625 | 0.5333 | 0.5625 | 0.0351 | 6.7021 | 0.9826 | 1 | Gagal tolak H0 |
| Static | C | SV | 0.5625 | 0.6667 | 0.5625 | 0.4601 | 6.0638 | 0.7945 | 1 | Gagal tolak H0 |
| Static | C | STK | 0.5625 | 0.6000 | 0.6250 | 0.1314 | 6.0638 | 0.9364 | 1 | Gagal tolak H0 |
| Adaptive | A | LR | 0.5476 | 0.6098 | 0.5122 | 0.8106 | 18.1855 | 0.6668 | 1 | Gagal tolak H0 |
| Adaptive | A | RF | 0.5714 | 0.5854 | 0.5854 | 0.0222 | 17.1935 | 0.9890 | 1 | Gagal tolak H0 |
| Adaptive | A | SVM | 0.5238 | 0.5854 | 0.6098 | 0.6671 | 17.5242 | 0.7164 | 1 | Gagal tolak H0 |
| Adaptive | A | XGB | 0.5476 | 0.5854 | 0.5854 | 0.1617 | 17.5242 | 0.9223 | 1 | Gagal tolak H0 |
| Adaptive | A | HV | 0.5476 | 0.6098 | 0.5854 | 0.3346 | 17.1935 | 0.8460 | 1 | Gagal tolak H0 |
| Adaptive | A | SV | 0.5476 | 0.6098 | 0.5854 | 0.3346 | 17.1935 | 0.8460 | 1 | Gagal tolak H0 |
| Adaptive | A | STK | 0.5238 | 0.5854 | 0.6341 | 1.0429 | 17.1935 | 0.5937 | 1 | Gagal tolak H0 |
| Adaptive | B | LR | 0.5600 | 0.6250 | 0.4583 | 1.3680 | 10.8493 | 0.5046 | 1 | Gagal tolak H0 |
| Adaptive | B | RF | 0.6800 | 0.7917 | 0.5000 | 4.6186 | 8.2192 | 0.0993 | 1 | Gagal tolak H0 |
| Adaptive | B | SVM | 0.5600 | 0.6250 | 0.6667 | 0.6003 | 9.2055 | 0.7407 | 1 | Gagal tolak H0 |
| Adaptive | B | XGB | 0.6000 | 0.7083 | 0.4583 | 3.1171 | 9.8630 | 0.2104 | 1 | Gagal tolak H0 |
| Adaptive | B | HV | 0.5600 | 0.7500 | 0.5000 | 3.4223 | 9.5342 | 0.1807 | 1 | Gagal tolak H0 |
| Adaptive | B | SV | 0.5600 | 0.7083 | 0.5417 | 1.6822 | 9.5342 | 0.4312 | 1 | Gagal tolak H0 |
| Adaptive | B | STK | 0.5200 | 0.6250 | 0.6250 | 0.7487 | 9.8630 | 0.6877 | 1 | Gagal tolak H0 |
| Adaptive | C | LR | 0.6875 | 0.5333 | 0.3125 | 4.5474 | 7.3404 | 0.1029 | 1 | Gagal tolak H0 |
| Adaptive | C | RF | 0.6250 | 0.6000 | 0.6875 | 0.2753 | 5.4255 | 0.8714 | 1 | Gagal tolak H0 |
| Adaptive | C | SVM | 0.5625 | 0.6000 | 0.6250 | 0.1314 | 6.0638 | 0.9364 | 1 | Gagal tolak H0 |
| Adaptive | C | XGB | 0.6875 | 0.5333 | 0.5625 | 0.8754 | 6.0638 | 0.6455 | 1 | Gagal tolak H0 |
| Adaptive | C | HV | 0.6875 | 0.5333 | 0.5625 | 0.8754 | 6.0638 | 0.6455 | 1 | Gagal tolak H0 |
| Adaptive | C | SV | 0.5625 | 0.6667 | 0.5625 | 0.4601 | 6.0638 | 0.7945 | 1 | Gagal tolak H0 |
| Adaptive | C | STK | 0.5625 | 0.6000 | 0.6250 | 0.1314 | 6.0638 | 0.9364 | 1 | Gagal tolak H0 |

Uji homogenitas khi-kuadrat antarkelompok volatilitas

``` r
simpan_tabel(uji_kelompok, "9e_uji_khi_kuadrat_kelompok")
cat("H0 ditolak sebelum koreksi:", sum(uji_kelompok$p < alpha), "| setelah Holm:", sum(uji_kelompok$p_Holm < alpha), "dari", nrow(uji_kelompok), "\n")
```

    ## H0 ditolak sebelum koreksi: 0 | setelah Holm: 0 dari 42

**Adaptive vs static di setiap kelompok volatilitas** (uji permutasi
berpasangan pada hari-hari kelompok tersebut).

``` r
set.seed(42)
uji_adaptive_kelompok <- data.frame()
for (s in skenario) for (m in semua_model) for (k in c("Rendah", "Sedang", "Tinggi")) {
  pilih <- kelompok_uji[[s]] == k
  uji_adaptive_kelompok <- rbind(uji_adaptive_kelompok, data.frame(Skenario = s, Model = m, Kelompok = k, n = sum(pilih),
    uji_permutasi_berpasangan(y_uji[[s]][pilih], kelas("Adaptive", s, m)[pilih], kelas("Static", s, m)[pilih])))
}
names(uji_adaptive_kelompok)[names(uji_adaptive_kelompok) == "MCC_A"] <- "MCC_adaptive"
names(uji_adaptive_kelompok)[names(uji_adaptive_kelompok) == "MCC_B"] <- "MCC_static"
uji_adaptive_kelompok <- tambah_holm(uji_adaptive_kelompok)
kable(uji_adaptive_kelompok, digits = 4, caption = "Adaptive vs static per kelompok volatilitas")
```

| Skenario | Model | Kelompok | n | MCC_adaptive | MCC_static | D | Hari_berbeda | p | p_Holm | Keputusan |
|:---|:---|:---|---:|---:|---:|---:|---:|---:|---:|:---|
| A | LR | Rendah | 42 | 0.1622 | 0.0000 | 0.1622 | 2 | 0.4923 | 1 | Gagal tolak H0 |
| A | LR | Sedang | 41 | 0.1517 | 0.0853 | 0.0664 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | LR | Tinggi | 41 | -0.1051 | -0.0619 | -0.0432 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | RF | Rendah | 42 | 0.2206 | 0.2236 | -0.0030 | 3 | 1.0000 | 1 | Gagal tolak H0 |
| A | RF | Sedang | 41 | 0.0570 | -0.0464 | 0.1033 | 3 | 0.7464 | 1 | Gagal tolak H0 |
| A | RF | Tinggi | 41 | 0.0075 | -0.0483 | 0.0558 | 3 | 1.0000 | 1 | Gagal tolak H0 |
| A | SVM | Rendah | 42 | 0.1562 | 0.1562 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| A | SVM | Sedang | 41 | 0.0000 | 0.1879 | -0.1879 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | SVM | Tinggi | 41 | 0.0000 | -0.1812 | 0.1812 | 2 | 0.5047 | 1 | Gagal tolak H0 |
| A | XGB | Rendah | 42 | 0.2236 | 0.1562 | 0.0674 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | XGB | Sedang | 41 | 0.0000 | -0.1331 | 0.1331 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | XGB | Tinggi | 41 | -0.0328 | -0.1812 | 0.1484 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | HV | Rendah | 42 | 0.2236 | 0.1562 | 0.0674 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | HV | Sedang | 41 | 0.1879 | 0.0392 | 0.1486 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | HV | Tinggi | 41 | -0.0328 | -0.2248 | 0.1920 | 2 | 0.4975 | 1 | Gagal tolak H0 |
| A | SV | Rendah | 42 | 0.2236 | 0.1562 | 0.0674 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | SV | Sedang | 41 | 0.1879 | 0.0392 | 0.1486 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | SV | Tinggi | 41 | 0.0075 | -0.1453 | 0.1528 | 2 | 0.4993 | 1 | Gagal tolak H0 |
| A | STK | Rendah | 42 | 0.1562 | 0.0000 | 0.1562 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| A | STK | Sedang | 41 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| A | STK | Tinggi | 41 | 0.1976 | 0.0000 | 0.1976 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| B | LR | Rendah | 25 | 0.1380 | 0.1380 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | LR | Sedang | 24 | 0.1826 | 0.2604 | -0.0778 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| B | LR | Tinggi | 24 | -0.1183 | -0.0591 | -0.0591 | 2 | 1.0000 | 1 | Gagal tolak H0 |
| B | RF | Rendah | 25 | 0.4543 | 0.2359 | 0.2184 | 2 | 0.4998 | 1 | Gagal tolak H0 |
| B | RF | Sedang | 24 | 0.5774 | 0.4880 | 0.0894 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| B | RF | Tinggi | 24 | -0.0598 | -0.0598 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | SVM | Rendah | 25 | 0.2125 | 0.2125 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | SVM | Sedang | 24 | 0.0000 | 0.2692 | -0.2692 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| B | SVM | Tinggi | 24 | 0.0000 | -0.1474 | 0.1474 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| B | XGB | Rendah | 25 | 0.3069 | 0.2125 | 0.0945 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| B | XGB | Sedang | 24 | 0.3892 | 0.4880 | -0.0987 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| B | XGB | Tinggi | 24 | -0.2593 | 0.0000 | -0.2593 | 2 | 0.4961 | 1 | Gagal tolak H0 |
| B | HV | Rendah | 25 | 0.2125 | 0.2125 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | HV | Sedang | 24 | 0.4880 | 0.4880 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | HV | Tinggi | 24 | -0.0598 | -0.0598 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | SV | Rendah | 25 | 0.2125 | 0.2125 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | SV | Sedang | 24 | 0.3464 | 0.3464 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | SV | Tinggi | 24 | 0.0000 | 0.0591 | -0.0591 | 2 | 1.0000 | 1 | Gagal tolak H0 |
| B | STK | Rendah | 25 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | STK | Sedang | 24 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| B | STK | Tinggi | 24 | -0.1474 | 0.0000 | -0.1474 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| C | LR | Rendah | 16 | 0.3637 | 0.1260 | 0.2377 | 4 | 0.6288 | 1 | Gagal tolak H0 |
| C | LR | Sedang | 15 | 0.1111 | 0.1111 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | LR | Tinggi | 16 | -0.3578 | -0.3133 | -0.0445 | 2 | 1.0000 | 1 | Gagal tolak H0 |
| C | RF | Rendah | 16 | 0.2928 | 0.0000 | 0.2928 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| C | RF | Sedang | 15 | 0.0801 | 0.0801 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | RF | Tinggi | 16 | 0.2894 | 0.2894 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | SVM | Rendah | 16 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | SVM | Sedang | 15 | 0.0801 | 0.0000 | 0.0801 | 2 | 1.0000 | 1 | Gagal tolak H0 |
| C | SVM | Tinggi | 16 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | XGB | Rendah | 16 | 0.4286 | 0.0000 | 0.4286 | 2 | 0.5036 | 1 | Gagal tolak H0 |
| C | XGB | Sedang | 15 | -0.0680 | -0.0680 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | XGB | Tinggi | 16 | -0.0413 | -0.2928 | 0.2514 | 1 | 1.0000 | 1 | Gagal tolak H0 |
| C | HV | Rendah | 16 | 0.4286 | 0.0000 | 0.4286 | 2 | 0.4967 | 1 | Gagal tolak H0 |
| C | HV | Sedang | 15 | -0.0680 | -0.0680 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | HV | Tinggi | 16 | -0.0413 | -0.0413 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | SV | Rendah | 16 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | SV | Sedang | 15 | 0.2722 | 0.2722 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | SV | Tinggi | 16 | -0.0413 | -0.0413 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | STK | Rendah | 16 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | STK | Sedang | 15 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |
| C | STK | Tinggi | 16 | 0.0000 | 0.0000 | 0.0000 | 0 | 1.0000 | 1 | Gagal tolak H0 |

Adaptive vs static per kelompok volatilitas

``` r
simpan_tabel(uji_adaptive_kelompok, "9e_uji_adaptive_per_kelompok")
cat("H0 ditolak sebelum koreksi:", sum(uji_adaptive_kelompok$p < alpha), "| setelah Holm:", sum(uji_adaptive_kelompok$p_Holm < alpha), "dari", nrow(uji_adaptive_kelompok), "\n")
```

    ## H0 ditolak sebelum koreksi: 0 | setelah Holm: 0 dari 63

------------------------------------------------------------------------

# Langkah 12. Variabel yang berhubungan dengan arah pergerakan harga (subbab 4.10)

## 12a. Uji Wald, uji rasio kemungkinan, dan odds ratio (persamaan 51–54)

- Regresi logistik **tanpa penalti** pada data latih, X distandardisasi.
- Uji Wald tiap koefisien (H0: β = 0), koreksi Holm atas 20 koefisien di
  setiap skenario.
- Uji rasio kemungkinan model keseluruhan (H0: semua β = 0) dan
  pseudo-R² McFadden.

``` r
wald_koef  <- data.frame()
wald_model <- data.frame()
for (s in skenario) {
  model_penuh <- model_lr_static[[s]]                          # model yang sama dengan LR static
  model_nol   <- glm(Y ~ 1, data = data_latih[[s]], family = binomial)

  k <- summary(model_penuh)$coefficients[-1, ]                # buang intersep
  wald_koef <- rbind(wald_koef, data.frame(
    Skenario = s, Variabel = rownames(k), Koefisien = k[, 1], SE = k[, 2], z = k[, 3], p = k[, 4],
    p_Holm = p.adjust(k[, 4], "holm"), Odds_ratio = exp(k[, 1]),
    OR_bawah = exp(k[, 1] - 1.96 * k[, 2]), OR_atas = exp(k[, 1] + 1.96 * k[, 2])))

  G <- model_nol$deviance - model_penuh$deviance               # statistik rasio kemungkinan
  wald_model <- rbind(wald_model, data.frame(
    Skenario = s, n = nrow(data_latih[[s]]), logLik_nol = as.numeric(logLik(model_nol)),
    logLik_penuh = as.numeric(logLik(model_penuh)), G = G, df = 20,
    p = pchisq(G, 20, lower.tail = FALSE),
    Pseudo_R2 = 1 - model_penuh$deviance / model_nol$deviance, AIC = AIC(model_penuh)))
}
wald_koef$Keputusan  <- keputusan(wald_koef$p_Holm)
wald_model$Keputusan <- keputusan(wald_model$p)
rownames(wald_koef) <- NULL
kable(wald_model, digits = 4, row.names = FALSE, caption = "Uji rasio kemungkinan dan pseudo-R² McFadden")
```

| Skenario | n | logLik_nol | logLik_penuh | G | df | p | Pseudo_R2 | AIC | Keputusan |
|:---|---:|---:|---:|---:|---:|---:|---:|---:|:---|
| A | 1087 | -750.2791 | -732.0599 | 36.4384 | 20 | 0.0137 | 0.0243 | 1506.1198 | Tolak H0 |
| B | 649 | -445.0324 | -437.4864 | 15.0920 | 20 | 0.7711 | 0.0170 | 916.9728 | Gagal tolak H0 |
| C | 416 | -284.0072 | -275.0522 | 17.9100 | 20 | 0.5933 | 0.0315 | 592.1044 | Gagal tolak H0 |

Uji rasio kemungkinan dan pseudo-R² McFadden

``` r
kable(wald_koef,  digits = 4, caption = "Koefisien, uji Wald, dan odds ratio")
```

| Skenario | Variabel | Koefisien | SE | z | p | p_Holm | Odds_ratio | OR_bawah | OR_atas | Keputusan |
|:---|:---|---:|---:|---:|---:|---:|---:|---:|---:|:---|
| A | logret | -0.0313 | 0.0971 | -0.3220 | 0.7474 | 1.0000 | 0.9692 | 0.8013 | 1.1723 | Gagal tolak H0 |
| A | mom2 | -0.0425 | 0.1076 | -0.3947 | 0.6931 | 1.0000 | 0.9584 | 0.7762 | 1.1834 | Gagal tolak H0 |
| A | mom5 | 0.2520 | 0.1085 | 2.3222 | 0.0202 | 0.3438 | 1.2867 | 1.0401 | 1.5917 | Gagal tolak H0 |
| A | mom10 | -0.1430 | 0.1098 | -1.3021 | 0.1929 | 1.0000 | 0.8668 | 0.6990 | 1.0749 | Gagal tolak H0 |
| A | mom20 | -0.3626 | 0.1342 | -2.7016 | 0.0069 | 0.1380 | 0.6959 | 0.5349 | 0.9053 | Gagal tolak H0 |
| A | macd | 0.1704 | 0.1211 | 1.4076 | 0.1592 | 1.0000 | 1.1858 | 0.9353 | 1.5033 | Gagal tolak H0 |
| A | vol20 | 0.0426 | 0.1635 | 0.2605 | 0.7945 | 1.0000 | 1.0435 | 0.7574 | 1.4378 | Gagal tolak H0 |
| A | volratio | 0.1308 | 0.0677 | 1.9328 | 0.0533 | 0.7989 | 1.1398 | 0.9982 | 1.3015 | Gagal tolak H0 |
| A | atr14rel | -0.1254 | 0.1718 | -0.7295 | 0.4657 | 1.0000 | 0.8822 | 0.6299 | 1.2355 | Gagal tolak H0 |
| A | losh | 0.0586 | 0.0636 | 0.9215 | 0.3568 | 1.0000 | 1.0604 | 0.9361 | 1.2012 | Gagal tolak H0 |
| A | relvol | 0.0688 | 0.0714 | 0.9642 | 0.3349 | 1.0000 | 1.0713 | 0.9314 | 1.2322 | Gagal tolak H0 |
| A | dlogvol | -0.0149 | 0.0694 | -0.2142 | 0.8304 | 1.0000 | 0.9852 | 0.8600 | 1.1288 | Gagal tolak H0 |
| A | eur_ret | 0.1153 | 0.0820 | 1.4062 | 0.1597 | 1.0000 | 1.1222 | 0.9556 | 1.3179 | Gagal tolak H0 |
| A | eur_mom5 | -0.1298 | 0.0796 | -1.6299 | 0.1031 | 1.0000 | 0.8783 | 0.7514 | 1.0266 | Gagal tolak H0 |
| A | jpy_ret | 0.1872 | 0.0763 | 2.4552 | 0.0141 | 0.2534 | 1.2059 | 1.0385 | 1.4003 | Gagal tolak H0 |
| A | jpy_mom20 | -0.1221 | 0.0805 | -1.5171 | 0.1292 | 1.0000 | 0.8851 | 0.7559 | 1.0363 | Gagal tolak H0 |
| A | ry10 | 0.1041 | 0.0655 | 1.5887 | 0.1121 | 1.0000 | 1.1097 | 0.9760 | 1.2618 | Gagal tolak H0 |
| A | ry10_d1 | 0.1585 | 0.0736 | 2.1544 | 0.0312 | 0.4994 | 1.1718 | 1.0144 | 1.3536 | Gagal tolak H0 |
| A | ry10_d5 | -0.0315 | 0.0773 | -0.4077 | 0.6835 | 1.0000 | 0.9690 | 0.8327 | 1.1275 | Gagal tolak H0 |
| A | ry_slope | 0.2004 | 0.0807 | 2.4832 | 0.0130 | 0.2474 | 1.2219 | 1.0431 | 1.4314 | Gagal tolak H0 |
| B | logret | -0.0518 | 0.1235 | -0.4192 | 0.6751 | 1.0000 | 0.9495 | 0.7454 | 1.2096 | Gagal tolak H0 |
| B | mom2 | 0.0732 | 0.1348 | 0.5428 | 0.5873 | 1.0000 | 1.0759 | 0.8261 | 1.4012 | Gagal tolak H0 |
| B | mom5 | 0.1043 | 0.1362 | 0.7661 | 0.4436 | 1.0000 | 1.1100 | 0.8499 | 1.4495 | Gagal tolak H0 |
| B | mom10 | -0.0410 | 0.1424 | -0.2880 | 0.7734 | 1.0000 | 0.9598 | 0.7260 | 1.2689 | Gagal tolak H0 |
| B | mom20 | -0.4010 | 0.1895 | -2.1157 | 0.0344 | 0.6874 | 0.6697 | 0.4619 | 0.9709 | Gagal tolak H0 |
| B | macd | 0.1724 | 0.1801 | 0.9576 | 0.3382 | 1.0000 | 1.1882 | 0.8349 | 1.6910 | Gagal tolak H0 |
| B | vol20 | -0.0407 | 0.2071 | -0.1967 | 0.8441 | 1.0000 | 0.9601 | 0.6397 | 1.4408 | Gagal tolak H0 |
| B | volratio | 0.1657 | 0.0908 | 1.8246 | 0.0681 | 1.0000 | 1.1803 | 0.9878 | 1.4103 | Gagal tolak H0 |
| B | atr14rel | -0.1126 | 0.2220 | -0.5075 | 0.6118 | 1.0000 | 0.8935 | 0.5783 | 1.3805 | Gagal tolak H0 |
| B | losh | 0.0475 | 0.0838 | 0.5666 | 0.5710 | 1.0000 | 1.0486 | 0.8898 | 1.2359 | Gagal tolak H0 |
| B | relvol | 0.0506 | 0.0930 | 0.5447 | 0.5860 | 1.0000 | 1.0519 | 0.8767 | 1.2622 | Gagal tolak H0 |
| B | dlogvol | -0.0217 | 0.0898 | -0.2417 | 0.8090 | 1.0000 | 0.9785 | 0.8207 | 1.1668 | Gagal tolak H0 |
| B | eur_ret | -0.0188 | 0.1127 | -0.1668 | 0.8675 | 1.0000 | 0.9814 | 0.7869 | 1.2239 | Gagal tolak H0 |
| B | eur_mom5 | -0.0810 | 0.1027 | -0.7884 | 0.4305 | 1.0000 | 0.9222 | 0.7540 | 1.1279 | Gagal tolak H0 |
| B | jpy_ret | 0.1004 | 0.1021 | 0.9837 | 0.3253 | 1.0000 | 1.1056 | 0.9052 | 1.3505 | Gagal tolak H0 |
| B | jpy_mom20 | -0.0214 | 0.0945 | -0.2265 | 0.8208 | 1.0000 | 0.9788 | 0.8133 | 1.1780 | Gagal tolak H0 |
| B | ry10 | -0.0044 | 0.0911 | -0.0486 | 0.9613 | 1.0000 | 0.9956 | 0.8328 | 1.1901 | Gagal tolak H0 |
| B | ry10_d1 | -0.0358 | 0.0904 | -0.3966 | 0.6917 | 1.0000 | 0.9648 | 0.8082 | 1.1517 | Gagal tolak H0 |
| B | ry10_d5 | 0.0169 | 0.0961 | 0.1761 | 0.8602 | 1.0000 | 1.0171 | 0.8425 | 1.2278 | Gagal tolak H0 |
| B | ry_slope | 0.1308 | 0.1056 | 1.2381 | 0.2157 | 1.0000 | 1.1397 | 0.9266 | 1.4018 | Gagal tolak H0 |
| C | logret | -0.0257 | 0.1578 | -0.1629 | 0.8706 | 1.0000 | 0.9746 | 0.7153 | 1.3279 | Gagal tolak H0 |
| C | mom2 | 0.0207 | 0.1714 | 0.1211 | 0.9036 | 1.0000 | 1.0210 | 0.7297 | 1.4286 | Gagal tolak H0 |
| C | mom5 | 0.1845 | 0.1744 | 1.0576 | 0.2903 | 1.0000 | 1.2026 | 0.8544 | 1.6927 | Gagal tolak H0 |
| C | mom10 | -0.0047 | 0.1825 | -0.0256 | 0.9796 | 1.0000 | 0.9953 | 0.6961 | 1.4233 | Gagal tolak H0 |
| C | mom20 | -0.5215 | 0.2555 | -2.0408 | 0.0413 | 0.8253 | 0.5937 | 0.3598 | 0.9796 | Gagal tolak H0 |
| C | macd | 0.1085 | 0.2859 | 0.3795 | 0.7043 | 1.0000 | 1.1146 | 0.6364 | 1.9521 | Gagal tolak H0 |
| C | vol20 | 0.0297 | 0.2715 | 0.1093 | 0.9130 | 1.0000 | 1.0301 | 0.6050 | 1.7540 | Gagal tolak H0 |
| C | volratio | 0.1977 | 0.1177 | 1.6793 | 0.0931 | 1.0000 | 1.2186 | 0.9675 | 1.5349 | Gagal tolak H0 |
| C | atr14rel | -0.1391 | 0.2814 | -0.4942 | 0.6212 | 1.0000 | 0.8702 | 0.5012 | 1.5106 | Gagal tolak H0 |
| C | losh | 0.0968 | 0.1068 | 0.9063 | 0.3648 | 1.0000 | 1.1016 | 0.8936 | 1.3580 | Gagal tolak H0 |
| C | relvol | 0.1616 | 0.1350 | 1.1964 | 0.2315 | 1.0000 | 1.1754 | 0.9020 | 1.5315 | Gagal tolak H0 |
| C | dlogvol | -0.0441 | 0.1169 | -0.3770 | 0.7062 | 1.0000 | 0.9569 | 0.7610 | 1.2032 | Gagal tolak H0 |
| C | eur_ret | 0.0715 | 0.1494 | 0.4788 | 0.6321 | 1.0000 | 1.0742 | 0.8015 | 1.4396 | Gagal tolak H0 |
| C | eur_mom5 | -0.2372 | 0.1320 | -1.7970 | 0.0723 | 1.0000 | 0.7889 | 0.6090 | 1.0218 | Gagal tolak H0 |
| C | jpy_ret | 0.1061 | 0.1355 | 0.7835 | 0.4333 | 1.0000 | 1.1120 | 0.8527 | 1.4501 | Gagal tolak H0 |
| C | jpy_mom20 | -0.1902 | 0.1300 | -1.4632 | 0.1434 | 1.0000 | 0.8268 | 0.6409 | 1.0667 | Gagal tolak H0 |
| C | ry10 | -0.2048 | 0.2212 | -0.9258 | 0.3546 | 1.0000 | 0.8148 | 0.5281 | 1.2571 | Gagal tolak H0 |
| C | ry10_d1 | -0.0826 | 0.1138 | -0.7256 | 0.4681 | 1.0000 | 0.9207 | 0.7366 | 1.1509 | Gagal tolak H0 |
| C | ry10_d5 | 0.1728 | 0.1270 | 1.3608 | 0.1736 | 1.0000 | 1.1886 | 0.9267 | 1.5245 | Gagal tolak H0 |
| C | ry_slope | -0.1377 | 0.1901 | -0.7243 | 0.4689 | 1.0000 | 0.8714 | 0.6003 | 1.2648 | Gagal tolak H0 |

Koefisien, uji Wald, dan odds ratio

``` r
simpan_tabel(wald_model, "10a_uji_rasio_kemungkinan")
simpan_tabel(wald_koef, "10a_uji_wald_odds_ratio")
cat("Koefisien dengan p < 0,05 sebelum koreksi:\n")
```

    ## Koefisien dengan p < 0,05 sebelum koreksi:

``` r
print(wald_koef[wald_koef$p < alpha, c("Skenario", "Variabel", "Koefisien", "p", "p_Holm", "Odds_ratio")])
```

    ##    Skenario Variabel  Koefisien
    ## 3         A     mom5  0.2520486
    ## 5         A    mom20 -0.3625860
    ## 15        A  jpy_ret  0.1872214
    ## 18        A  ry10_d1  0.1585373
    ## 20        A ry_slope  0.2004424
    ## 25        B    mom20 -0.4009963
    ## 45        C    mom20 -0.5214529
    ##              p    p_Holm
    ## 3  0.020221211 0.3437606
    ## 5  0.006900567 0.1380113
    ## 15 0.014079259 0.2534267
    ## 18 0.031209592 0.4993535
    ## 20 0.013019967 0.2473794
    ## 25 0.034369102 0.6873820
    ## 45 0.041267385 0.8253477
    ##    Odds_ratio
    ## 3   1.2866586
    ## 5   0.6958745
    ## 15  1.2058942
    ## 18  1.1717956
    ## 20  1.2219432
    ## 25  0.6696525
    ## 45  0.5936574

**Grafik odds ratio dan selang kepercayaan 95% skenario A.**

``` r
data_or <- wald_koef[wald_koef$Skenario == "A", ]
data_or$Variabel <- reorder(data_or$Variabel, data_or$Odds_ratio)
data_or$Uji_Wald <- ifelse(data_or$p < alpha, "p < 0,05 (sebelum koreksi Holm)", "p > 0,05")
g_or <- ggplot(data_or, aes(Odds_ratio, Variabel, colour = Uji_Wald)) +
  geom_vline(xintercept = 1, linetype = "dashed") +
  geom_errorbar(aes(xmin = OR_bawah, xmax = OR_atas), width = 0.3, orientation = "y") +
  geom_point(size = 2.2) +
  scale_x_log10() +
  scale_colour_manual(values = c("p < 0,05 (sebelum koreksi Holm)" = "#D55E00", "p > 0,05" = "#0B3C8C")) +
  labs(x = "Odds ratio dan selang kepercayaan 95% (skala log)", y = NULL, colour = NULL) + tema
g_or
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/grafik-odds-ratio-1.png)<!-- -->

``` r
simpan_gambar(g_or, "IV_odds_ratio_A", tinggi = 5)
```

## 12b. Variable importance

**Importance permutasi** (persamaan 55) untuk ketujuh model static pada
data uji: nilai satu variabel X diacak, lalu penurunan akurasi dicatat.
Pengacakan diulang 20 kali dan hasilnya dirata-rata agar tidak
bergantung pada satu kali pengacakan.

``` r
# peluang ketujuh model static untuk suatu data uji skenario s
peluang_static_baru <- function(s, data) {
  p_lr  <- predict(model_lr_static[[s]], data, type = "response")
  p_rf  <- predict(model_rf_static[[s]], data)$predictions[, "1"]
  p_svm <- attr(predict(model_svm_static[[s]], data, probability = TRUE), "probabilities")[, "1"]
  p_xgb <- peluang_xgb(model_xgb_static[[s]], data)
  p_hv  <- ((p_lr > 0.5) + (p_rf > 0.5) + (p_svm > 0.5) + (p_xgb > 0.5)) / 4
  p_sv  <- (p_lr + p_rf + p_svm + p_xgb) / 4
  p_stk <- predict(meta_static[[s]], data.frame(LR = p_lr, RF = p_rf, SVM = p_svm, XGB = p_xgb), type = "response")
  cbind(LR = p_lr, RF = p_rf, SVM = p_svm, XGB = p_xgb, HV = p_hv, SV = p_sv, STK = p_stk)
}

set.seed(42)
ulang <- 20
imp_permutasi <- data.frame()
for (s in skenario) {
  uji <- data_uji[[s]]
  akurasi_asli <- colMeans((peluang_static_baru(s, uji) > 0.5) == y_uji[[s]])
  for (v in nama_x) {
    akurasi_acak <- matrix(NA, ulang, length(semua_model), dimnames = list(NULL, semua_model))
    for (u in 1:ulang) {
      uji_acak <- uji
      uji_acak[[v]] <- sample(uji_acak[[v]])
      akurasi_acak[u, ] <- colMeans((peluang_static_baru(s, uji_acak) > 0.5) == y_uji[[s]])
    }
    imp_permutasi <- rbind(imp_permutasi, data.frame(Skenario = s, Variabel = v,
                           t(akurasi_asli - colMeans(akurasi_acak))))
  }
}
rownames(imp_permutasi) <- NULL
kable(imp_permutasi[imp_permutasi$Skenario == "A", ], digits = 4, row.names = FALSE,
      caption = "Importance permutasi (penurunan akurasi), skenario A")
```

| Skenario | Variabel  |      LR |      RF |     SVM |     XGB |      HV |      SV |     STK |
|:---------|:----------|--------:|--------:|--------:|--------:|--------:|--------:|--------:|
| A        | logret    | -0.0036 | -0.0008 |  0.0113 | -0.0153 | -0.0052 |  0.0004 |  0.0036 |
| A        | mom2      | -0.0020 | -0.0238 |  0.0052 | -0.0238 | -0.0081 | -0.0004 | -0.0016 |
| A        | mom5      | -0.0210 | -0.0044 |  0.0065 | -0.0125 | -0.0089 | -0.0065 |  0.0008 |
| A        | mom10     | -0.0234 | -0.0044 |  0.0048 | -0.0133 | -0.0161 | -0.0165 |  0.0040 |
| A        | mom20     | -0.0121 | -0.0145 | -0.0069 | -0.0194 | -0.0274 | -0.0294 |  0.0036 |
| A        | macd      |  0.0032 | -0.0012 |  0.0004 |  0.0000 |  0.0073 |  0.0028 |  0.0133 |
| A        | vol20     | -0.0048 |  0.0012 |  0.0048 |  0.0000 |  0.0008 | -0.0004 |  0.0000 |
| A        | volratio  |  0.0012 |  0.0121 |  0.0230 |  0.0044 |  0.0004 |  0.0060 | -0.0024 |
| A        | atr14rel  | -0.0040 | -0.0024 |  0.0040 |  0.0000 | -0.0012 | -0.0004 |  0.0000 |
| A        | losh      | -0.0089 | -0.0028 |  0.0020 | -0.0060 | -0.0069 | -0.0190 | -0.0016 |
| A        | relvol    |  0.0028 |  0.0129 |  0.0000 |  0.0036 |  0.0036 | -0.0020 |  0.0004 |
| A        | dlogvol   | -0.0048 |  0.0242 |  0.0129 | -0.0004 |  0.0093 |  0.0077 |  0.0000 |
| A        | eur_ret   | -0.0069 |  0.0000 |  0.0020 |  0.0000 | -0.0004 | -0.0032 | -0.0012 |
| A        | eur_mom5  | -0.0198 | -0.0065 |  0.0105 | -0.0085 | -0.0141 | -0.0145 |  0.0000 |
| A        | jpy_ret   |  0.0032 |  0.0133 |  0.0222 |  0.0093 |  0.0077 |  0.0093 |  0.0020 |
| A        | jpy_mom20 |  0.0012 | -0.0016 |  0.0048 | -0.0036 | -0.0040 |  0.0016 | -0.0004 |
| A        | ry10      |  0.0073 |  0.0024 |  0.0113 |  0.0000 |  0.0028 |  0.0008 |  0.0000 |
| A        | ry10_d1   | -0.0093 |  0.0020 |  0.0097 | -0.0113 | -0.0121 | -0.0149 |  0.0000 |
| A        | ry10_d5   | -0.0048 |  0.0028 |  0.0020 | -0.0032 | -0.0004 |  0.0000 |  0.0000 |
| A        | ry_slope  | -0.0125 |  0.0016 |  0.0113 |  0.0008 |  0.0056 | -0.0012 |  0.0000 |

Importance permutasi (penurunan akurasi), skenario A

``` r
simpan_tabel(imp_permutasi, "10b_importance_permutasi")
```

**Importance Gini random forest** (persamaan 56) dan **importance gain
XGBoost** (persamaan 57), dinormalkan agar jumlahnya 1 sehingga
urutannya dapat dibandingkan.

``` r
imp_model <- data.frame()
for (s in skenario) {
  gini <- model_rf_static[[s]]$variable.importance
  gain_tabel <- xgb.importance(model = model_xgb_static[[s]])
  gain <- setNames(rep(0, 20), nama_x)
  gain[gain_tabel$Feature] <- gain_tabel$Gain
  imp_model <- rbind(imp_model, data.frame(Skenario = s, Variabel = nama_x,
                     Gini_RF = as.numeric(gini[nama_x] / sum(gini)), Gain_XGB = as.numeric(gain[nama_x])))
}
kable(imp_model[imp_model$Skenario == "A", ], digits = 4, row.names = FALSE, caption = "Importance Gini RF dan gain XGBoost, skenario A")
```

| Skenario | Variabel  | Gini_RF | Gain_XGB |
|:---------|:----------|--------:|---------:|
| A        | logret    |  0.0471 |   0.0387 |
| A        | mom2      |  0.0571 |   0.0482 |
| A        | mom5      |  0.0501 |   0.0356 |
| A        | mom10     |  0.0441 |   0.0509 |
| A        | mom20     |  0.0432 |   0.0410 |
| A        | macd      |  0.0479 |   0.0455 |
| A        | vol20     |  0.0393 |   0.0257 |
| A        | volratio  |  0.0455 |   0.0371 |
| A        | atr14rel  |  0.0391 |   0.0570 |
| A        | losh      |  0.0485 |   0.0505 |
| A        | relvol    |  0.0546 |   0.0643 |
| A        | dlogvol   |  0.0700 |   0.0797 |
| A        | eur_ret   |  0.0440 |   0.0328 |
| A        | eur_mom5  |  0.0583 |   0.0787 |
| A        | jpy_ret   |  0.0668 |   0.0824 |
| A        | jpy_mom20 |  0.0581 |   0.0977 |
| A        | ry10      |  0.0392 |   0.0378 |
| A        | ry10_d1   |  0.0514 |   0.0433 |
| A        | ry10_d5   |  0.0465 |   0.0294 |
| A        | ry_slope  |  0.0493 |   0.0236 |

Importance Gini RF dan gain XGBoost, skenario A

``` r
simpan_tabel(imp_model, "10b_importance_gini_gain")

# Peringkat variabel (1 = paling penting) pada skenario A
peringkat <- data.frame(Variabel = nama_x)
iA <- imp_permutasi[imp_permutasi$Skenario == "A", ]
mA <- imp_model[imp_model$Skenario == "A", ]
for (m in semua_model) peringkat[[paste0("Perm_", m)]] <- rank(-iA[[m]], ties.method = "min")
peringkat$Gini_RF  <- rank(-mA$Gini_RF, ties.method = "min")
peringkat$Gain_XGB <- rank(-mA$Gain_XGB, ties.method = "min")
peringkat$Rata_peringkat <- rowMeans(peringkat[, -1])
peringkat <- peringkat[order(peringkat$Rata_peringkat), ]
kable(peringkat, digits = 2, row.names = FALSE, caption = "Peringkat variable importance skenario A")
```

| Variabel | Perm_LR | Perm_RF | Perm_SVM | Perm_XGB | Perm_HV | Perm_SV | Perm_STK | Gini_RF | Gain_XGB | Rata_peringkat |
|:---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| jpy_ret | 2 | 2 | 2 | 1 | 2 | 1 | 5 | 2 | 2 | 2.11 |
| dlogvol | 10 | 1 | 3 | 10 | 1 | 2 | 8 | 1 | 3 | 4.33 |
| relvol | 4 | 3 | 19 | 3 | 5 | 13 | 7 | 6 | 5 | 7.22 |
| macd | 2 | 12 | 18 | 5 | 3 | 4 | 1 | 11 | 10 | 7.33 |
| ry10 | 1 | 6 | 4 | 5 | 6 | 6 | 8 | 19 | 14 | 7.67 |
| volratio | 5 | 4 | 1 | 2 | 8 | 3 | 20 | 14 | 15 | 8.00 |
| jpy_mom20 | 5 | 13 | 11 | 12 | 12 | 5 | 16 | 4 | 1 | 8.78 |
| ry_slope | 17 | 8 | 4 | 4 | 4 | 12 | 8 | 9 | 20 | 9.56 |
| logret | 8 | 11 | 4 | 18 | 13 | 7 | 3 | 12 | 13 | 9.89 |
| vol20 | 10 | 9 | 11 | 5 | 7 | 9 | 8 | 18 | 19 | 10.67 |
| atr14rel | 9 | 14 | 14 | 5 | 11 | 9 | 8 | 20 | 6 | 10.67 |
| ry10_d5 | 10 | 5 | 15 | 11 | 9 | 8 | 8 | 13 | 18 | 10.78 |
| ry10_d1 | 15 | 7 | 8 | 15 | 17 | 17 | 8 | 7 | 11 | 11.67 |
| eur_mom5 | 18 | 18 | 7 | 14 | 18 | 16 | 8 | 3 | 4 | 11.78 |
| mom2 | 7 | 20 | 10 | 20 | 15 | 9 | 18 | 5 | 9 | 12.56 |
| eur_ret | 13 | 10 | 15 | 5 | 9 | 14 | 17 | 16 | 17 | 12.89 |
| mom5 | 19 | 16 | 9 | 16 | 16 | 15 | 6 | 8 | 16 | 13.44 |
| mom10 | 20 | 16 | 11 | 17 | 19 | 18 | 2 | 15 | 7 | 13.89 |
| losh | 14 | 15 | 15 | 13 | 14 | 19 | 18 | 10 | 8 | 14.00 |
| mom20 | 16 | 19 | 20 | 19 | 20 | 20 | 3 | 17 | 12 | 16.22 |

Peringkat variable importance skenario A

``` r
simpan_tabel(peringkat, "10b_peringkat_importance_A")

data_imp <- rbind(
  data.frame(Variabel = mA$Variabel, Ukuran = "Gini random forest", Nilai = mA$Gini_RF),
  data.frame(Variabel = mA$Variabel, Ukuran = "Gain XGBoost", Nilai = mA$Gain_XGB),
  data.frame(Variabel = iA$Variabel, Ukuran = "Permutasi soft voting", Nilai = iA$SV))
data_imp$Variabel <- factor(data_imp$Variabel, levels = rev(peringkat$Variabel))
data_imp$Ukuran <- factor(data_imp$Ukuran, levels = c("Gini random forest", "Gain XGBoost", "Permutasi soft voting"))
g_imp <- ggplot(data_imp, aes(Nilai, Variabel)) +
  geom_col(fill = "#0B3C8C", width = 0.7) + geom_vline(xintercept = 0) +
  facet_wrap(~ Ukuran, scales = "free_x") +
  labs(x = "Nilai importance", y = NULL) + tema
g_imp
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/importance-gini-gain-1.png)<!-- -->

``` r
simpan_gambar(g_imp, "IV_6_variable_importance", tinggi = 5.5)
```

## 12c. Nilai SHAP XGBoost (persamaan 58)

Rata-rata \|SHAP\| pada data uji menunjukkan seberapa besar setiap
variabel dipakai XGBoost (bukan sebab-akibat).

``` r
shap <- data.frame(Variabel = nama_x)
shap_arah <- data.frame(Variabel = nama_x)
for (s in skenario) {
  Z <- as.matrix(data_uji[[s]][, -1])
  nilai_shap <- predict(model_xgb_static[[s]], xgb.DMatrix(Z), predcontrib = TRUE)
  shap[[s]] <- colMeans(abs(nilai_shap[, nama_x]))
  # korelasi nilai variabel dengan nilai SHAP-nya: positif = nilai besar menaikkan peluang bullish
  shap_arah[[s]] <- sapply(nama_x, function(v) suppressWarnings(cor(Z[, v], nilai_shap[, v])))
}
shap <- shap[order(-shap$A), ]
kable(shap, digits = 5, row.names = FALSE, caption = "Rata-rata |SHAP| (log-odds)")
```

| Variabel  |       A |       B |       C |
|:----------|--------:|--------:|--------:|
| jpy_mom20 | 0.07038 | 0.02841 | 0.03304 |
| mom10     | 0.05452 | 0.05906 | 0.04962 |
| eur_mom5  | 0.04842 | 0.00770 | 0.02347 |
| dlogvol   | 0.03764 | 0.03044 | 0.01468 |
| mom20     | 0.03635 | 0.08186 | 0.07798 |
| mom2      | 0.03164 | 0.00757 | 0.00792 |
| logret    | 0.02701 | 0.07582 | 0.09988 |
| ry10_d1   | 0.02523 | 0.00276 | 0.04957 |
| ry10      | 0.02446 | 0.00463 | 0.03451 |
| relvol    | 0.02353 | 0.03756 | 0.06333 |
| volratio  | 0.02014 | 0.03027 | 0.03257 |
| mom5      | 0.01813 | 0.01549 | 0.00520 |
| losh      | 0.01782 | 0.03524 | 0.04658 |
| jpy_ret   | 0.01218 | 0.02241 | 0.00900 |
| eur_ret   | 0.01207 | 0.03857 | 0.01320 |
| macd      | 0.01187 | 0.00910 | 0.00303 |
| ry_slope  | 0.00943 | 0.00168 | 0.00985 |
| atr14rel  | 0.00724 | 0.02774 | 0.06647 |
| ry10_d5   | 0.00458 | 0.01100 | 0.03300 |
| vol20     | 0.00282 | 0.09069 | 0.04429 |

Rata-rata \|SHAP\| (log-odds)

``` r
simpan_tabel(shap, "10c_shap")
simpan_tabel(shap_arah, "10c_shap_arah")

g_shap <- ggplot(head(shap, 10), aes(A, reorder(Variabel, A))) +
  geom_col(fill = "#0B3C8C", width = 0.7) +
  labs(x = "Rata-rata |SHAP| XGBoost, skenario A (log-odds)", y = NULL) + tema
g_shap
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/shap-1.png)<!-- -->

``` r
simpan_gambar(g_shap, "IV_7_shap", tinggi = 3.8)
```

## 12d. Uji kepekaan tanpa tick volume

Model static diulang tanpa relvol dan dlogvol karena level tick volume
berubah sejak Desember 2025.

``` r
kepekaan <- data.frame()
for (s in skenario) for (m in nama_model) {
  aktual <- y_uji[[s]]
  pred_tv <- as.integer(peluang_tanpa_tv[[s]][, m] > 0.5)
  kepekaan <- rbind(kepekaan, data.frame(
    Skenario = s, Model = m,
    Akurasi_dengan = mean(kelas("Static", s, m) == aktual), Akurasi_tanpa = mean(pred_tv == aktual),
    MCC_dengan = mcc(aktual, kelas("Static", s, m)), MCC_tanpa = mcc(aktual, pred_tv)))
}
kepekaan$Selisih_MCC <- kepekaan$MCC_tanpa - kepekaan$MCC_dengan
kable(kepekaan, digits = 4, row.names = FALSE, caption = "Uji kepekaan tanpa tick volume")
```

| Skenario | Model | Akurasi_dengan | Akurasi_tanpa | MCC_dengan | MCC_tanpa | Selisih_MCC |
|:---------|:------|---------------:|--------------:|-----------:|----------:|------------:|
| A        | LR    |         0.5403 |        0.5323 |    -0.0124 |   -0.0387 |     -0.0263 |
| A        | RF    |         0.5565 |        0.5242 |     0.0120 |   -0.1203 |     -0.1323 |
| A        | SVM   |         0.5645 |        0.5565 |     0.0238 |   -0.0324 |     -0.0562 |
| A        | XGB   |         0.5484 |        0.5565 |    -0.0683 |   -0.0147 |      0.0536 |
| B        | LR    |         0.5616 |        0.5479 |     0.0520 |    0.0159 |     -0.0361 |
| B        | RF    |         0.6164 |        0.6027 |     0.1488 |    0.1469 |     -0.0019 |
| B        | SVM   |         0.6164 |        0.6027 |     0.1140 |    0.0000 |     -0.1140 |
| B        | XGB   |         0.6164 |        0.6027 |     0.1343 |    0.1023 |     -0.0320 |
| C        | LR    |         0.4681 |        0.4894 |    -0.0282 |    0.0075 |      0.0357 |
| C        | RF    |         0.6170 |        0.6170 |     0.1376 |    0.1396 |      0.0020 |
| C        | SVM   |         0.5957 |        0.5745 |     0.0000 |   -0.1215 |     -0.1215 |
| C        | XGB   |         0.5319 |        0.5957 |    -0.1436 |    0.0746 |      0.2182 |

Uji kepekaan tanpa tick volume

``` r
simpan_tabel(kepekaan, "10d_kepekaan_tanpa_tick_volume")
```

------------------------------------------------------------------------

# Langkah 13. Ilustrasi evaluasi ekonomi (subbab 4.11)

Return harian: R = d × ln(Close/Open) − spread/Open, dengan d = +1
(prediksi bullish) atau −1 (bearish). Tanpa slippage, swap, leverage.
Bukan rekomendasi transaksi.

``` r
ekonomi <- data.frame()
data_kumulatif <- data.frame()
for (s in skenario) {
  u <- baris_uji[[s]]
  O1 <- data_model$open_besok[u]
  C1 <- data_model$close_besok[u]
  biaya <- data_model$spread_besok[u] * 0.01 / O1          # spread dalam dolar / open
  return_harian <- function(pred) ifelse(pred == 1, 1, -1) * log(C1 / O1) - biaya

  for (pd in c("Static", "Adaptive")) for (m in semua_model) {
    R <- return_harian(kelas(pd, s, m))
    ekonomi <- rbind(ekonomi, data.frame(Pendekatan = pd, Skenario = s, Model = m,
                                         Return_kumulatif = sum(R), Persen_hari_untung = 100 * mean(R > 0)))
  }
  R_mayoritas <- return_harian(rep(1, length(u)))
  ekonomi <- rbind(ekonomi,
    data.frame(Pendekatan = "Pembanding", Skenario = s, Model = "Selalu bullish (mayoritas)",
               Return_kumulatif = sum(R_mayoritas), Persen_hari_untung = 100 * mean(R_mayoritas > 0)))

  data_kumulatif <- rbind(data_kumulatif,
    data.frame(Skenario = paste("Skenario", s), Tanggal = data_model$tanggal[u], Strategi = "Soft voting static",
               Nilai = cumsum(return_harian(kelas("Static", s, "SV")))),
    data.frame(Skenario = paste("Skenario", s), Tanggal = data_model$tanggal[u], Strategi = "Selalu bullish",
               Nilai = cumsum(R_mayoritas)))
}
kable(ekonomi, digits = 4, row.names = FALSE, caption = "Ilustrasi evaluasi ekonomi (log return kumulatif)")
```

| Pendekatan | Skenario | Model | Return_kumulatif | Persen_hari_untung |
|:---|:---|:---|---:|---:|
| Static | A | LR | 0.0277 | 54.0323 |
| Static | A | RF | 0.0883 | 55.6452 |
| Static | A | SVM | 0.1160 | 56.4516 |
| Static | A | XGB | 0.0591 | 54.8387 |
| Static | A | HV | 0.0661 | 54.8387 |
| Static | A | SV | 0.0725 | 54.8387 |
| Static | A | STK | 0.1142 | 56.4516 |
| Adaptive | A | LR | 0.0734 | 55.6452 |
| Adaptive | A | RF | 0.0879 | 58.0645 |
| Adaptive | A | SVM | 0.1277 | 57.2581 |
| Adaptive | A | XGB | 0.1381 | 57.2581 |
| Adaptive | A | HV | 0.1625 | 58.0645 |
| Adaptive | A | SV | 0.1628 | 58.0645 |
| Adaptive | A | STK | 0.1455 | 58.0645 |
| Pembanding | A | Selalu bullish (mayoritas) | 0.1142 | 56.4516 |
| Static | B | LR | 0.1250 | 56.1644 |
| Static | B | RF | 0.1708 | 61.6438 |
| Static | B | SVM | 0.2225 | 61.6438 |
| Static | B | XGB | 0.2750 | 61.6438 |
| Static | B | HV | 0.2515 | 60.2740 |
| Static | B | SV | 0.2911 | 60.2740 |
| Static | B | STK | 0.2020 | 60.2740 |
| Adaptive | B | LR | 0.1289 | 54.7945 |
| Adaptive | B | RF | 0.3582 | 65.7534 |
| Adaptive | B | SVM | 0.2155 | 61.6438 |
| Adaptive | B | XGB | 0.1977 | 58.9041 |
| Adaptive | B | HV | 0.2515 | 60.2740 |
| Adaptive | B | SV | 0.2802 | 60.2740 |
| Adaptive | B | STK | 0.1832 | 58.9041 |
| Pembanding | B | Selalu bullish (mayoritas) | 0.2020 | 60.2740 |
| Static | C | LR | -0.0743 | 46.8085 |
| Static | C | RF | 0.1273 | 61.7021 |
| Static | C | SVM | 0.0653 | 59.5745 |
| Static | C | XGB | 0.0094 | 53.1915 |
| Static | C | HV | 0.0526 | 55.3191 |
| Static | C | SV | 0.1619 | 59.5745 |
| Static | C | STK | 0.0653 | 59.5745 |
| Adaptive | C | LR | -0.0613 | 51.0638 |
| Adaptive | C | RF | 0.1995 | 63.8298 |
| Adaptive | C | SVM | 0.0367 | 59.5745 |
| Adaptive | C | XGB | 0.1130 | 59.5745 |
| Adaptive | C | HV | 0.1354 | 59.5745 |
| Adaptive | C | SV | 0.1619 | 59.5745 |
| Adaptive | C | STK | 0.0653 | 59.5745 |
| Pembanding | C | Selalu bullish (mayoritas) | 0.0653 | 59.5745 |

Ilustrasi evaluasi ekonomi (log return kumulatif)

``` r
simpan_tabel(ekonomi, "11_evaluasi_ekonomi")

g_kum <- ggplot(data_kumulatif, aes(Tanggal, Nilai, colour = Strategi, linetype = Strategi)) +
  geom_line(linewidth = 0.7) + geom_hline(yintercept = 0, linetype = "dotted") +
  facet_wrap(~ Skenario, ncol = 1, scales = "free_x") +
  scale_colour_manual(values = c("Soft voting static" = "#0B3C8C", "Selalu bullish" = "#D55E00")) +
  scale_linetype_manual(values = c("Soft voting static" = "solid", "Selalu bullish" = "longdash")) +
  labs(x = "Tanggal", y = "Log return kumulatif", colour = NULL, linetype = NULL) + tema
g_kum
```

![](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi_files/figure-gfm/ekonomi-1.png)<!-- -->

``` r
simpan_gambar(g_kum, "IV_8_return_kumulatif", tinggi = 5.5)
```

------------------------------------------------------------------------

# Langkah 14. Ringkasan dan penyimpanan hasil

``` r
ringkasan <- data.frame(
  Uji = c("Kolmogorov-Smirnov (distribusi X latih vs uji)",
          "Permutasi MCC (model vs kebetulan)",
          "Permutasi berpasangan: ensemble vs individual",
          "Permutasi berpasangan: antarskenario",
          "Permutasi berpasangan: adaptive vs static",
          "Khi-kuadrat: homogenitas antarkelompok volatilitas",
          "Permutasi berpasangan: adaptive vs static per kelompok",
          "Rasio kemungkinan (model keseluruhan)",
          "Wald (koefisien)"),
  Jumlah_uji = c(nrow(uji_ks), nrow(uji_mcc), nrow(uji_ensemble), nrow(uji_skenario), nrow(uji_adaptive),
                 nrow(uji_kelompok), nrow(uji_adaptive_kelompok), nrow(wald_model), nrow(wald_koef)),
  p_kurang_0.05 = c(sum(uji_ks$p < alpha), sum(uji_mcc$p < alpha), sum(uji_ensemble$p < alpha),
                    sum(uji_skenario$p < alpha), sum(uji_adaptive$p < alpha), sum(uji_kelompok$p < alpha),
                    sum(uji_adaptive_kelompok$p < alpha), sum(wald_model$p < alpha), sum(wald_koef$p < alpha)),
  H0_ditolak_Holm = c(sum(uji_ks$p_Holm < alpha), sum(uji_mcc$p_Holm < alpha), sum(uji_ensemble$p_Holm < alpha),
                      sum(uji_skenario$p_Holm < alpha), sum(uji_adaptive$p_Holm < alpha),
                      sum(uji_kelompok$p_Holm < alpha), sum(uji_adaptive_kelompok$p_Holm < alpha),
                      sum(wald_model$p < alpha), sum(wald_koef$p_Holm < alpha)))
kable(ringkasan, caption = "Ringkasan uji hipotesis (uji rasio kemungkinan tanpa koreksi Holm)")
```

| Uji | Jumlah_uji | p_kurang_0.05 | H0_ditolak_Holm |
|:---|---:|---:|---:|
| Kolmogorov-Smirnov (distribusi X latih vs uji) | 60 | 39 | 31 |
| Permutasi MCC (model vs kebetulan) | 42 | 1 | 0 |
| Permutasi berpasangan: ensemble vs individual | 36 | 0 | 0 |
| Permutasi berpasangan: antarskenario | 21 | 1 | 0 |
| Permutasi berpasangan: adaptive vs static | 21 | 0 | 0 |
| Khi-kuadrat: homogenitas antarkelompok volatilitas | 42 | 0 | 0 |
| Permutasi berpasangan: adaptive vs static per kelompok | 63 | 0 | 0 |
| Rasio kemungkinan (model keseluruhan) | 3 | 1 | 1 |
| Wald (koefisien) | 60 | 7 | 0 |

Ringkasan uji hipotesis (uji rasio kemungkinan tanpa koreksi Holm)

``` r
simpan_tabel(ringkasan, "12_ringkasan_uji")

terbaik <- kinerja[kinerja$Pendekatan != "Pembanding", ]
terbaik <- terbaik[order(-terbaik$MCC), c("Pendekatan", "Skenario", "Model", "Akurasi", "MCC")]
kable(head(terbaik, 5), digits = 4, row.names = FALSE, caption = "Lima hasil MCC tertinggi")
```

| Pendekatan | Skenario | Model | Akurasi |    MCC |
|:-----------|:---------|:------|--------:|-------:|
| Adaptive   | B        | RF    |  0.6575 | 0.2500 |
| Adaptive   | C        | RF    |  0.6383 | 0.2046 |
| Static     | B        | RF    |  0.6164 | 0.1488 |
| Adaptive   | A        | STK   |  0.5806 | 0.1458 |
| Adaptive   | B        | SVM   |  0.6164 | 0.1452 |

Lima hasil MCC tertinggi

**Menyimpan semua tabel ke satu berkas Excel** (satu lembar per tabel,
judul kolom tebal, baris judul dibekukan).

``` r
wb <- createWorkbook()
gaya_judul <- createStyle(textDecoration = "bold", fgFill = "#D9E1F2", border = "Bottom")
for (nama in names(tabel_excel)) {
  lembar <- substr(nama, 1, 31)                     # nama lembar Excel maksimal 31 karakter
  addWorksheet(wb, lembar)
  writeData(wb, lembar, tabel_excel[[nama]], headerStyle = gaya_judul)
  freezePane(wb, lembar, firstRow = TRUE)
  setColWidths(wb, lembar, cols = 1:ncol(tabel_excel[[nama]]), widths = "auto")
}
saveWorkbook(wb, "hasil_v7/Hasil_Analisis_Skripsi_XAUUSD.xlsx", overwrite = TRUE)
saveRDS(tabel_excel, "hasil_v7/hasil_analisis.rds")
cat("Tersimpan", length(tabel_excel), "tabel di hasil_v7/Hasil_Analisis_Skripsi_XAUUSD.xlsx\n")
```

    ## Tersimpan 38 tabel di hasil_v7/Hasil_Analisis_Skripsi_XAUUSD.xlsx

``` r
sessionInfo()
```

    ## R version 4.5.0 (2025-04-11 ucrt)
    ## Platform: x86_64-w64-mingw32/x64
    ## Running under: Windows 11 x64 (build 22631)
    ## 
    ## Matrix products: default
    ##   LAPACK version 3.12.1
    ## 
    ## locale:
    ## [1] LC_COLLATE=Indonesian_Indonesia.utf8 
    ## [2] LC_CTYPE=Indonesian_Indonesia.utf8   
    ## [3] LC_MONETARY=Indonesian_Indonesia.utf8
    ## [4] LC_NUMERIC=C                         
    ## [5] LC_TIME=Indonesian_Indonesia.utf8    
    ## 
    ## time zone: Asia/Makassar
    ## tzcode source: internal
    ## 
    ## attached base packages:
    ## [1] stats     graphics  grDevices
    ## [4] utils     datasets  methods  
    ## [7] base     
    ## 
    ## other attached packages:
    ##  [1] openxlsx_4.2.8.1
    ##  [2] knitr_1.51      
    ##  [3] ggplot2_4.0.1   
    ##  [4] pROC_1.19.0.1   
    ##  [5] xgboost_3.2.1.1 
    ##  [6] e1071_1.7-17    
    ##  [7] ranger_0.18.0   
    ##  [8] zoo_1.8-15      
    ##  [9] TTR_0.24.4      
    ## [10] readxl_1.4.5    
    ## 
    ## loaded via a namespace (and not attached):
    ##  [1] generics_0.1.4    
    ##  [2] class_7.3-23      
    ##  [3] stringi_1.8.7     
    ##  [4] lattice_0.22-6    
    ##  [5] digest_0.6.37     
    ##  [6] magrittr_2.0.4    
    ##  [7] evaluate_1.0.5    
    ##  [8] grid_4.5.0        
    ##  [9] RColorBrewer_1.1-3
    ## [10] fastmap_1.2.0     
    ## [11] cellranger_1.1.0  
    ## [12] jsonlite_2.0.0    
    ## [13] Matrix_1.7-3      
    ## [14] zip_2.3.3         
    ## [15] scales_1.4.0      
    ## [16] textshaping_1.0.5 
    ## [17] cli_3.6.5         
    ## [18] rlang_1.2.0       
    ## [19] withr_3.0.2       
    ## [20] yaml_2.3.10       
    ## [21] otel_0.2.0        
    ## [22] tools_4.5.0       
    ## [23] dplyr_1.2.1       
    ## [24] curl_7.0.0        
    ## [25] vctrs_0.7.3       
    ## [26] R6_2.6.1          
    ## [27] proxy_0.4-27      
    ## [28] lifecycle_1.0.5   
    ## [29] ragg_1.5.2        
    ## [30] pkgconfig_2.0.3   
    ## [31] pillar_1.11.1     
    ## [32] gtable_0.3.6      
    ## [33] data.table_1.18.4 
    ## [34] glue_1.8.0        
    ## [35] Rcpp_1.1.0        
    ## [36] systemfonts_1.3.2 
    ## [37] xfun_0.52         
    ## [38] tibble_3.3.0      
    ## [39] tidyselect_1.2.1  
    ## [40] rstudioapi_0.18.0 
    ## [41] farver_2.1.2      
    ## [42] htmltools_0.5.8.1 
    ## [43] rmarkdown_2.31    
    ## [44] xts_0.14.2        
    ## [45] labeling_0.4.3    
    ## [46] compiler_4.5.0    
    ## [47] S7_0.2.1
