# Analisis Skripsi: Prediksi Arah Pergerakan Harga Harian XAU/USD

Kode R untuk skripsi Program Studi Statistika, Universitas AKPRIND Indonesia. Penelitian ini memprediksi arah candle harian XAU/USD (bullish atau bearish) dengan empat model individual (regresi logistik, random forest, SVM, dan XGBoost) dan tiga ensemble (hard voting, soft voting, dan stacking). Setiap model diuji dengan pendekatan static dan adaptive pada tiga skenario awal data latih.

**Halaman web hasil analisis:** https://ronaldinoaldi-byte.github.io/skripsi-xauusd/ (dibuat dari `docs/index.html`)

## Isi repositori

| Berkas / folder | Isi |
|---|---|
| [`Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi.md`](Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi.md) | **Kode beserta seluruh output** (tabel dan grafik), hasil Knit di RStudio; buka berkas ini untuk melihat hasil analisis |
| `Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi.Rmd` | Seluruh kode analisis, Langkah 1–14, dengan urutan yang sama dengan Bab IV |
| `hasil_v7/Hasil_Analisis_Skripsi_XAUUSD.xlsx` | Semua tabel hasil, satu sheet per tabel |
| `hasil_v7/hasil_analisis.rds` | Tabel hasil dalam format R |
| `hasil_v7/gambar/` | Grafik Bab IV (PNG, 300 dpi) |

## Data

Data mentah (`Data_Mentah_Skripsi_XAUUSD_Harian.xlsx`: data harian XAU/USD, EUR/USD, dan USD/JPY dari MetaTrader 5 serta imbal hasil riil US Treasury) tidak disertakan di repositori ini. Untuk menjalankan ulang analisis, letakkan berkas tersebut satu folder dengan berkas Rmd.

## Cara menjalankan

1. Buka `data analisis.Rproj` di RStudio (R 4.5.0).
2. Pasang paket sekali saja:

   ```r
   install.packages(c("readxl", "TTR", "zoo", "ranger", "e1071", "xgboost",
                      "pROC", "ggplot2", "knitr", "rmarkdown", "openxlsx"))
   ```

3. Buka berkas Rmd, lalu pilih **Run All** (Ctrl+Alt+R) atau **Knit**. Untuk memperbarui output yang tampil di GitHub, jalankan di Console:

   ```r
   rmarkdown::render("Analisis_Skripsi_XAUUSD_Harian_v7_Permutasi.Rmd", output_format = "github_document", envir = new.env())
   ```
4. Hasil tersimpan di folder `hasil_v7/`. Seed acak ditetapkan di dalam kode, jadi hasilnya dapat diulang.
