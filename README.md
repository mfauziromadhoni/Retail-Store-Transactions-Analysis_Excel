# 🛒 Retail Store Transactions — Data Analytics Project

> Mengubah 2.000 baris transaksi retail menjadi insight bisnis yang actionable menggunakan Microsoft Excel.

---

## 📌 Tentang Proyek Ini

Proyek ini merupakan end-to-end data analytics menggunakan dataset transaksi retail yang mencakup periode **Januari 2023 hingga Juni 2025**. Seluruh proses mulai dari data understanding, cleaning, exploratory analysis, hingga pembuatan insight dikerjakan menggunakan **Microsoft Excel 2021** — membuktikan bahwa tools sederhana pun mampu menghasilkan analisis yang mendalam jika digunakan dengan metodologi yang tepat.

Proyek ini dibuat sebagai bagian dari portofolio analisis data untuk menunjukkan kemampuan berpikir analitis, pemilihan metode yang tepat, dan kemampuan mengkomunikasikan temuan secara visual.

---

## 📊 Dataset Overview

| Atribut | Detail |
|---|---|
| **Sumber** | Retail Store Transactions (simulasi) |
| **Periode** | 1 Januari 2023 – 30 Juni 2025 |
| **Jumlah Baris** | 2.000 transaksi |
| **Jumlah Kolom** | 14 kolom |
| **Total Revenue** | $2,207,643.55 |
| **Tools** | Microsoft Excel 2021 |

### Kolom Dataset

| Kolom | Tipe | Deskripsi |
|---|---|---|
| `Date` | Date | Tanggal transaksi |
| `Time` | String | Jam transaksi |
| `StoreID` | String | ID unik toko (S1–S10) |
| `Location` | String | Nama lokasi (Store A–D) |
| `Product` | String | Nama produk |
| `Quantity` | Integer | Jumlah unit terjual |
| `UnitPrice` | Float | Harga per unit |
| `PaymentType` | String | Metode pembayaran |
| `TransactionID` | String | ID unik transaksi (Primary Key) |
| `Cashier` | String | ID kasir (C1–C5) |
| `StoreManager` | String | Nama manajer toko |
| `TimeOfDay` | String | Segmen waktu (Morning/Afternoon/Evening) |
| `DayOfWeek` | String | Hari dalam seminggu |
| `TotalPrice` | Float | Total nilai transaksi |

---

## 🗂️ Struktur File Excel

Proyek ini disusun dalam **10 sheet** yang terstruktur dan saling terhubung:

```
📁 Retail-Store-Transactions.xlsx
│
├── 📋 Raw Data          → Data asli, tidak dimodifikasi (sumber kebenaran)
├── 🔧 Working Data      → Salinan data + 4 kolom tambahan hasil feature engineering
├── 🧹 Cleaning          → Kalkulasi IQR untuk deteksi outlier
├── 📊 EDA               → Statistik deskriptif, SUMIF, COUNTIF, SUMIFS
├── 🔄 Pivot Analysis    → 4 pivot table + slicer interaktif
├── 📈 Trend Analysis    → Analisis tren bulanan + moving average
├── 🎯 RFM Analysis      → Segmentasi performa toko (Recency, Frequency, Monetary)
├── 📉 Pareto Analysis   → Identifikasi produk 80/20
├── 💡 Dashboard & Insight → KPI cards + ringkasan insight
└── 🗑️ Sheet1            → (tidak digunakan)
```

---

## 🔬 Metodologi

### Fase 1 — Data Understanding
Memahami struktur, tipe data, rentang nilai, dan makna bisnis setiap kolom sebelum menyentuh data.

### Fase 2 — Data Cleaning
Tiga validasi dilakukan untuk memastikan kualitas data:

- **Validasi TotalPrice** → memastikan `TotalPrice = Quantity × UnitPrice`
  ```excel
  =IF(ABS(N2-(F2*G2))<0.01,"OK","MISMATCH")
  ```
- **Deteksi Duplikasi** → memastikan setiap `TransactionID` unik
  ```excel
  =COUNTIF($I$2:$I$2001,I2)
  ```
- **Deteksi Outlier (IQR Method)** → menandai transaksi di luar batas normal
  ```excel
  =IF(OR(N2<LowerBound,N2>UpperBound),"Outlier","Normal")
  ```

> **Hasil:** 0 mismatch, 0 duplikat ditemukan. Data siap dianalisis.

### Fase 3 — Exploratory Data Analysis (EDA)

Statistik deskriptif dan analisis per dimensi menggunakan kombinasi fungsi:

| Fungsi | Kegunaan |
|---|---|
| `SUMIF` | Revenue per produk |
| `COUNTIF` | Frekuensi per kategori |
| `AVERAGEIF` | Rata-rata nilai per produk |
| `SUMIFS` | Revenue multi-kondisi (produk × lokasi) |
| `INDEX-MATCH` | Lookup dinamis produk/toko terbaik |

**Key findings dari EDA:**

- Rata-rata transaksi: **$1,103.82** — jauh di atas median **$838.53**, menandakan distribusi right-skewed (ada segmen transaksi premium)
- Produk terlaris berdasarkan frekuensi: **Printer (308 transaksi)**
- Revenue tertinggi per produk: **Monitor ($347,995.64)**
- Lokasi terbanyak transaksi: **Store C (516 transaksi)**

### Fase 4 — Pivot Table Analysis

4 pivot table dibuat untuk analisis multidimensi:

1. **Revenue & Frekuensi per Produk** — siapa yang paling berkontribusi?
2. **Revenue per Lokasi & Manajer** — drilldown performa toko hingga level manajer
3. **Heatmap Waktu** (DayOfWeek × TimeOfDay) — kapan waktu paling produktif?
4. **Metode Pembayaran per Produk** — preferensi pembayaran per kategori

Dilengkapi **Slicer interaktif** (Location, Product, DayOfWeek) yang terhubung ke semua pivot.

---

## 📐 3 Metode Analisis Mendalam

### 1️⃣ Trend Analysis — *"Apakah bisnis ini berkembang?"*

Menganalisis pola revenue bulanan selama 2,5 tahun menggunakan:
- **Linear Trendline** → mendeteksi arah umum pertumbuhan
- **Moving Average 3 Bulan** → menghaluskan fluktuasi sesaat
- **Monthly Growth Rate** → mengukur pertumbuhan bulan ke bulan

**Temuan:** R² = 0.03 menunjukkan tren linear sangat lemah. Revenue lebih dipengaruhi pola **musiman (seasonality)** daripada pertumbuhan linear yang konsisten.

```
Implikasi → Strategi promosi perlu disesuaikan per periode,
            bukan hanya mengandalkan pertumbuhan organik.
```

---

### 2️⃣ RFM Analysis — *"Toko mana yang terbaik dan perlu perhatian?"*

Segmentasi 10 toko (S1–S10) berdasarkan tiga dimensi:

| Dimensi | Pengukuran | Kolom |
|---|---|---|
| **Recency** | Hari sejak transaksi terakhir | `Date`, `StoreID` |
| **Frequency** | Total jumlah transaksi | `TransactionID`, `StoreID` |
| **Monetary** | Total revenue yang dihasilkan | `TotalPrice`, `StoreID` |

Setiap dimensi diberi skor 1–3 menggunakan `PERCENTILE`, kemudian dijumlahkan untuk segmentasi:

| Segmen | Skor | Toko |
|---|---|---|
| 🏆 Champion | 8–9 | S3, S8 |
| 💛 Loyal | 6–7 | S1, S6, S9 |
| ⚠️ At Risk | 4–5 | S4, S5, S7, S10 |
| 🔴 Needs Attention | 3 | S2 |

```
Implikasi → Jadikan S3 & S8 sebagai benchmark operasional.
            Lakukan audit menyeluruh pada S2.
```

---

### 3️⃣ Pareto Analysis — *"Produk mana yang paling berdampak?"*

Menerapkan prinsip 80/20 untuk mengidentifikasi produk yang menghasilkan mayoritas revenue:

| Produk | Revenue | Kumulatif |
|---|---|---|
| Monitor | $347,995 (15.8%) | 15.8% |
| Phone | $326,211 (14.8%) | 30.5% |
| Printer | $325,585 (14.7%) | 45.3% |
| Chair | $319,442 (14.5%) | 59.8% |
| Tablet | $309,868 (14.0%) | 73.8% |
| Desk | $293,279 (13.3%) | 87.1% ← batas 80% |
| Laptop | $285,263 (12.9%) | 100% |

**Temuan menarik:** Distribusi revenue antar produk sangat merata (12.9%–15.8%), tidak ada dominasi ekstrem dari satu produk. Ini justru menandakan portofolio produk yang **seimbang dan tidak terlalu berisiko konsentrasi**.

```
Implikasi → Fokus pada Monitor & Phone sebagai produk unggulan,
            namun evaluasi relevansi Laptop yang revenuenya terendah.
```

---

## 💡 Key Insights & Rekomendasi

| # | Temuan | Rekomendasi |
|---|---|---|
| 1 | Revenue sangat fluktuatif — tidak ada tren linear kuat (R²=0.03) | Buat kalender promosi berbasis pola musiman yang sudah teridentifikasi |
| 2 | S3 & S8 adalah Champion RFM dengan performa konsisten di semua dimensi | Benchmark praktik operasional S3 & S8 ke toko lain yang underperform |
| 3 | S2 adalah satu-satunya toko di segmen "Needs Attention" | Audit menyeluruh S2 — evaluasi manajer, lokasi, dan komposisi produk |
| 4 | Monitor & Phone menyumbang 30.5% revenue dari hanya 2 produk | Pastikan stok kedua produk ini selalu aman dan terprioritaskan |
| 5 | Rata-rata ($1,103) jauh di atas median ($838) — ada segmen premium | Identifikasi pola transaksi premium dan buat strategi retensi khusus |

---

## 🛠️ Fungsi Excel yang Digunakan

```excel
# Statistik
COUNT, SUM, AVERAGE, MEDIAN, MIN, MAX, STDEV, QUARTILE

# Kondisional
SUMIF, COUNTIF, AVERAGEIF
SUMIFS, COUNTIFS

# Lookup
INDEX, MATCH, MAXIFS

# Teks & Format
TEXT, TEXTJOIN, IF, OR, ABS, VALUE, SUBSTITUTE

# Statistik Lanjutan
PERCENTILE, DATEDIF/TODAY()-MAXIFS

# Array
Ctrl+Shift+Enter untuk formula array
```

---

## 📈 Visualisasi

| Chart | Sheet | Jenis | Insight Utama |
|---|---|---|---|
| Tren Revenue Bulanan | Trend Analysis | Line + Trendline | Pola fluktuasi & moving average |
| Performa Toko (RFM) | RFM Analysis | Horizontal Bar | Segmentasi Champion hingga Needs Attention |
| Distribusi Revenue | Pareto Analysis | Combo (Bar + Line) | Identifikasi produk Vital Few vs Trivial Many |
| Heatmap Waktu | Pivot Analysis | Matrix + Color Scale | Kombinasi hari & waktu paling produktif |

---

## 🧠 Refleksi & Pembelajaran

Proyek ini mengajarkan bahwa analisis data bukan sekadar menjalankan rumus, tetapi tentang **mengajukan pertanyaan bisnis yang tepat** sebelum memilih metode. Tiga pertanyaan panduan yang selalu digunakan:

> 1. **"Apa yang ingin diketahui?"** → menentukan metode
> 2. **"Apakah dataku memenuhi syarat metode itu?"** → validasi kelayakan
> 3. **"Apakah insight-nya bisa ditindaklanjuti?"** → mengukur nilai bisnis

Pemilihan metode Trend Analysis, RFM, dan Pareto bukan tanpa alasan — ketiganya dipilih karena data memiliki **dimensi waktu yang cukup panjang**, **entitas yang bisa disegmentasi**, dan **banyak item dengan kontribusi berbeda** yang perlu diprioritaskan.

---

## 👤 Tentang Saya

Lulusan **Teknik Elektro Industri** dari Politeknik Elektronika Negeri Surabaya (PENS) dengan pengalaman magang sebagai **Perencana & Evaluator di PT PLN UPT Gresik**. Bersertifikat **K3 Umum (BNSP)** dan aktif mengembangkan kompetensi di bidang **analisis data menuju data science**.

Tertarik pada persimpangan antara dunia teknik, data, dan pengembangan diri — karena data terbaik adalah data yang bisa mengubah keputusan menjadi lebih baik.

📧 *[mfauzir2477@gmail.com]*
💼 *[https://www.linkedin.com/in/mfauziromadhoni/]*

---

## 📄 Lisensi

Dataset yang digunakan bersifat simulasi dan hanya untuk keperluan pembelajaran dan portofolio.

---

<div align="center">
  <i>⚡ Built with curiosity, structured with methodology, delivered with clarity.</i>
</div>
