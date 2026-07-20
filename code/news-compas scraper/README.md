# News Search Scraper — Kompas.com

Scraper otomatis untuk mengambil seluruh hasil pencarian berita dari
`search.kompas.com` (dan media lain via arsitektur parser yang bisa diperluas).

Fitur utama: auto-pagination, multithreaded article scraping, retry otomatis,
checkpoint/resume, filter relevansi, filter tanggal, output CSV/Excel/JSON,
dan konfigurasi penuh lewat CLI atau file config.

---

## Daftar Isi

1. [Instalasi](#1-instalasi)
2. [Pemakaian Cepat](#2-pemakaian-cepat)
3. [Argumen CLI](#3-argumen-cli)
4. [Konfigurasi via File (`config.json`)](#4-konfigurasi-via-file-configjson)
5. [Pemakaian sebagai Library Python](#5-pemakaian-sebagai-library-python)
6. [Struktur Output](#6-struktur-output)
7. [Kolom Data Hasil Scraping](#7-kolom-data-hasil-scraping)
8. [Status Artikel](#8-status-artikel)
9. [Filter Relevansi](#9-filter-relevansi)
10. [Resume / Checkpoint](#10-resume--checkpoint)
11. [Multi-Keyword](#11-multi-keyword)
12. [Menambah Media Lain (Detik, Tempo, dll)](#12-menambah-media-lain)
13. [Troubleshooting](#13-troubleshooting)
14. [Batasan & Etika Scraping](#14-batasan--etika-scraping)

---

## 1. Instalasi

### Persyaratan
- Python 3.8 ke atas

### Langkah instalasi

```bash
# 1. Masuk ke folder project
cd scraper_kompas

# 2. (Disarankan) buat virtual environment
python -m venv venv

# 3. Aktifkan venv
source venv/bin/activate        # Mac/Linux
venv\Scripts\activate           # Windows

# 4. Install dependency
pip install -r requirements.txt
```

`requirements.txt` berisi:
```
requests
beautifulsoup4
pandas
openpyxl
tqdm
# pyyaml (opsional, hanya jika pakai file config .yaml)
```

---

## 2. Pemakaian Cepat

```bash
python news_scraper.py "https://search.kompas.com/search?q=polusi+jakarta"
```

> **Penting:** selalu apit URL dengan tanda kutip `"..."` karena mengandung
> karakter `?` dan `&`.

Setelah selesai, hasil ada di:
```
output/polusi_jakarta/kompas_polusi_jakarta.csv
output/polusi_jakarta/kompas_polusi_jakarta.xlsx
```

---

## 3. Argumen CLI

```bash
python news_scraper.py [URL ...] [OPSI]
```

| Argumen | Tipe | Default | Keterangan |
|---|---|---|---|
| `urls` | positional (1 atau lebih) | wajib | URL pencarian, bisa lebih dari satu untuk multi-keyword |
| `--config PATH` | string | — | Path ke file `config.json`/`config.yaml` (lihat bagian 4) |
| `--max-pages N` | int | semua halaman | Batasi jumlah halaman search yang diambil |
| `--max-articles N` | int | semua artikel | Berhenti setelah berhasil scrape N artikel |
| `--start-date YYYY-MM-DD` | string | — | Hanya ambil artikel terbit ≥ tanggal ini |
| `--end-date YYYY-MM-DD` | string | — | Hanya ambil artikel terbit ≤ tanggal ini |
| `--workers N` | int | 8 | Jumlah thread paralel untuk scraping artikel |
| `--drop-irrelevant` | flag | nonaktif | Tandai artikel relevansi rendah sebagai `SKIPPED` |
| `--export-json` | flag | nonaktif | Simpan juga output ke `.jsonl` |
| `--fast` | flag | nonaktif | Mode cepat: retry=1, delay minimal, workers dinaikkan |

### Contoh

**Testing cepat (10 halaman pertama saja):**
```bash
python news_scraper.py "https://search.kompas.com/search?q=polusi+jakarta" --max-pages 10
```

**Ambil maksimal 500 artikel saja:**
```bash
python news_scraper.py "https://search.kompas.com/search?q=polusi+jakarta" --max-articles 500
```

**Filter rentang tanggal:**
```bash
python news_scraper.py "https://search.kompas.com/search?q=polusi+jakarta" \
  --start-date 2024-01-01 --end-date 2025-01-01
```

**Kombinasi lengkap:**
```bash
python news_scraper.py "https://search.kompas.com/search?q=polusi+jakarta" \
  --max-articles 500 --start-date 2024-01-01 --end-date 2025-01-01 \
  --workers 12 --export-json --drop-irrelevant
```

**Mode cepat (hati-hati, risiko diblokir situs lebih tinggi):**
```bash
python news_scraper.py "https://search.kompas.com/search?q=polusi+jakarta" --fast
```

---

## 4. Konfigurasi via File (`config.json`)

Daripada mengetik banyak argumen tiap kali, simpan semua parameter di file
`config.json` (contoh ada di `config.example.json`):

```json
{
  "max_pages": null,
  "max_articles": null,
  "start_date": null,
  "end_date": null,
  "max_workers": 8,
  "delay_min": 1.0,
  "delay_max": 3.0,
  "max_retries": 3,
  "drop_irrelevant": false,
  "output_dir": "output",
  "checkpoint_dir": "checkpoints",
  "export_json": false,
  "output_subfolder_per_keyword": true
}
```

Jalankan dengan:
```bash
python news_scraper.py "https://search.kompas.com/search?q=polusi+jakarta" --config config.json
```

**Urutan prioritas nilai konfigurasi:**
```
default bawaan  →  isi file config  →  argumen CLI
```
Artinya argumen CLI selalu menang jika ada konflik. Contoh: kalau
`config.json` berisi `"max_workers": 8"` tapi kamu jalankan dengan
`--workers 16`, maka yang dipakai adalah 16.

File `.yaml`/`.yml` juga didukung, tapi butuh `pip install pyyaml` terlebih dulu.

---

## 5. Pemakaian sebagai Library Python

```python
from news_scraper import run_scraper, ScraperConfig

config = ScraperConfig(
    max_pages=20,
    max_articles=300,
    start_date="2024-01-01",
    end_date="2025-01-01",
    max_workers=12,
    drop_irrelevant=True,
    export_json=True,
)

articles = run_scraper(
    "https://search.kompas.com/search?q=polusi+jakarta",
    config=config
)

print(f"Total artikel berhasil: {len(articles)}")
```

Untuk multi-keyword:
```python
from news_scraper import run_multi_keyword, ScraperConfig

urls = [
    "https://search.kompas.com/search?q=polusi+udara+jakarta",
    "https://search.kompas.com/search?q=ispa+polusi+jakarta",
    "https://search.kompas.com/search?q=kerugian+ekonomi+polusi+jakarta",
]
results = run_multi_keyword(urls, config=ScraperConfig(max_articles=200))
```

---

## 6. Struktur Output

```
project/
├── news_scraper.py
├── config.example.json
├── requirements.txt
├── output/
│   └── polusi_jakarta/                  <- 1 folder per keyword
│       ├── kompas_polusi_jakarta.csv
│       ├── kompas_polusi_jakarta.xlsx
│       └── kompas_polusi_jakarta.jsonl  <- hanya jika --export-json
├── checkpoints/
│   └── checkpoint_polusi_jakarta.json   <- progres sementara, dipakai untuk resume
└── logs/
    └── scrape_polusi_jakarta.log        <- log detail (semua request, error, retry)
```

> Jika `output_subfolder_per_keyword` di-set `false` di config, semua file
> CSV/Excel langsung masuk ke `output/` tanpa subfolder per keyword.

---

## 7. Kolom Data Hasil Scraping

| Kolom | Keterangan |
|---|---|
| `title` | Judul berita |
| `published_date` | Tanggal terbit, format `YYYY-MM-DD HH:MM:SS` |
| `summary` | Ringkasan/deskripsi berita |
| `content` | Isi lengkap artikel |
| `url` | URL berita (identifier unik) |
| `channel` | Kanal berita (Health, Global, Regional, dll) |
| `author` | Penulis |
| `editor` | Editor |
| `location` | Lokasi kejadian (jika terdeteksi dari paragraf pembuka) |
| `tags` | Tag berita, dipisah koma |
| `source_media` | Nama media (mis. "Kompas") |
| `status` | Lihat [bagian 8](#8-status-artikel) |
| `relevance_score` | 0.0–1.0, proporsi kata kunci yang cocok di judul+isi |
| `is_relevant` | `True`/`False` berdasarkan ambang `MIN_KEYWORD_MATCH` (default 0.5) |
| `search_keyword` | Kata kunci pencarian asal artikel |
| `search_url` | URL pencarian asal |
| `page_number` | Artikel ditemukan di halaman search ke berapa |
| `position` | Urutan artikel di halaman tersebut (1-based) |
| `scraped_time` | Timestamp saat artikel selesai di-scrape |

---

## 8. Status Artikel

| Status | Arti |
|---|---|
| `SUCCESS` | Artikel berhasil di-scrape |
| `FAILED` | Gagal karena error (koneksi/timeout) setelah retry habis |
| `INVALID` | Halaman tidak valid / 404 (artikel sudah dihapus) |
| `DUPLICATE` | URL sudah pernah diambil sebelumnya |
| `SKIPPED` | Dilewati karena tidak relevan atau di luar rentang tanggal |
| `PARSE ERROR` | HTML tidak bisa diparsing |
| `EMPTY CONTENT` | Isi artikel kosong setelah diparsing |
| `BLOCKED` | Terindikasi diblokir situs (HTTP 403/429) |

---

## 9. Filter Relevansi

Karena hasil pencarian Kompas kadang melebar (semakin ke halaman belakang,
semakin tidak sesuai kata kunci), scraper otomatis:

1. **Menghitung skor relevansi** tiap artikel (kolom `relevance_score`) —
   proporsi kata kunci pencarian yang benar-benar muncul di judul+isi.
2. **Auto-stop pagination** — kalau rata-rata relevansi judul di suatu
   halaman search sudah anjlok selama 3 halaman berturut-turut, scraper
   berhenti mengambil halaman lebih lanjut (tidak perlu scraping sampai
   halaman terakhir yang sudah melenceng jauh).
3. **(Opsional) `--drop-irrelevant`** — kalau flag ini diaktifkan, artikel
   dengan skor di bawah 0.5 ditandai `SKIPPED` alih-alih `SUCCESS`.

Default-nya semua artikel tetap disimpan sebagai `SUCCESS` apapun skornya,
supaya kamu bisa filter sendiri di Excel/pandas:
```python
import pandas as pd
df = pd.read_csv("output/polusi_jakarta/kompas_polusi_jakarta.csv")
df_relevan = df[df["is_relevant"] == True]
```

Parameter relevansi bisa diatur di bagian atas `news_scraper.py`:
```python
MIN_KEYWORD_MATCH = 0.5          # ambang relevansi per-artikel
PAGE_RELEVANCE_THRESHOLD = 0.3   # ambang relevansi per-halaman search
MAX_LOW_RELEVANCE_STREAK = 3     # jumlah halaman buruk berturut sebelum auto-stop
```

---

## 10. Resume / Checkpoint

- Setiap 100 artikel, progres disimpan ke `checkpoints/checkpoint_<keyword>.json`.
- Kalau proses terhenti (Ctrl+C, listrik mati, koneksi putus, dll), **jalankan
  ulang perintah yang sama persis** — scraper otomatis mendeteksi checkpoint
  dan melanjutkan dari artikel yang belum selesai, tanpa mengulang dari awal.
- Untuk memulai ulang dari nol, hapus file checkpoint terkait:
  ```bash
  rm checkpoints/checkpoint_polusi_jakarta.json
  ```

---

## 11. Multi-Keyword

Beberapa URL pencarian bisa dijalankan sekaligus dalam satu perintah:

```bash
python news_scraper.py \
  "https://search.kompas.com/search?q=polusi+udara+jakarta" \
  "https://search.kompas.com/search?q=ispa+polusi+jakarta" \
  "https://search.kompas.com/search?q=kerugian+ekonomi+polusi+jakarta" \
  --max-articles 300
```

Setiap keyword akan diproses berurutan dan menghasilkan output terpisah di
folder masing-masing (`output/polusi_udara_jakarta/`, `output/ispa_polusi_jakarta/`, dst).

---

## 12. Menambah Media Lain

Scraper ini menggunakan arsitektur parser per-media (`BaseNewsParser`),
sehingga menambah media baru (Detik, Tempo, CNN Indonesia, Antara, dll)
tidak perlu mengubah kode utama:

```python
class DetikParser(BaseNewsParser):
    name = "Detik"

    def build_page_url(self, base_search_url, page):
        ...

    def detect_total_pages(self, first_page_soup):
        ...

    def extract_article_items(self, soup):
        ...  # return [{"url": ..., "title": ...}, ...]

    def is_search_page_empty(self, soup):
        ...

    def parse_article(self, url, soup):
        ...  # return objek Article

# Daftarkan di registry
PARSER_REGISTRY["detik.com"] = DetikParser
```

Setelah didaftarkan, scraper otomatis memilih parser yang sesuai berdasarkan
domain URL pencarian yang kamu berikan.

---

## 13. Troubleshooting

| Masalah | Penyebab & Solusi |
|---|---|
| `ModuleNotFoundError` | Dependency belum terinstall / venv belum aktif → `pip install -r requirements.txt` |
| Banyak status `BLOCKED` | Situs mendeteksi scraping terlalu cepat → naikkan `delay_min`/`delay_max` di config, jangan pakai `--fast` |
| Banyak status `FAILED` | Masalah koneksi internet, atau situs sedang down → cek `logs/*.log` untuk detail error |
| Hasil halaman belakang tidak relevan | Sudah ditangani otomatis (lihat [bagian 9](#9-filter-relevansi)); bisa juga pakai `--max-pages` untuk membatasi manual |
| Excel gagal tersimpan | Pastikan `pandas` dan `openpyxl` terinstall: `pip install pandas openpyxl` |
| Proses lambat untuk ribuan artikel | Wajar — pantau progress bar + ETA di terminal; bisa naikkan `--workers` (risiko diblokir situs juga naik) |
| Field kosong (author/editor/tags dll) | Beberapa artikel memang tidak mencantumkan info tsb, atau struktur HTML artikel tersebut sedikit berbeda dari template umum Kompas |
| Struktur HTML Kompas berubah | Selector di class `KompasParser` (fungsi `extract_article_items` dan `parse_article`) mungkin perlu disesuaikan — cek `logs/*.log` untuk tahu bagian mana yang gagal diparsing |

Selalu cek file di `logs/` untuk detail penyebab kegagalan artikel tertentu —
log berisi jauh lebih banyak informasi dibanding yang ditampilkan di terminal.

---

## 14. Batasan & Etika Scraping

- Scraper ini memakai jeda acak (`delay_min`/`delay_max`) antar request secara
  default agar tidak membebani server Kompas — jangan matikan ini kecuali
  benar-benar diperlukan.
- Gunakan data hasil scraping sesuai dengan syarat & ketentuan penggunaan
  konten Kompas.com serta hukum yang berlaku (misalnya untuk riset akademik
  atau analisis internal, bukan untuk republikasi komersial tanpa izin).
- Struktur HTML situs bisa berubah sewaktu-waktu tanpa pemberitahuan, yang
  bisa membuat sebagian data tidak terambil dengan sempurna — ini normal
  untuk scraper berbasis HTML parsing, dan sudah ditangani dengan status
  error yang jelas (`PARSE ERROR`, `EMPTY CONTENT`, dll) alih-alih membuat
  program crash.
