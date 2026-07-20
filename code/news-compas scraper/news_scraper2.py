#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
 NEWS SEARCH SCRAPER — Kompas.com (extensible ke media lain)
================================================================================
Program untuk melakukan scraping seluruh hasil pencarian berita dari
search.kompas.com (atau media lain dengan arsitektur parser class).

Fitur utama:
    - Auto pagination detection (tanpa hardcode jumlah halaman)
    - Scraping URL berita dari seluruh halaman hasil pencarian
    - Scraping isi lengkap artikel (multithreaded)
    - Deduplikasi URL
    - Retry otomatis (max 3x) dengan exponential backoff
    - Logging ke file + console
    - Progress bar informatif (tqdm) + status per-artikel
    - Checkpoint & resume otomatis setiap N artikel
    - Statistik live & laporan akhir
    - Output ke CSV & Excel (folder output/)
    - Arsitektur parser per-media (mudah ditambah: Detik, Tempo, CNN, Antara, dst)

Cara pakai cepat:
    python news_scraper.py "https://search.kompas.com/search?q=polusi+jakarta"

Atau import sebagai modul:
    from news_scraper import run_scraper
    run_scraper("https://search.kompas.com/search?q=polusi+jakarta")

Dependencies:
    pip install requests beautifulsoup4 pandas openpyxl tqdm
================================================================================
"""

import os
import re
import csv
import json
import time
import random
import logging
import argparse
from datetime import datetime, timedelta
from urllib.parse import urlparse, urljoin, parse_qs, urlencode, urlunparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, asdict, field
from typing import Optional, List, Dict, Any

import requests
from bs4 import BeautifulSoup
from tqdm import tqdm

try:
    import pandas as pd
except ImportError:
    pd = None


# ==============================================================================
# KONFIGURASI GLOBAL
# ==============================================================================

OUTPUT_DIR = "output"
CHECKPOINT_DIR = "checkpoints"
LOG_DIR = "logs"

REQUEST_TIMEOUT = 15            # detik
MAX_RETRIES = 3                 # jumlah retry maksimal per request
RETRY_BACKOFF_BASE = 2          # detik, dikali percobaan ke-n (exponential-ish)
DELAY_MIN = 1.0                 # jeda acak minimum antar request (detik)
DELAY_MAX = 3.0                 # jeda acak maksimum antar request (detik)
MAX_WORKERS = 8                 # jumlah thread untuk scraping artikel paralel
CHECKPOINT_EVERY = 100          # simpan checkpoint setiap N artikel
STATS_PRINT_EVERY = 20          # tampilkan statistik live setiap N artikel

# --- Konfigurasi filter relevansi (Opsi A + C) ---
MIN_KEYWORD_MATCH = 0.5         # proporsi minimum kata kunci yang harus cocok
                                 # di judul+isi agar artikel dianggap relevan (0.0-1.0)
PAGE_RELEVANCE_THRESHOLD = 0.3  # rata-rata skor relevansi judul di 1 halaman search
                                 # di bawah ini dianggap "halaman sudah tidak relevan"
MAX_LOW_RELEVANCE_STREAK = 3    # auto-stop pagination setelah N halaman berturut-turut
                                 # rata-rata relevansinya di bawah PAGE_RELEVANCE_THRESHOLD
STOPWORDS_ID = {
    "yang", "di", "ke", "dari", "dan", "atau", "dengan", "untuk", "pada",
    "adalah", "ini", "itu", "juga", "akan", "telah", "sudah", "para", "tersebut",
    "oleh", "sebagai", "dalam", "karena", "saat", "agar", "bisa", "dapat",
}


# ==============================================================================
# KONFIGURASI RUNTIME (bisa di-override via CLI atau file config.json/.yaml)
# ==============================================================================

@dataclass
class ScraperConfig:
    """
    Semua parameter yang bisa diatur pengguna tanpa mengubah source code.
    Bisa diisi lewat argumen CLI (--max-pages, --workers, dst) atau file
    config.json / config.yaml (lihat load_config()).
    """
    max_pages: Optional[int] = None       # None = scrape semua halaman (default lama)
    max_articles: Optional[int] = None    # None = scrape semua artikel (default lama)
    start_date: Optional[str] = None      # format "YYYY-MM-DD", filter artikel >= tanggal ini
    end_date: Optional[str] = None        # format "YYYY-MM-DD", filter artikel <= tanggal ini
    max_workers: int = MAX_WORKERS
    delay_min: float = DELAY_MIN
    delay_max: float = DELAY_MAX
    max_retries: int = MAX_RETRIES
    drop_irrelevant: bool = False
    output_dir: str = OUTPUT_DIR
    checkpoint_dir: str = CHECKPOINT_DIR
    export_json: bool = False             # bonus: simpan juga ke .json/.jsonl
    output_subfolder_per_keyword: bool = True  # output/<keyword>/articles.csv, dst


def load_config(path: str) -> Dict[str, Any]:
    """
    Muat konfigurasi dari file .json atau .yaml/.yml.
    Return dict kosong jika file tidak ada / gagal dibaca (tidak menghentikan program).
    """
    if not path or not os.path.exists(path):
        return {}
    try:
        if path.endswith((".yaml", ".yml")):
            try:
                import yaml  # opsional, hanya dibutuhkan jika pakai config .yaml
            except ImportError:
                print("PyYAML belum terinstall (pip install pyyaml) untuk membaca file .yaml. "
                      "Melewati file config, memakai default/CLI.")
                return {}
            with open(path, "r", encoding="utf-8") as f:
                return yaml.safe_load(f) or {}
        else:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f) or {}
    except Exception as e:
        print(f"Gagal membaca file config '{path}': {e}. Memakai default/CLI.")
        return {}


def build_config(cli_args: Optional[argparse.Namespace] = None,
                  config_file_dict: Optional[Dict[str, Any]] = None) -> ScraperConfig:
    """
    Gabungkan default -> config file -> argumen CLI (urutan prioritas:
    CLI menang atas config file, config file menang atas default).
    """
    cfg = ScraperConfig()
    config_file_dict = config_file_dict or {}

    # 1. Timpa dengan isi file config
    for key, value in config_file_dict.items():
        if hasattr(cfg, key) and value is not None:
            setattr(cfg, key, value)

    # 2. Timpa dengan argumen CLI (kalau ada & bukan None)
    if cli_args is not None:
        for key in vars(cfg).keys():
            cli_val = getattr(cli_args, key, None)
            if cli_val is not None:
                setattr(cfg, key, cli_val)

    return cfg

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 "
    "(KHTML, like Gecko) Version/17.4 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36",
]


# ==============================================================================
# LOGGING SETUP
# ==============================================================================

def setup_logging(keyword_slug: str) -> logging.Logger:
    """Menyiapkan logger yang menulis ke file (.log) sekaligus console."""
    os.makedirs(LOG_DIR, exist_ok=True)
    log_file = os.path.join(LOG_DIR, f"scrape_{keyword_slug}.log")

    logger = logging.getLogger("news_scraper")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()

    fmt = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | %(message)s", datefmt="%H:%M:%S"
    )

    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(fmt)

    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.WARNING)  # console tetap bersih, detail ke file
    console_handler.setFormatter(fmt)

    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    return logger


# ==============================================================================
# DATA MODEL
# ==============================================================================

@dataclass
class Article:
    """Struktur data satu artikel berita."""
    title: Optional[str] = None
    published_date: Optional[str] = None
    summary: Optional[str] = None
    content: Optional[str] = None
    url: Optional[str] = None
    channel: Optional[str] = None
    author: Optional[str] = None
    editor: Optional[str] = None
    location: Optional[str] = None
    tags: Optional[str] = None
    source_media: Optional[str] = None
    status: Optional[str] = None  # SUCCESS / FAILED / INVALID / EMPTY CONTENT / dst
    relevance_score: Optional[float] = None  # 0.0 - 1.0, proporsi kata kunci yang cocok
    is_relevant: Optional[bool] = None       # True/False berdasarkan MIN_KEYWORD_MATCH
    search_keyword: Optional[str] = None     # kata kunci pencarian asal artikel ini
    search_url: Optional[str] = None         # URL pencarian asal
    page_number: Optional[int] = None        # artikel ditemukan di halaman search ke berapa
    position: Optional[int] = None           # urutan artikel di halaman tsb (1-based)
    scraped_time: Optional[str] = None       # timestamp saat artikel selesai di-scrape


# ==============================================================================
# STATUS KONSTAN
# ==============================================================================

class Status:
    SUCCESS = "SUCCESS"
    FAILED = "FAILED"
    RETRYING = "RETRYING"
    INVALID = "INVALID"
    DUPLICATE = "DUPLICATE"
    SKIPPED = "SKIPPED"
    PARSE_ERROR = "PARSE ERROR"
    EMPTY_CONTENT = "EMPTY CONTENT"
    BLOCKED = "BLOCKED"


# ==============================================================================
# HTTP SESSION HELPER (dengan retry, backoff, random UA & delay)
# ==============================================================================

class HttpClient:
    """Wrapper requests.Session dengan retry otomatis, delay acak, dan UA acak."""

    def __init__(self, logger: logging.Logger, max_retries: int = MAX_RETRIES,
                 delay_min: float = DELAY_MIN, delay_max: float = DELAY_MAX):
        self.session = requests.Session()
        self.session.headers.update({
            "Accept-Language": "id-ID,id;q=0.9,en-US;q=0.8,en;q=0.7",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        })
        # Connection pooling
        adapter = requests.adapters.HTTPAdapter(pool_connections=20, pool_maxsize=20)
        self.session.mount("http://", adapter)
        self.session.mount("https://", adapter)

        self.max_retries = max_retries
        self.delay_min = delay_min
        self.delay_max = delay_max
        self.logger = logger

    def get(self, url: str, timeout: int = REQUEST_TIMEOUT):
        """
        GET request dengan retry otomatis (max N kali), backoff, dan
        indikasi status pemblokiran (403/429).

        Return: (response_or_None, status_string, retry_count)
        """
        last_exc = None
        for attempt in range(1, self.max_retries + 1):
            try:
                headers = {"User-Agent": random.choice(USER_AGENTS)}
                resp = self.session.get(url, headers=headers, timeout=timeout)

                if resp.status_code == 404:
                    return None, Status.INVALID, attempt
                if resp.status_code in (403, 429):
                    self.logger.warning(f"Blocked ({resp.status_code}) at {url}, attempt {attempt}")
                    if attempt < self.max_retries:
                        time.sleep(RETRY_BACKOFF_BASE * attempt + random.uniform(0, 1))
                        continue
                    return None, Status.BLOCKED, attempt
                if resp.status_code >= 500:
                    raise requests.exceptions.HTTPError(f"Server error {resp.status_code}")

                resp.raise_for_status()
                # Sopan ke server: jeda acak antar request
                time.sleep(random.uniform(self.delay_min, self.delay_max))
                return resp, Status.SUCCESS, attempt

            except (requests.exceptions.Timeout,
                    requests.exceptions.ConnectionError,
                    requests.exceptions.HTTPError) as e:
                last_exc = e
                self.logger.warning(f"Request failed ({e}) at {url}, attempt {attempt}/{self.max_retries}")
                if attempt < self.max_retries:
                    time.sleep(RETRY_BACKOFF_BASE * attempt + random.uniform(0, 1))
                    continue

        self.logger.error(f"Failed after {self.max_retries} attempts: {url} ({last_exc})")
        return None, Status.FAILED, self.max_retries


# ==============================================================================
# BASE PARSER — arsitektur extensible per-media
# ==============================================================================

class BaseNewsParser:
    """
    Kelas dasar untuk parser media berita.
    Untuk menambah media baru (Detik, Tempo, CNN Indonesia, Antara, dll),
    buat subclass baru dan override method-method di bawah ini.
    """

    name = "base"

    def __init__(self, http_client: HttpClient, logger: logging.Logger):
        self.http = http_client
        self.logger = logger

    # ---- Pencarian & pagination ----------------------------------------
    def build_page_url(self, base_search_url: str, page: int) -> str:
        raise NotImplementedError

    def detect_total_pages(self, first_page_soup: BeautifulSoup) -> Optional[int]:
        """Return total halaman jika bisa dideteksi dari elemen pagination, else None."""
        raise NotImplementedError

    def extract_article_links(self, soup: BeautifulSoup) -> List[str]:
        raise NotImplementedError

    def extract_article_items(self, soup: BeautifulSoup) -> List[Dict[str, str]]:
        """
        Return list of {"url": ..., "title": ...} dari halaman search.
        Judul di sini dipakai untuk estimasi relevansi halaman (Opsi A+C)
        sebelum artikel benar-benar dibuka satu-satu.
        Default: reuse extract_article_links tanpa judul (title kosong).
        """
        return [{"url": u, "title": ""} for u in self.extract_article_links(soup)]

    def is_search_page_empty(self, soup: BeautifulSoup) -> bool:
        raise NotImplementedError

    # ---- Artikel ----------------------------------------------------------
    def parse_article(self, url: str, soup: BeautifulSoup) -> Article:
        raise NotImplementedError


# ==============================================================================
# PARSER: KOMPAS.COM
# ==============================================================================

class KompasParser(BaseNewsParser):
    """Parser khusus untuk search.kompas.com dan artikel di kompas.com."""

    name = "Kompas"

    def build_page_url(self, base_search_url: str, page: int) -> str:
        """Menambahkan/mengganti parameter 'page' pada URL pencarian."""
        parsed = urlparse(base_search_url)
        query = parse_qs(parsed.query)
        query["page"] = [str(page)]
        new_query = urlencode(query, doseq=True)
        return urlunparse(parsed._replace(query=new_query))

    def detect_total_pages(self, first_page_soup: BeautifulSoup) -> Optional[int]:
        """
        Coba deteksi total halaman dari elemen pagination di halaman search
        Kompas. Jika tidak ditemukan, return None (fallback ke mode
        "scan sampai kosong").
        """
        # Kompas biasanya punya elemen seperti <div class="paging__wrap"> atau
        # link "page=N" terakhir. Kita cari semua angka pada href yang
        # mengandung "page=".
        page_numbers = []
        for a in first_page_soup.find_all("a", href=True):
            href = a["href"]
            m = re.search(r"[?&]page=(\d+)", href)
            if m:
                page_numbers.append(int(m.group(1)))
        # Coba juga cari teks "Halaman X dari Y" jika ada
        text_all = first_page_soup.get_text(" ", strip=True)
        m2 = re.search(r"dari\s+(\d+)\s*halaman", text_all, re.IGNORECASE)
        if m2:
            page_numbers.append(int(m2.group(1)))

        if page_numbers:
            return max(page_numbers)
        return None

    def is_search_page_empty(self, soup: BeautifulSoup) -> bool:
        """True jika halaman search tidak mengandung artikel sama sekali."""
        links = self.extract_article_links(soup)
        return len(links) == 0

    def extract_article_links(self, soup: BeautifulSoup) -> List[str]:
        """
        Ekstrak semua link artikel dari halaman hasil pencarian Kompas.
        Struktur umum: <div class="articleItem"> ... <a class="article-link" href="...">
        Kita gunakan pendekatan defensif: cari semua <a> yang href-nya mengarah
        ke domain kompas.com dan mengandung pola artikel (biasanya diakhiri
        dengan slug + tidak berupa halaman kategori/statis).
        """
        links = []
        seen = set()

        candidates = soup.select("a.article-link") or soup.select(".articleItem a") \
            or soup.select("a[href*='kompas.com/']")

        for a in candidates:
            href = a.get("href", "").strip()
            if not href:
                continue
            href = href.split("#")[0]
            if not href.startswith("http"):
                href = urljoin("https://www.kompas.com", href)

            # Filter: hanya URL artikel kompas.com (biasanya punya format
            # https://www.kompas.com/.../tahun/bulan/tanggal/waktu/judul-slug)
            parsed = urlparse(href)
            if "kompas.com" not in parsed.netloc:
                continue
            if not re.search(r"/\d{2,4}/\d{1,2}/\d{1,2}/", parsed.path) and \
               "read" not in parsed.path.lower():
                continue

            if href not in seen:
                seen.add(href)
                links.append(href)

        return links

    def extract_article_items(self, soup: BeautifulSoup) -> List[Dict[str, str]]:
        """
        Ambil pasangan {url, title} dari halaman search Kompas. Judul dipakai
        untuk estimasi relevansi halaman sebelum artikel dibuka (Opsi A+C).
        """
        items = []
        seen = set()

        candidates = soup.select("a.article-link") or soup.select(".articleItem a") \
            or soup.select("a[href*='kompas.com/']")

        for a in candidates:
            href = a.get("href", "").strip().split("#")[0]
            if not href:
                continue
            if not href.startswith("http"):
                href = urljoin("https://www.kompas.com", href)

            parsed = urlparse(href)
            if "kompas.com" not in parsed.netloc:
                continue
            if not re.search(r"/\d{2,4}/\d{1,2}/\d{1,2}/", parsed.path) and \
               "read" not in parsed.path.lower():
                continue
            if href in seen:
                continue
            seen.add(href)

            # Judul biasanya ada di teks <a> itu sendiri, atau di elemen
            # heading terdekat (h2/h3) di dalam parent container.
            title = a.get_text(strip=True)
            if not title:
                parent = a.find_parent(["div", "li"])
                heading = parent.find(["h2", "h3", "h4"]) if parent else None
                title = heading.get_text(strip=True) if heading else ""

            items.append({"url": href, "title": title})

        return items

    def parse_article(self, url: str, soup: BeautifulSoup) -> Article:
        """Ekstraksi detail artikel dari halaman artikel Kompas."""
        article = Article(url=url, source_media=self.name)

        # --- Judul ---
        title_tag = soup.select_one("h1.read__title") or soup.find("h1")
        article.title = title_tag.get_text(strip=True) if title_tag else None

        # --- Tanggal terbit ---
        date_tag = soup.select_one(".read__time") or soup.find(
            "meta", attrs={"name": "publishdate"}
        )
        raw_date = None
        if date_tag:
            raw_date = date_tag.get("content") if date_tag.has_attr("content") \
                else date_tag.get_text(strip=True)
        article.published_date = self._normalize_date(raw_date)

        # --- Ringkasan / deskripsi ---
        desc_tag = soup.find("meta", attrs={"name": "description"}) or \
            soup.find("meta", attrs={"property": "og:description"})
        article.summary = desc_tag.get("content", "").strip() if desc_tag else None

        # --- Isi lengkap artikel ---
        content_container = soup.select_one(".read__content") or \
            soup.select_one("div.article-content")
        if content_container:
            # Buang elemen non-konten (baca-juga, iklan, related)
            for junk in content_container.select(
                ".baca-juga, .adsense, .ads, script, style, .widget, .inline-related-wrap"
            ):
                junk.decompose()
            paragraphs = [p.get_text(" ", strip=True) for p in content_container.find_all("p")]
            content_text = "\n".join(p for p in paragraphs if p)
            article.content = content_text if content_text else None
        else:
            article.content = None

        # --- Kanal berita ---
        channel_tag = soup.select_one(".breadcrumb__item a") or \
            soup.find("meta", attrs={"property": "article:section"})
        if channel_tag:
            article.channel = channel_tag.get("content") if channel_tag.has_attr("content") \
                else channel_tag.get_text(strip=True)
        else:
            # fallback: coba ambil dari path URL, biasanya /channel/...
            path_parts = urlparse(url).path.strip("/").split("/")
            article.channel = path_parts[0] if path_parts else None

        # --- Penulis ---
        author_tag = soup.select_one(".credit-title-name") or \
            soup.select_one(".read__author")
        article.author = author_tag.get_text(strip=True) if author_tag else None

        # --- Editor ---
        editor_tag = soup.select_one(".editor .credit-title-name")
        if not editor_tag:
            editor_text_match = re.search(r"Editor\s*:?\s*([A-Za-z .]+)", soup.get_text())
            article.editor = editor_text_match.group(1).strip() if editor_text_match else None
        else:
            article.editor = editor_tag.get_text(strip=True)

        # --- Lokasi (biasanya di awal paragraf pertama: "JAKARTA, KOMPAS.com -") ---
        location = None
        if article.content:
            loc_match = re.match(r"^([A-Z][A-Za-z.\s]{2,30}),\s*KOMPAS\.com", article.content)
            if loc_match:
                location = loc_match.group(1).strip()
        article.location = location

        # --- Tag berita ---
        tag_elements = soup.select(".tag__article__link, .tag__link, a[href*='/tag/']")
        tags = list({t.get_text(strip=True) for t in tag_elements if t.get_text(strip=True)})
        article.tags = ", ".join(tags) if tags else None

        return article

    @staticmethod
    def _normalize_date(raw: Optional[str]) -> Optional[str]:
        """Normalisasi berbagai format tanggal Kompas ke YYYY-MM-DD HH:MM:SS."""
        if not raw:
            return None
        raw = raw.strip()

        # Format ISO langsung (meta content)
        try:
            dt = datetime.fromisoformat(raw.replace("Z", "+00:00"))
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        except ValueError:
            pass

        # Format umum Kompas: "21/07/2025, 14:30 WIB"
        m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4}),?\s*(\d{1,2}):(\d{2})", raw)
        if m:
            day, month, year, hh, mm = m.groups()
            try:
                dt = datetime(int(year), int(month), int(day), int(hh), int(mm))
                return dt.strftime("%Y-%m-%d %H:%M:%S")
            except ValueError:
                pass

        # Format: "Senin, 21 Juli 2025 | 14:30 WIB"
        bulan_map = {
            "januari": 1, "februari": 2, "maret": 3, "april": 4, "mei": 5, "juni": 6,
            "juli": 7, "agustus": 8, "september": 9, "oktober": 10,
            "november": 11, "desember": 12,
        }
        m2 = re.search(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4}).*?(\d{1,2}):(\d{2})", raw)
        if m2:
            day, bulan_str, year, hh, mm = m2.groups()
            month = bulan_map.get(bulan_str.lower())
            if month:
                try:
                    dt = datetime(int(year), month, int(day), int(hh), int(mm))
                    return dt.strftime("%Y-%m-%d %H:%M:%S")
                except ValueError:
                    pass

        return raw  # fallback: kembalikan mentah jika tak bisa diparse


# Registry parser per media — tambahkan parser baru di sini untuk memperluas
# ke media lain (Detik, Tempo, CNN Indonesia, Antara, dst).
PARSER_REGISTRY = {
    "kompas.com": KompasParser,
}


def get_parser_for_url(url: str, http_client: HttpClient, logger: logging.Logger) -> BaseNewsParser:
    """Memilih parser yang sesuai berdasarkan domain URL pencarian."""
    domain = urlparse(url).netloc.lower()
    for key, parser_cls in PARSER_REGISTRY.items():
        if key in domain:
            return parser_cls(http_client, logger)
    # Default fallback ke Kompas parser jika domain tidak dikenali eksplisit
    logger.warning(f"Domain '{domain}' tidak dikenali secara eksplisit, menggunakan KompasParser sebagai default.")
    return KompasParser(http_client, logger)


# ==============================================================================
# STATISTIK RUNTIME
# ==============================================================================

@dataclass
class ScrapeStats:
    total_search_pages: int = 0
    total_urls_found: int = 0
    unique_urls: int = 0
    duplicate_urls: int = 0

    processed: int = 0
    success: int = 0
    failed: int = 0
    retry: int = 0
    duplicate: int = 0
    invalid: int = 0
    skipped: int = 0
    parse_error: int = 0
    empty_content: int = 0
    blocked: int = 0

    start_time: float = field(default_factory=time.time)

    def elapsed(self) -> str:
        return str(timedelta(seconds=int(time.time() - self.start_time)))

    def eta(self, total: int) -> str:
        if self.processed == 0:
            return "N/A"
        rate = (time.time() - self.start_time) / self.processed
        remaining = total - self.processed
        return str(timedelta(seconds=int(rate * remaining)))

    def speed(self) -> float:
        elapsed_s = time.time() - self.start_time
        return self.processed / elapsed_s if elapsed_s > 0 else 0.0

    def print_live(self):
        print(
            "\n=========================================\n"
            f"Processed : {self.processed}\n"
            f"Success   : {self.success}\n"
            f"Failed    : {self.failed}\n"
            f"Retry     : {self.retry}\n"
            f"Duplicate : {self.duplicate}\n"
            f"Invalid   : {self.invalid}\n"
            f"Skipped   : {self.skipped} (tidak relevan)\n"
            f"Elapsed   : {self.elapsed()}\n"
            "=========================================\n"
        )


# ==============================================================================
# RELEVANSI KEYWORD (Opsi A + C)
# ==============================================================================

def tokenize_keyword(keyword: str) -> List[str]:
    """Pecah keyword pencarian jadi token kata bermakna (buang stopword & kata < 3 huruf)."""
    words = re.findall(r"[a-zA-Z0-9]+", keyword.lower())
    return [w for w in words if len(w) >= 3 and w not in STOPWORDS_ID] or words


def compute_relevance(keyword_tokens: List[str], *texts: Optional[str]) -> float:
    """
    Hitung skor relevansi (0.0 - 1.0) = proporsi token keyword yang muncul
    di gabungan teks yang diberikan (judul, isi, dll).
    """
    if not keyword_tokens:
        return 1.0  # tidak ada keyword valid untuk dicek, anggap lolos

    combined = " ".join(t for t in texts if t).lower()
    if not combined:
        return 0.0

    matched = sum(1 for tok in keyword_tokens if tok in combined)
    return matched / len(keyword_tokens)


def estimate_page_relevance(link_items: List[Dict[str, str]], keyword_tokens: List[str]) -> float:
    """
    Estimasi rata-rata relevansi 1 halaman search berdasarkan teks judul
    yang tampil di hasil pencarian (sebelum artikel dibuka satu-satu).
    Dipakai untuk auto-stop pagination lebih awal & efisien.
    """
    if not link_items:
        return 0.0
    scores = [compute_relevance(keyword_tokens, item.get("title", "")) for item in link_items]
    return sum(scores) / len(scores)


# ==============================================================================
# TAHAP 1: MENGUMPULKAN HALAMAN PENCARIAN & LINK ARTIKEL
# ==============================================================================

def get_search_pages(search_url: str, parser: BaseNewsParser,
                      http: HttpClient, logger: logging.Logger,
                      stats: ScrapeStats, keyword_tokens: List[str],
                      max_pages: Optional[int] = None,
                      max_empty_streak: int = 3) -> List[Dict[str, Any]]:
    """
    Mengunjungi halaman hasil pencarian secara otomatis.
    Strategi:
        1. Ambil halaman pertama, coba deteksi total halaman dari pagination
           (dipakai juga untuk menampilkan estimasi jumlah artikel di awal).
        2. Jika total halaman terdeteksi -> loop sampai halaman tsb (atau
           sampai max_pages jika diset lebih kecil).
        3. Jika tidak terdeteksi -> loop terus sampai N halaman berturut-turut
           kosong, atau sampai max_pages tercapai.
        4. (Opsi A+C) Auto-stop lebih awal jika rata-rata relevansi judul di
           halaman search sudah anjlok selama MAX_LOW_RELEVANCE_STREAK halaman
           berturut-turut.

    Args:
        max_pages: batas jumlah halaman yang diambil. None = ambil semua
            (perilaku default/lama). Berguna untuk testing cepat atau
            scraping parsial (mis. --max-pages 10).

    Return: list of {"page_number": int, "soup": BeautifulSoup}
    """
    print("Collecting search pages...")
    pages_data = []
    empty_streak = 0
    low_relevance_streak = 0

    def _check_relevance_and_log(page_num: int, soup: BeautifulSoup) -> bool:
        nonlocal low_relevance_streak
        items = parser.extract_article_items(soup)
        avg_rel = estimate_page_relevance(items, keyword_tokens)
        if avg_rel < PAGE_RELEVANCE_THRESHOLD:
            low_relevance_streak += 1
            logger.info(
                f"Halaman {page_num}: rata-rata relevansi judul {avg_rel:.2f} "
                f"(di bawah threshold {PAGE_RELEVANCE_THRESHOLD}), streak={low_relevance_streak}"
            )
        else:
            low_relevance_streak = 0
        if low_relevance_streak >= MAX_LOW_RELEVANCE_STREAK:
            logger.warning(f"Auto-stop pagination di halaman {page_num}: relevansi rendah berturut-turut.")
            print(f"\n[Auto-stop] Halaman terakhir terdeteksi tidak relevan. Pagination dihentikan.\n")
            return True
        return False

    # Ambil halaman pertama dulu untuk mendeteksi total halaman
    first_url = parser.build_page_url(search_url, 1)
    resp, status, _ = http.get(first_url)
    if resp is None:
        logger.error(f"Gagal mengambil halaman pencarian pertama: {first_url} ({status})")
        return pages_data

    first_soup = BeautifulSoup(resp.text, "html.parser")
    pages_data.append({"page_number": 1, "soup": first_soup})
    total_pages_hint = parser.detect_total_pages(first_soup)
    stats.total_search_pages = 1
    _check_relevance_and_log(1, first_soup)

    # --- Estimasi jumlah artikel di awal (item 10 dari saran reviewer) ---
    first_page_items = parser.extract_article_items(first_soup)
    if total_pages_hint:
        estimated_total = total_pages_hint * max(len(first_page_items), 1)
        print(f"Estimated pages   : {total_pages_hint}")
        print(f"Estimated articles: ~{estimated_total} (kasar, berdasarkan {len(first_page_items)} artikel/halaman)\n")
    else:
        print("Estimated pages   : tidak diketahui pasti (mode auto-detect)\n")

    # Batas efektif halaman: min(total_pages_hint, max_pages) jika keduanya ada
    effective_limit = total_pages_hint
    if max_pages is not None:
        effective_limit = max_pages if effective_limit is None else min(effective_limit, max_pages)
        print(f"[Config] max_pages diset ke {max_pages}, pagination dibatasi.\n")

    if effective_limit:
        pbar = tqdm(range(2, effective_limit + 1), desc="Page", unit="page")
        print(f"Page 1/{effective_limit}")
        for page in pbar:
            pbar.set_description(f"Page {page}/{effective_limit}")
            page_url = parser.build_page_url(search_url, page)
            resp, status, _ = http.get(page_url)
            if resp is None:
                logger.warning(f"Skip halaman {page}: gagal diambil ({status})")
                continue
            soup = BeautifulSoup(resp.text, "html.parser")
            if parser.is_search_page_empty(soup):
                logger.info(f"Halaman {page} kosong, menghentikan pagination.")
                break
            pages_data.append({"page_number": page, "soup": soup})
            stats.total_search_pages += 1

            if _check_relevance_and_log(page, soup):
                break
    else:
        # Mode fallback: scan terus sampai beberapa halaman kosong berturut-turut
        # atau sampai max_pages (jika diset tapi total tidak terdeteksi)
        logger.info("Total halaman tidak terdeteksi, menggunakan mode scan-until-empty.")
        page = 2
        print("Page 1/? (auto-detect)")
        with tqdm(desc="Page", unit="page") as pbar:
            pbar.update(1)
            while True:
                if max_pages is not None and page > max_pages:
                    logger.info(f"max_pages={max_pages} tercapai, menghentikan pagination.")
                    break
                page_url = parser.build_page_url(search_url, page)
                resp, status, _ = http.get(page_url)
                if resp is None:
                    empty_streak += 1
                    logger.warning(f"Halaman {page} gagal diambil ({status}), streak={empty_streak}")
                    if empty_streak >= max_empty_streak:
                        break
                    page += 1
                    continue

                soup = BeautifulSoup(resp.text, "html.parser")
                if parser.is_search_page_empty(soup):
                    empty_streak += 1
                    logger.info(f"Halaman {page} kosong, streak={empty_streak}")
                    if empty_streak >= max_empty_streak:
                        break
                else:
                    empty_streak = 0
                    pages_data.append({"page_number": page, "soup": soup})
                    stats.total_search_pages += 1
                    pbar.update(1)
                    pbar.set_description(f"Page {page}")

                    if _check_relevance_and_log(page, soup):
                        break

                page += 1

    return pages_data


def get_article_links(pages_data: List[Dict[str, Any]], parser: BaseNewsParser,
                       stats: ScrapeStats) -> List[Dict[str, Any]]:
    """
    Mengumpulkan seluruh URL artikel unik dari daftar halaman search, sekaligus
    menyimpan metadata posisi (page_number & position) untuk tiap URL —
    berguna untuk analisis "urutan kemunculan di hasil pencarian" nantinya.

    Return: list of {"url", "page_number", "position"}
    """
    print("\nCollecting article URLs...")
    all_items = []
    seen = set()
    duplicate_count = 0

    for entry in tqdm(pages_data, desc="Extracting links", unit="page"):
        page_number = entry["page_number"]
        soup = entry["soup"]
        items = parser.extract_article_items(soup)
        stats.total_urls_found += len(items)

        page_found, page_unique, page_dup = len(items), 0, 0
        for position, item in enumerate(items, 1):
            url = item["url"]
            if url in seen:
                duplicate_count += 1
                page_dup += 1
                continue
            seen.add(url)
            page_unique += 1
            all_items.append({"url": url, "page_number": page_number, "position": position})

        print(f"Page {page_number}: found={page_found}, unique={page_unique}, duplicate={page_dup}, "
              f"running_total={len(all_items)}")

    stats.unique_urls = len(all_items)
    stats.duplicate_urls = duplicate_count

    print(f"\nFound     : {stats.total_urls_found} URLs")
    print(f"Unique    : {stats.unique_urls} URLs")
    print(f"Duplicate : {stats.duplicate_urls} URLs\n")

    return all_items


# ==============================================================================
# TAHAP 2: SCRAPING ARTIKEL
# ==============================================================================

def _parse_date_only(date_str: Optional[str]) -> Optional[datetime]:
    """Ambil bagian tanggal (tanpa jam) dari string 'YYYY-MM-DD HH:MM:SS' atau 'YYYY-MM-DD'."""
    if not date_str:
        return None
    try:
        return datetime.strptime(date_str[:10], "%Y-%m-%d")
    except ValueError:
        return None


def scrape_article(item: Dict[str, Any], parser: BaseNewsParser, http: HttpClient,
                    logger: logging.Logger, seen_urls: set,
                    keyword_tokens: List[str], drop_irrelevant: bool = False,
                    search_keyword: Optional[str] = None, search_url: Optional[str] = None,
                    start_date: Optional[datetime] = None,
                    end_date: Optional[datetime] = None) -> Article:
    """
    Scrape satu artikel: buka URL, parse konten, hitung relevansi terhadap
    keyword (Opsi A+C), filter tanggal (jika diset), dan tentukan status akhir.
    Fungsi ini aman dipanggil dari banyak thread sekaligus.

    Args:
        item: dict {"url", "page_number", "position"} dari get_article_links().
        drop_irrelevant: jika True, artikel yang relevansinya di bawah
            MIN_KEYWORD_MATCH akan ditandai status SKIPPED.
        start_date / end_date: jika diset, artikel di luar rentang tanggal
            ini ditandai status SKIPPED (tanggal terbit tidak diketahui
            dianggap lolos filter, karena tidak bisa dipastikan salah).
    """
    url = item["url"]

    if url in seen_urls:
        return Article(url=url, status=Status.DUPLICATE)

    try:
        resp, status, attempts = http.get(url)

        if status == Status.INVALID:
            return Article(url=url, status=Status.INVALID)
        if status == Status.BLOCKED:
            return Article(url=url, status=Status.BLOCKED)
        if resp is None:
            return Article(url=url, status=Status.FAILED)

        try:
            soup = BeautifulSoup(resp.text, "html.parser")
        except Exception as e:
            logger.error(f"Parse error at {url}: {e}")
            return Article(url=url, status=Status.PARSE_ERROR)

        article = parser.parse_article(url, soup)

        # --- Metadata tambahan (item 11 saran reviewer) ---
        article.search_keyword = search_keyword
        article.search_url = search_url
        article.page_number = item.get("page_number")
        article.position = item.get("position")
        article.scraped_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # --- Hitung relevansi (Opsi C) ---
        article.relevance_score = round(
            compute_relevance(keyword_tokens, article.title, article.content), 3
        )
        article.is_relevant = article.relevance_score >= MIN_KEYWORD_MATCH

        if not article.content or not article.content.strip():
            article.status = Status.EMPTY_CONTENT
        elif drop_irrelevant and not article.is_relevant:
            article.status = Status.SKIPPED
            logger.info(f"SKIPPED (tidak relevan, skor={article.relevance_score}): {url}")
        elif (start_date or end_date):
            art_date = _parse_date_only(article.published_date)
            if art_date and ((start_date and art_date < start_date) or (end_date and art_date > end_date)):
                article.status = Status.SKIPPED
                logger.info(f"SKIPPED (di luar rentang tanggal, tanggal={article.published_date}): {url}")
            else:
                article.status = Status.SUCCESS
        else:
            article.status = Status.SUCCESS

        return article

    except Exception as e:
        logger.exception(f"Unexpected error scraping {url}: {e}")
        return Article(url=url, status=Status.FAILED)


def scrape_all_articles(items: List[Dict[str, Any]], parser: BaseNewsParser, http: HttpClient,
                         logger: logging.Logger, stats: ScrapeStats,
                         checkpoint_path: str, keyword_slug: str,
                         keyword_tokens: List[str], config: "ScraperConfig",
                         search_keyword: Optional[str] = None,
                         search_url: Optional[str] = None) -> List[Article]:
    """
    Melakukan scraping seluruh artikel secara paralel menggunakan
    ThreadPoolExecutor, sambil menampilkan progress bar informatif,
    statistik live, dan checkpoint berkala.

    Menghormati config.max_articles: begitu jumlah artikel SUCCESS mencapai
    batas ini, sisa item yang belum diproses tidak lagi disubmit (item yang
    sudah terlanjur berjalan tetap diselesaikan).
    """
    print("Scraping articles...\n")

    results: List[Article] = []
    seen_urls = set()

    start_date_dt = _parse_date_only(config.start_date) if config.start_date else None
    end_date_dt = _parse_date_only(config.end_date) if config.end_date else None

    # --- Resume dari checkpoint jika ada ---
    already_done_urls = set()
    if os.path.exists(checkpoint_path):
        try:
            with open(checkpoint_path, "r", encoding="utf-8") as f:
                checkpoint_data = json.load(f)
            for entry in checkpoint_data:
                results.append(Article(**entry))
                already_done_urls.add(entry["url"])
            logger.info(f"Resume: {len(already_done_urls)} artikel sudah selesai dari checkpoint sebelumnya.")
            print(f"[Resume] {len(already_done_urls)} artikel dimuat dari checkpoint sebelumnya.\n")
        except Exception as e:
            logger.warning(f"Gagal membaca checkpoint, mulai dari awal: {e}")

    seen_urls.update(already_done_urls)
    remaining_items = [it for it in items if it["url"] not in already_done_urls]

    total = len(items)
    stats.processed = len(already_done_urls)
    success_count = 0
    for a in results:
        _increment_stat(stats, a.status)
        if a.status == Status.SUCCESS:
            success_count += 1

    # --- Terapkan max_articles: potong daftar yang akan disubmit ---
    if config.max_articles is not None and success_count >= config.max_articles:
        print(f"[Config] max_articles={config.max_articles} sudah tercapai dari checkpoint sebelumnya.\n")
        remaining_items = []
    elif config.max_articles is not None:
        # perkiraan: submit secukupnya (tidak presisi 100% karena paralel,
        # tapi mencegah over-scraping besar-besaran)
        sisa_kuota = max(config.max_articles - success_count, 0)
        remaining_items = remaining_items[: max(sisa_kuota * 2, sisa_kuota)]  # buffer untuk artikel gagal/skip
        print(f"[Config] max_articles={config.max_articles}, sisa kuota ~{sisa_kuota} artikel.\n")

    pbar = tqdm(total=total, initial=stats.processed, desc="Scraping Articles", unit="article")

    def _process(item):
        return scrape_article(item, parser, http, logger, seen_urls, keyword_tokens,
                               config.drop_irrelevant, search_keyword, search_url,
                               start_date_dt, end_date_dt)

    with ThreadPoolExecutor(max_workers=config.max_workers) as executor:
        future_to_url = {executor.submit(_process, it): it["url"] for it in remaining_items}

        for future in as_completed(future_to_url):
            url = future_to_url[future]
            try:
                article = future.result()
            except Exception as e:
                logger.exception(f"Thread error for {url}: {e}")
                article = Article(url=url, status=Status.FAILED)

            seen_urls.add(url)
            results.append(article)
            stats.processed += 1
            _increment_stat(stats, article.status)
            if article.status == Status.SUCCESS:
                success_count += 1

            # --- Tampilkan info artikel saat ini ---
            _print_article_status(stats.processed, total, article)

            pbar.update(1)

            # --- Statistik live berkala ---
            if stats.processed % STATS_PRINT_EVERY == 0:
                stats.print_live()

            # --- Checkpoint berkala ---
            if stats.processed % CHECKPOINT_EVERY == 0:
                _save_checkpoint(results, checkpoint_path, logger)

            # --- Berhenti lebih awal jika max_articles tercapai ---
            if config.max_articles is not None and success_count >= config.max_articles:
                logger.info(f"max_articles={config.max_articles} tercapai, menghentikan sisa antrian.")
                print(f"\n[Config] max_articles={config.max_articles} tercapai. Menghentikan scraping.\n")
                for f in future_to_url:
                    f.cancel()
                break

    pbar.close()
    _save_checkpoint(results, checkpoint_path, logger)  # checkpoint akhir
    return results


def _increment_stat(stats: ScrapeStats, status: Optional[str]):
    mapping = {
        Status.SUCCESS: "success",
        Status.FAILED: "failed",
        Status.RETRYING: "retry",
        Status.INVALID: "invalid",
        Status.DUPLICATE: "duplicate",
        Status.SKIPPED: "skipped",
        Status.PARSE_ERROR: "parse_error",
        Status.EMPTY_CONTENT: "empty_content",
        Status.BLOCKED: "blocked",
    }
    field_name = mapping.get(status)
    if field_name:
        setattr(stats, field_name, getattr(stats, field_name) + 1)


def _print_article_status(idx: int, total: int, article: Article):
    """Cetak blok info status artikel yang sedang diproses."""
    rel = f"{article.relevance_score:.2f}" if article.relevance_score is not None else "-"
    print(
        f"[{idx}/{total}]\n"
        f"Title     : {article.title or '(tidak tersedia)'}\n"
        f"Status    : {article.status}\n"
        f"Relevance : {rel}\n"
        f"Channel   : {article.channel or '-'}\n"
        f"Date      : {article.published_date or '-'}\n"
        f"URL       : {article.url}\n"
        "---------------------------------------------"
    )


def _save_checkpoint(results: List[Article], checkpoint_path: str, logger: logging.Logger):
    """Simpan progres saat ini ke file checkpoint JSON."""
    try:
        os.makedirs(os.path.dirname(checkpoint_path), exist_ok=True)
        with open(checkpoint_path, "w", encoding="utf-8") as f:
            json.dump([asdict(a) for a in results], f, ensure_ascii=False, indent=2)
        logger.info(f"Checkpoint disimpan: {len(results)} artikel -> {checkpoint_path}")
    except Exception as e:
        logger.error(f"Gagal menyimpan checkpoint: {e}")


# ==============================================================================
# TAHAP 3: PENYIMPANAN OUTPUT
# ==============================================================================

def save_csv(articles: List[Article], filepath: str, logger: logging.Logger):
    """Simpan hasil scraping ke file CSV."""
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    fieldnames = list(asdict(articles[0]).keys()) if articles else [f.name for f in Article.__dataclass_fields__.values()]

    try:
        with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            for a in articles:
                writer.writerow(asdict(a))
        logger.info(f"CSV tersimpan: {filepath}")
    except Exception as e:
        logger.error(f"Gagal menyimpan CSV: {e}")


def save_excel(articles: List[Article], filepath: str, logger: logging.Logger):
    """Simpan hasil scraping ke file Excel (.xlsx) menggunakan pandas + openpyxl."""
    if pd is None:
        logger.error("pandas tidak terinstall, melewati penyimpanan Excel. Jalankan: pip install pandas openpyxl")
        return
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    try:
        df = pd.DataFrame([asdict(a) for a in articles])
        df.to_excel(filepath, index=False, engine="openpyxl")
        logger.info(f"Excel tersimpan: {filepath}")
    except Exception as e:
        logger.error(f"Gagal menyimpan Excel: {e}")


def save_json(articles: List[Article], filepath: str, logger: logging.Logger, lines: bool = False):
    """
    Simpan hasil scraping ke file JSON. Jika lines=True, simpan sebagai
    JSONL (satu objek JSON per baris) — format yang umum dipakai pipeline NLP.
    """
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    try:
        if lines:
            with open(filepath, "w", encoding="utf-8") as f:
                for a in articles:
                    f.write(json.dumps(asdict(a), ensure_ascii=False) + "\n")
        else:
            with open(filepath, "w", encoding="utf-8") as f:
                json.dump([asdict(a) for a in articles], f, ensure_ascii=False, indent=2)
        logger.info(f"JSON tersimpan: {filepath}")
    except Exception as e:
        logger.error(f"Gagal menyimpan JSON: {e}")


# ==============================================================================
# UTIL
# ==============================================================================

def slugify_keyword(search_url: str) -> str:
    """Membuat slug nama file dari parameter 'q' pada URL pencarian."""
    parsed = urlparse(search_url)
    query = parse_qs(parsed.query)
    keyword = query.get("q", ["hasil_pencarian"])[0]
    slug = re.sub(r"[^a-zA-Z0-9]+", "_", keyword.strip().lower()).strip("_")
    return slug or "hasil_pencarian"


def print_final_report(stats: ScrapeStats, keyword: str, csv_path: str, xlsx_path: str,
                        config: "ScraperConfig"):
    total_runtime = stats.elapsed()
    speed = stats.speed()
    config_lines = (
        f"Max Pages   : {config.max_pages or 'semua'}\n"
        f"Max Articles: {config.max_articles or 'semua'}\n"
        f"Date Filter : {config.start_date or '-'} s/d {config.end_date or '-'}\n"
        f"Workers     : {config.max_workers}\n"
    )
    print(
        "\n=========================================\n"
        "SCRAPING FINISHED\n"
        "=========================================\n\n"
        f"Keyword             : {keyword}\n"
        f"Total Search Pages  : {stats.total_search_pages}\n"
        f"Total URLs Found    : {stats.total_urls_found}\n"
        f"Unique URLs         : {stats.unique_urls}\n\n"
        f"Successfully Scraped: {stats.success}\n"
        f"Failed              : {stats.failed}\n"
        f"Invalid             : {stats.invalid}\n"
        f"Duplicate           : {stats.duplicate}\n"
        f"Skipped             : {stats.skipped}\n\n"
        f"{config_lines}\n"
        f"Output CSV  : {csv_path}\n"
        f"Output XLSX : {xlsx_path}\n\n"
        f"Total Runtime : {total_runtime}\n"
        f"Average Speed : {speed:.2f} article/sec\n"
        "=========================================\n"
    )


# ==============================================================================
# MAIN ORCHESTRATOR
# ==============================================================================

def run_scraper(search_url: str, config: Optional[ScraperConfig] = None) -> List[Article]:
    """
    Fungsi utama untuk menjalankan seluruh pipeline scraping untuk SATU
    URL pencarian. Bisa dipanggil langsung sebagai library, atau lewat CLI.

    Args:
        config: ScraperConfig untuk mengatur max_pages, max_articles,
            start_date/end_date, max_workers, drop_irrelevant, dll.
            Jika None, dipakai ScraperConfig() default (perilaku lama:
            scrape semua halaman & semua artikel, tanpa filter).
    """
    config = config or ScraperConfig()

    keyword_slug = slugify_keyword(search_url)
    keyword = parse_qs(urlparse(search_url).query).get("q", [keyword_slug])[0]
    keyword_tokens = tokenize_keyword(keyword)

    logger = setup_logging(keyword_slug)
    logger.info(f"Mulai scraping untuk keyword: '{keyword}' | tokens={keyword_tokens} | URL: {search_url}")
    logger.info(f"Config: {asdict(config)}")

    # --- Output folder per-keyword (item 9 saran reviewer) ---
    if config.output_subfolder_per_keyword:
        base_out = os.path.join(config.output_dir, keyword_slug)
    else:
        base_out = config.output_dir
    os.makedirs(base_out, exist_ok=True)
    os.makedirs(config.checkpoint_dir, exist_ok=True)

    http = HttpClient(logger, max_retries=config.max_retries,
                       delay_min=config.delay_min, delay_max=config.delay_max)
    parser = get_parser_for_url(search_url, http, logger)
    stats = ScrapeStats()

    # --- Tahap 1: kumpulkan halaman pencarian (dengan auto-stop relevansi & max_pages) ---
    pages_data = get_search_pages(search_url, parser, http, logger, stats,
                                   keyword_tokens, max_pages=config.max_pages)
    if not pages_data:
        logger.error("Tidak ada halaman pencarian yang berhasil diambil. Proses dihentikan.")
        print("Gagal mengambil halaman pencarian sama sekali. Cek log untuk detail.")
        return []

    # --- Tahap 2: kumpulkan URL artikel (dengan metadata page_number & position) ---
    items = get_article_links(pages_data, parser, stats)
    if not items:
        logger.warning("Tidak ada URL artikel ditemukan.")
        print("Tidak ada artikel ditemukan pada hasil pencarian ini.")
        return []

    # --- Tahap 3: scraping artikel (relevansi, filter tanggal, max_articles) ---
    checkpoint_path = os.path.join(config.checkpoint_dir, f"checkpoint_{keyword_slug}.json")
    articles = scrape_all_articles(
        items, parser, http, logger, stats, checkpoint_path, keyword_slug,
        keyword_tokens, config, search_keyword=keyword, search_url=search_url
    )

    # --- Tahap 4: simpan output (CSV, Excel, opsional JSON) ---
    csv_path = os.path.join(base_out, f"kompas_{keyword_slug}.csv")
    xlsx_path = os.path.join(base_out, f"kompas_{keyword_slug}.xlsx")
    save_csv(articles, csv_path, logger)
    save_excel(articles, xlsx_path, logger)
    if config.export_json:
        json_path = os.path.join(base_out, f"kompas_{keyword_slug}.jsonl")
        save_json(articles, json_path, logger, lines=True)

    # --- Laporan akhir ---
    print_final_report(stats, keyword, csv_path, xlsx_path, config)
    n_irrelevant = sum(1 for a in articles if a.is_relevant is False)
    logger.info(f"Scraping selesai. Artikel dengan relevansi rendah (is_relevant=False): {n_irrelevant}")
    print(f"Catatan: {n_irrelevant} artikel terdeteksi relevansi rendah "
          f"(lihat kolom 'relevance_score' / 'is_relevant' di output).\n")

    return articles


def run_multi_keyword(search_urls: List[str], config: Optional[ScraperConfig] = None) -> Dict[str, List[Article]]:
    """Menjalankan scraping untuk beberapa URL pencarian (multi-keyword) sekaligus, berurutan."""
    results = {}
    for url in search_urls:
        print(f"\n\n########## MEMULAI SCRAPING: {url} ##########\n")
        results[url] = run_scraper(url, config=config)
    return results


# ==============================================================================
# CLI ENTRY POINT
# ==============================================================================

def main():
    parser_arg = argparse.ArgumentParser(
        description="Scraper hasil pencarian berita Kompas.com (dan media lain via parser class)."
    )
    parser_arg.add_argument(
        "urls", nargs="+",
        help="Satu atau lebih URL pencarian, contoh: "
             "https://search.kompas.com/search?q=polusi+jakarta"
    )
    parser_arg.add_argument(
        "--config", type=str, default=None,
        help="Path ke file config.json atau config.yaml berisi parameter default "
             "(max_pages, max_articles, start_date, end_date, max_workers, dst). "
             "Argumen CLI lain akan menimpa nilai dari file ini jika keduanya diisi."
    )
    parser_arg.add_argument(
        "--max-pages", dest="max_pages", type=int, default=None,
        help="Batasi jumlah halaman search yang diambil (default: semua halaman)."
    )
    parser_arg.add_argument(
        "--max-articles", dest="max_articles", type=int, default=None,
        help="Berhenti setelah berhasil scrape N artikel (default: semua artikel)."
    )
    parser_arg.add_argument(
        "--start-date", dest="start_date", type=str, default=None,
        help="Hanya ambil artikel dengan tanggal terbit >= tanggal ini (format YYYY-MM-DD)."
    )
    parser_arg.add_argument(
        "--end-date", dest="end_date", type=str, default=None,
        help="Hanya ambil artikel dengan tanggal terbit <= tanggal ini (format YYYY-MM-DD)."
    )
    parser_arg.add_argument(
        "--workers", dest="max_workers", type=int, default=None,
        help=f"Jumlah thread paralel untuk scraping artikel (default: {MAX_WORKERS})."
    )
    parser_arg.add_argument(
        "--drop-irrelevant", dest="drop_irrelevant", action="store_true", default=None,
        help="Tandai artikel dengan relevansi rendah (< MIN_KEYWORD_MATCH) sebagai "
             "SKIPPED, bukan SUCCESS. Default: semua artikel tetap SUCCESS, "
             "silakan filter manual lewat kolom relevance_score/is_relevant."
    )
    parser_arg.add_argument(
        "--export-json", dest="export_json", action="store_true", default=None,
        help="Simpan juga output dalam format JSONL (selain CSV & Excel)."
    )
    parser_arg.add_argument(
        "--fast", action="store_true",
        help="Mode cepat: retry=1, delay minimal, workers dinaikkan. "
             "Gunakan dengan hati-hati (risiko diblokir situs lebih tinggi)."
    )
    args = parser_arg.parse_args()

    config_file_dict = load_config(args.config) if args.config else {}
    config = build_config(cli_args=args, config_file_dict=config_file_dict)

    if args.fast:
        config.max_retries = 1
        config.delay_min = 0.1
        config.delay_max = 0.5
        config.max_workers = max(config.max_workers, 16)
        print("[Fast Mode] retry=1, delay minimal, workers dinaikkan. Gunakan dengan hati-hati.\n")

    if len(args.urls) == 1:
        run_scraper(args.urls[0], config=config)
    else:
        run_multi_keyword(args.urls, config=config)


if __name__ == "__main__":
    main()
