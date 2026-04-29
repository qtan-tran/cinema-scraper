#!/usr/bin/env python3
"""
cinema_scraper.py
=================
Weekly cinema programme scraper for 6 independent cinemas:

  • Metropole     – Lille, France
  • Majestic      – Lille, France
  • Kamera        – Bielefeld, Germany
  • Lichtwerk     – Bielefeld, Germany
  • Cinema Zed    – Leuven, Belgium
  • Abaton         – Hamburg, Germany

Runs automatically every Wednesday (the day new weekly programmes are published)
and appends results to cinema_films.xlsx.

Deduplication is IMDB-ID based: if a film already exists in the spreadsheet
(matched by its tt-ID), it is never added again — regardless of which cinema
or which week it appears.

Columns written to the spreadsheet:
  date_scraped, cinema_name, film_title, original_title, country,
  director, imdb_rating, imdb_votes, awards, imdb_id, imdb_link,
  raw_imdb_string

Usage:
    python cinema_scraper.py              # keep-alive scheduler (every Wednesday)
    python cinema_scraper.py --now        # run once immediately, then exit
    python cinema_scraper.py --test       # scrape + print, do NOT write file

Python : 3.9+
"""

# ─────────────────────────────────────────────────────────────────────────────
# Standard-library imports
# ─────────────────────────────────────────────────────────────────────────────
import argparse
import csv
import json
import logging
import random
import re
import sys
import time
import urllib.robotparser
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.parse import urljoin, urlparse
from urllib.parse import quote as url_quote

# ─────────────────────────────────────────────────────────────────────────────
# Third-party imports
# ─────────────────────────────────────────────────────────────────────────────
try:
    import requests
    from bs4 import BeautifulSoup
    import pandas as pd
    import schedule
except ImportError as exc:
    sys.exit(
        f"[FATAL] Missing dependency: {exc}\n"
        "Run:  pip install requests beautifulsoup4 lxml pandas openpyxl schedule"
    )

# Selenium is optional – needed only for JS-heavy sites (Cinema Zed)
try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options as ChromeOptions
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False

# ─────────────────────────────────────────────────────────────────────────────
# Configuration  (edit these constants to customise behaviour)
# ─────────────────────────────────────────────────────────────────────────────
OUTPUT_FILE        = Path("cinema_films.xlsx")   # use .csv suffix for CSV output
LOG_FILE           = Path("scraper.log")
REQUEST_DELAY_MIN  = 1.0    # seconds – minimum polite pause between requests
REQUEST_DELAY_MAX  = 2.5    # seconds – maximum polite pause between requests
IMDB_SEARCH_DELAY  = 2.5    # extra pause (seconds) before each IMDB lookup
REQUEST_TIMEOUT    = 20     # HTTP timeout in seconds
RETRY_HOUR         = 9      # hour (24 h) for the Thursday retry if Wednesday fails
MAX_RETRIES        = 3      # per-URL retry attempts on transient network errors

IMDB_BASE       = "https://www.imdb.com"
IMDB_SEARCH_URL = IMDB_BASE + "/find/?q={query}&s=tt&ttype=ft&ref_=fn_ft"
IMDB_TITLE_URL  = IMDB_BASE + "/title/{imdb_id}/"

# Keywords that identify a prestigious festival award / nomination
AWARD_FESTIVALS = [
    "cannes", "berlin", "venice", "berlinale",
    "palme d'or", "golden bear", "golden lion",
    "silver bear", "grand prix", "jury prize", "palme",
]

# ─────────────────────────────────────────────────────────────────────────────
# User-agent pool  (one is chosen at random per request)
# ─────────────────────────────────────────────────────────────────────────────
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 "
    "(KHTML, like Gecko) Version/17.3 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64; rv:125.0) Gecko/20100101 Firefox/125.0",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:124.0) Gecko/20100101 Firefox/124.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_4) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
]

# ─────────────────────────────────────────────────────────────────────────────
# Cinema definitions
# ─────────────────────────────────────────────────────────────────────────────
CINEMAS: List[Dict[str, Any]] = [
    {
        "name":         "Metropole",
        "city":         "Lille, France",
        "base_url":     "https://www.cinema-metropole.fr",
        "schedule_url": "https://www.cinema-metropole.fr/programme",
        "parser":       "parse_metropole",
        "js_required":  False,
    },
    {
        "name":         "Majestic",
        "city":         "Lille, France",
        "base_url":     "https://www.majestic-cinema.com",
        "schedule_url": "https://www.majestic-cinema.com/programme",
        "parser":       "parse_majestic",
        "js_required":  False,
    },
    {
        "name":         "Kamera",
        "city":         "Bielefeld, Germany",
        "base_url":     "https://www.kamera-bielefeld.de",
        "schedule_url": "https://www.kamera-bielefeld.de/spielplan/",
        "parser":       "parse_kamera",
        "js_required":  False,
    },
    {
        "name":         "Lichtwerk",
        "city":         "Bielefeld, Germany",
        "base_url":     "https://www.lichtwerk.de",
        "schedule_url": "https://www.lichtwerk.de/programm/",
        "parser":       "parse_lichtwerk",
        "js_required":  False,
    },
    {
        "name":         "Cinema Zed",
        "city":         "Leuven, Belgium",
        "base_url":     "https://www.zed.be",
        "schedule_url": "https://www.zed.be/nl/programma",
        "parser":       "parse_zed",
        "js_required":  True,   # React-rendered calendar widget
    },
    {
        "name":         "Abaton",
        "city":         "Hamburg, Germany",
        "base_url":     "https://www.abaton.de",
        "schedule_url": "https://www.abaton.de/programm/",
        "parser":       "parse_abaton",
        "js_required":  False,
    },
]

# Canonical column order for the output spreadsheet
OUTPUT_COLUMNS = [
    "date_scraped",
    "cinema_name",
    "film_title",
    "original_title",
    "country",
    "director",
    "imdb_rating",
    "imdb_votes",
    "awards",
    "imdb_id",
    "imdb_link",
    "raw_imdb_string",
]

# ─────────────────────────────────────────────────────────────────────────────
# Logging
# ─────────────────────────────────────────────────────────────────────────────
def setup_logging() -> logging.Logger:
    logger = logging.getLogger("cinema_scraper")
    logger.setLevel(logging.DEBUG)
    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
    )
    fh = logging.FileHandler(LOG_FILE, encoding="utf-8")
    fh.setLevel(logging.INFO)
    fh.setFormatter(fmt)
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(ch)
    return logger


log = setup_logging()

# ─────────────────────────────────────────────────────────────────────────────
# HTTP helpers
# ─────────────────────────────────────────────────────────────────────────────

def random_headers() -> Dict[str, str]:
    """Build a request-header dict with a randomly chosen User-Agent."""
    return {
        "User-Agent":      random.choice(USER_AGENTS),
        "Accept-Language": "en-US,en;q=0.9,fr;q=0.8,de;q=0.7",
        "Accept":          "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "DNT":             "1",
    }


def polite_delay() -> None:
    """Sleep a random interval to avoid hammering servers."""
    time.sleep(random.uniform(REQUEST_DELAY_MIN, REQUEST_DELAY_MAX))


def check_robots(base_url: str, path: str) -> bool:
    """
    Returns True if *path* is allowed by the site's robots.txt.
    Fails open (returns True) when robots.txt is unreachable.
    """
    robots_url = urljoin(base_url, "/robots.txt")
    rp = urllib.robotparser.RobotFileParser()
    rp.set_url(robots_url)
    try:
        rp.read()
        allowed = rp.can_fetch("*", urljoin(base_url, path))
        if not allowed:
            log.warning("robots.txt disallows %s%s", base_url, path)
        return allowed
    except Exception as exc:
        log.warning("Could not read robots.txt for %s: %s", base_url, exc)
        return True  # fail open


def fetch_html(url: str, retries: int = MAX_RETRIES) -> Optional[str]:
    """
    Fetch *url* with retry logic and polite delay.
    Returns the HTML text, or None on permanent failure.
    """
    polite_delay()
    for attempt in range(1, retries + 1):
        try:
            resp = requests.get(
                url, headers=random_headers(),
                timeout=REQUEST_TIMEOUT, allow_redirects=True,
            )
            resp.raise_for_status()
            log.info("Fetched %s [HTTP %d]", url, resp.status_code)
            return resp.text
        except requests.HTTPError as exc:
            log.error("HTTP error for %s: %s", url, exc)
            if exc.response is not None and exc.response.status_code in (403, 404, 410):
                return None   # non-retriable status codes
        except requests.RequestException as exc:
            log.warning("Attempt %d/%d failed for %s: %s", attempt, retries, url, exc)
            if attempt < retries:
                time.sleep(attempt * 3)
    log.error("All %d attempts exhausted for %s", retries, url)
    return None


def fetch_html_selenium(url: str) -> Optional[str]:
    """
    Render *url* using headless Chrome via Selenium.
    Returns the fully-rendered HTML, or None on failure.

    Prerequisites:
        pip install selenium
        Install ChromeDriver matching your Chrome version:
        https://chromedriver.chromium.org/downloads
    """
    if not SELENIUM_AVAILABLE:
        log.error(
            "Selenium not installed. Install with:\n"
            "  pip install selenium\n"
            "  ChromeDriver: https://chromedriver.chromium.org/downloads"
        )
        return None

    log.info("Selenium (headless Chrome) → %s", url)
    opts = ChromeOptions()
    opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-gpu")
    opts.add_argument(f"--user-agent={random.choice(USER_AGENTS)}")
    driver = None
    try:
        driver = webdriver.Chrome(options=opts)
        driver.get(url)
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.TAG_NAME, "main"))
        )
        html = driver.page_source
        log.info("Selenium: page rendered successfully.")
        return html
    except Exception as exc:
        log.error("Selenium error for %s: %s", url, exc)
        return None
    finally:
        if driver:
            driver.quit()


# ─────────────────────────────────────────────────────────────────────────────
# IMDB enrichment
# ─────────────────────────────────────────────────────────────────────────────

# Returned when IMDB lookup fails entirely
EMPTY_IMDB: Dict[str, str] = {
    "imdb_id":         "",
    "imdb_link":       "",
    "imdb_rating":     "",
    "imdb_votes":      "",
    "raw_imdb_string": "",
    "director":        "",
    "awards":          "",
}


def _extract_awards(soup: BeautifulSoup) -> str:
    """
    Scan an IMDB title page for Cannes / Berlin / Venice mentions.
    Returns a compact pipe-delimited summary (max 3 entries) or "".
    """
    found: List[str] = []

    # 1. Structured awards bar
    awards_bar = soup.select_one('[data-testid="awards"]')
    if awards_bar:
        text = awards_bar.get_text(" ", strip=True)
        for kw in AWARD_FESTIVALS:
            if kw.lower() in text.lower():
                for sentence in re.split(r"[.\n]", text):
                    if kw.lower() in sentence.lower():
                        clean = re.sub(r"\s+", " ", sentence).strip()
                        if clean and clean not in found:
                            found.append(clean)
                break

    # 2. Award information metadata block
    award_info = soup.select_one('[data-testid="award_information"]')
    if award_info:
        text = award_info.get_text(" ", strip=True)
        for kw in AWARD_FESTIVALS:
            if kw.lower() in text.lower():
                clean = re.sub(r"\s+", " ", text[:200]).strip()
                if clean and clean not in found:
                    found.append(clean)
                break

    # 3. Full-page regex fallback (won/nominated near festival name)
    if not found:
        pattern = re.compile(
            r"(won|nominated|award|prize).{0,80}"
            r"(cannes|berlin|venice|palme|golden bear|golden lion)",
            re.IGNORECASE,
        )
        page_text = soup.get_text(" ")
        for m in pattern.finditer(page_text):
            snippet = re.sub(r"\s+", " ", m.group(0)).strip()
            if snippet and snippet not in found:
                found.append(snippet)
            if len(found) >= 3:
                break

    return " | ".join(found[:3])


def imdb_lookup(title: str, year: Optional[int] = None) -> Dict[str, str]:
    """
    Search IMDB for *title* (optionally narrowed by *year*).
    Returns a dict with the same keys as EMPTY_IMDB, enriched with:
      imdb_id, imdb_link, imdb_rating, imdb_votes, raw_imdb_string,
      director, awards
    """
    time.sleep(IMDB_SEARCH_DELAY)
    query = f"{title} {year}" if year else title
    search_url = IMDB_SEARCH_URL.format(query=url_quote(query))

    html = fetch_html(search_url)
    if not html:
        log.warning("IMDB: no response for '%s'", title)
        return EMPTY_IMDB.copy()

    soup = BeautifulSoup(html, "lxml")

    # ── Step 1: find the first film result and extract its tt-ID ──────────
    imdb_id   = ""
    title_url = ""

    # New IMDB layout (2023+): results are <li class="ipc-metadata-list-summary-item">
    result_items = soup.select("li.ipc-metadata-list-summary-item")
    if result_items:
        link_el = result_items[0].select_one("a[href*='/title/tt']")
        if link_el:
            m = re.search(r"/(tt\d+)/", link_el.get("href", ""))
            if m:
                imdb_id   = m.group(1)
                title_url = IMDB_TITLE_URL.format(imdb_id=imdb_id)
    else:
        # Legacy layout
        for link in soup.select("td.result_text a[href*='/title/tt']"):
            m = re.search(r"/(tt\d+)/", link.get("href", ""))
            if m:
                imdb_id   = m.group(1)
                title_url = IMDB_TITLE_URL.format(imdb_id=imdb_id)
                break

    if not imdb_id:
        log.warning("IMDB: no tt-ID found for '%s'", title)
        return EMPTY_IMDB.copy()

    # ── Step 2: fetch the title page for rating / director / awards ────────
    time.sleep(random.uniform(1.5, 2.5))
    title_html = fetch_html(title_url)
    if not title_html:
        log.warning("IMDB: could not fetch title page %s", imdb_id)
        result = EMPTY_IMDB.copy()
        result["imdb_id"]   = imdb_id
        result["imdb_link"] = title_url
        return result

    ts = BeautifulSoup(title_html, "lxml")

    # Rating
    rating_el = ts.select_one(
        '[data-testid="hero-rating-bar__aggregate-rating__score"] span'
    )
    if not rating_el:
        rating_el = ts.select_one("span[itemprop='ratingValue']")
    rating = rating_el.get_text(strip=True) if rating_el else ""

    # Votes
    votes_el = ts.select_one(
        '[data-testid="hero-rating-bar__aggregate-rating__score"] ~ div'
    )
    if not votes_el:
        votes_el = ts.select_one("span[itemprop='ratingCount']")
    votes_raw   = votes_el.get_text(strip=True) if votes_el else ""
    votes_clean = re.sub(r"[^\d,KMk.]", "", votes_raw)

    # Director(s) — new layout: credits block with "Director" label
    directors: List[str] = []
    for credit_li in ts.select('[data-testid="title-pc-principal-credit"]'):
        label = credit_li.select_one("span.ipc-metadata-list-item__label")
        if label and "director" in label.get_text(strip=True).lower():
            for a in credit_li.select("a"):
                name = a.get_text(strip=True)
                if name:
                    directors.append(name)
    if not directors:
        # Legacy layout
        for span in ts.select('span[itemprop="director"] span[itemprop="name"]'):
            directors.append(span.get_text(strip=True))
    director_str = ", ".join(directors)

    # Awards
    awards_str = _extract_awards(ts)

    raw_imdb = f"{rating} ({votes_clean})" if rating else ""
    log.info(
        "IMDB: '%s' → %s | id=%s | director=%s | awards=%s",
        title, raw_imdb or "no rating", imdb_id,
        director_str or "—", awards_str or "—",
    )

    return {
        "imdb_id":         imdb_id,
        "imdb_link":       title_url,
        "imdb_rating":     rating,
        "imdb_votes":      votes_clean,
        "raw_imdb_string": raw_imdb,
        "director":        director_str,
        "awards":          awards_str,
    }


# ─────────────────────────────────────────────────────────────────────────────
# Deduplication helpers
# ─────────────────────────────────────────────────────────────────────────────

def load_existing_imdb_ids(path: Path) -> Set[str]:
    """
    Read the output file and return the set of IMDB tt-IDs already stored.
    Returns an empty set if the file does not yet exist.
    """
    if not path.exists():
        return set()
    try:
        suffix = path.suffix.lower()
        if suffix == ".xlsx":
            df = pd.read_excel(path, engine="openpyxl", usecols=["imdb_id"])
        else:
            df = pd.read_csv(path, usecols=["imdb_id"], encoding="utf-8-sig")
        ids = set(df["imdb_id"].dropna().astype(str).str.strip())
        ids.discard("")
        log.info("Loaded %d existing IMDB ID(s) from %s", len(ids), path)
        return ids
    except Exception as exc:
        log.warning("Could not load existing IMDB IDs from %s: %s", path, exc)
        return set()


# ─────────────────────────────────────────────────────────────────────────────
# Parser utilities
# ─────────────────────────────────────────────────────────────────────────────

def _safe_text(el) -> str:
    """Return stripped text from a BS4 element, or '' if element is None."""
    return el.get_text(separator=" ", strip=True) if el else ""


# ─────────────────────────────────────────────────────────────────────────────
# Cinema-specific parsers
# Each receives raw HTML and returns List[Dict] with keys:
#   title, original_title, country
# IMDB enrichment is added by the orchestrator.
# ─────────────────────────────────────────────────────────────────────────────

def parse_metropole(html: str) -> List[Dict[str, str]]:
    """Ciné Metropole, Lille — /programme"""
    films: List[Dict[str, str]] = []
    if not html:
        return films
    soup = BeautifulSoup(html, "lxml")

    cards = (
        soup.select("div.film-item") or soup.select("article.film")
        or soup.select(".movie-card") or soup.select("li.seance")
        or soup.select("div.movie")
    )
    if not cards:
        log.warning("Metropole: no film cards found; falling back to headings.")
        for h in soup.select("h2, h3"):
            text = _safe_text(h)
            if 2 < len(text) < 120:
                films.append({"title": text, "original_title": "", "country": ""})
        return films

    for card in cards:
        title_el = (
            card.select_one(".film-title") or card.select_one(".title")
            or card.select_one("h2") or card.select_one("h3")
        )
        orig_el = card.select_one(".original-title,.vo-title,.titre-original,em")
        ctry_el = card.select_one(".country,.pays,.land,.origin")
        title = _safe_text(title_el)
        if title:
            films.append({
                "title":          title,
                "original_title": _safe_text(orig_el),
                "country":        _safe_text(ctry_el),
            })

    log.info("Metropole: %d film(s)", len(films))
    return films


def parse_majestic(html: str) -> List[Dict[str, str]]:
    """Majestic, Lille — /programme"""
    films: List[Dict[str, str]] = []
    if not html:
        return films
    soup = BeautifulSoup(html, "lxml")

    cards = (
        soup.select("div.film") or soup.select("div.movie")
        or soup.select("article") or soup.select(".programme-item")
        or soup.select(".seance-film")
    )
    seen: Set[str] = set()

    if not cards:
        log.warning("Majestic: no film cards; falling back to headings.")
        for h in soup.select("h2, h3, .titre"):
            text = _safe_text(h)
            if 2 < len(text) < 120 and text not in seen:
                seen.add(text)
                films.append({"title": text, "original_title": "", "country": ""})
        return films

    for card in cards:
        title_el = card.select_one(".titre,.film-title,.title,h2,h3")
        orig_el  = card.select_one(".titre-original,.vo,em,.original")
        ctry_el  = card.select_one(".pays,.country,.nationalite")
        title    = _safe_text(title_el)
        if title and title not in seen:
            seen.add(title)
            films.append({
                "title":          title,
                "original_title": _safe_text(orig_el),
                "country":        _safe_text(ctry_el),
            })

    log.info("Majestic: %d film(s)", len(films))
    return films


def parse_kamera(html: str) -> List[Dict[str, str]]:
    """Kamera, Bielefeld — /spielplan/"""
    films: List[Dict[str, str]] = []
    if not html:
        return films
    soup = BeautifulSoup(html, "lxml")

    cards = (
        soup.select(".film-entry") or soup.select(".movie-entry")
        or soup.select("article.type-post") or soup.select(".spielplan-item")
        or soup.select("div.film") or soup.select("td.film-title")
    )
    seen: Set[str] = set()

    if cards:
        for card in cards:
            title_el = card.select_one("h2,h3,.entry-title,.film-title,.title")
            orig_el  = card.select_one(".originaltitel,.original-title,em")
            ctry_el  = card.select_one(".land,.country,.herstellungsland")
            title    = _safe_text(title_el)
            if title and title not in seen:
                seen.add(title)
                films.append({
                    "title":          title,
                    "original_title": _safe_text(orig_el),
                    "country":        _safe_text(ctry_el),
                })
    else:
        log.warning("Kamera: no structured cards; falling back to headings.")
        for h in soup.select("h2, h3"):
            text = _safe_text(h)
            if 2 < len(text) < 120 and text not in seen:
                seen.add(text)
                films.append({"title": text, "original_title": "", "country": ""})

    log.info("Kamera: %d film(s)", len(films))
    return films


def parse_lichtwerk(html: str) -> List[Dict[str, str]]:
    """Lichtwerk, Bielefeld — /programm/"""
    films: List[Dict[str, str]] = []
    if not html:
        return films
    soup = BeautifulSoup(html, "lxml")

    cards = (
        soup.select(".programm-eintrag") or soup.select(".film-item")
        or soup.select(".movie-item") or soup.select("article")
        or soup.select("div.film")
    )
    seen: Set[str] = set()

    if cards:
        for card in cards:
            title_el = card.select_one("h2,h3,h4,.filmtitel,.film-title,.title,.name")
            orig_el  = card.select_one(".originaltitel,.original-title,.original,em")
            ctry_el  = card.select_one(".land,.country,.herstellungsland")
            title    = _safe_text(title_el)
            if title and title not in seen:
                seen.add(title)
                films.append({
                    "title":          title,
                    "original_title": _safe_text(orig_el),
                    "country":        _safe_text(ctry_el),
                })
    else:
        log.warning("Lichtwerk: no structured cards; falling back to headings.")
        for h in soup.select("h2, h3, h4"):
            text = _safe_text(h)
            if 2 < len(text) < 120 and text not in seen:
                seen.add(text)
                films.append({"title": text, "original_title": "", "country": ""})

    log.info("Lichtwerk: %d film(s)", len(films))
    return films


def parse_zed(html: str) -> List[Dict[str, str]]:
    """
    Cinema Zed, Leuven — /nl/programma
    Selenium-rendered page.  Tries a JSON data island first, then parsed HTML.
    """
    films: List[Dict[str, str]] = []
    if not html:
        return films

    # Try JSON data islands embedded in the page
    for pattern in [
        r'window\.__(?:INITIAL_STATE|DATA|PRELOADED_STATE)__\s*=\s*(\{.*?\});',
        r'"events"\s*:\s*(\[.*?\])',
    ]:
        m = re.search(pattern, html, re.DOTALL)
        if m:
            try:
                data = json.loads(m.group(1))
                events = (
                    data if isinstance(data, list)
                    else data.get("events") or data.get("films") or []
                )
                for ev in events:
                    title = ev.get("title") or ev.get("name") or ev.get("film_title", "")
                    if title:
                        films.append({
                            "title":          title,
                            "original_title": ev.get("original_title", ""),
                            "country":        ev.get("country", ""),
                        })
                if films:
                    log.info("Zed (JSON island): %d film(s)", len(films))
                    return films
            except json.JSONDecodeError:
                pass

    # Fallback: parse rendered HTML
    soup = BeautifulSoup(html, "lxml")
    cards = (
        soup.select("div.event") or soup.select("article.event")
        or soup.select(".film-card") or soup.select(".movie") or soup.select("article")
    )
    seen: Set[str] = set()

    if cards:
        for card in cards:
            title_el = card.select_one("h2,h3,h4,.title,.event-title,.naam")
            orig_el  = card.select_one(".original-title,.originele-titel,em")
            ctry_el  = card.select_one(".country,.land,.herkomst")
            title    = _safe_text(title_el)
            if title and title not in seen:
                seen.add(title)
                films.append({
                    "title":          title,
                    "original_title": _safe_text(orig_el),
                    "country":        _safe_text(ctry_el),
                })
    else:
        log.warning("Zed: no structured cards; falling back to headings.")
        for h in soup.select("h2, h3"):
            text = _safe_text(h)
            if 2 < len(text) < 120 and text not in seen:
                seen.add(text)
                films.append({"title": text, "original_title": "", "country": ""})

    log.info("Zed (HTML): %d film(s)", len(films))
    return films


def parse_abaton(html: str) -> List[Dict[str, str]]:
    """
    Abaton, Hamburg — https://www.abaton.de/programm/
    The Abaton uses a custom CMS.  Film entries are typically structured as
    <article class="film"> or <div class="film-item"> blocks, each with a
    German title (h2/h3), an optional original title (.originaltitel / em),
    and optional country info (.land).
    Falls back to heading extraction if expected structure is absent.
    """
    films: List[Dict[str, str]] = []
    if not html:
        return films

    soup = BeautifulSoup(html, "lxml")

    # Try progressively broader selectors
    cards = (
        soup.select("article.film")
        or soup.select("div.film-item")
        or soup.select(".programm-film")
        or soup.select(".movie-item")
        or soup.select("div.film")
        or soup.select("article")
    )
    seen: Set[str] = set()

    if cards:
        for card in cards:
            title_el = (
                card.select_one("h2.film-title")
                or card.select_one("h3.film-title")
                or card.select_one(".filmtitel")
                or card.select_one("h2")
                or card.select_one("h3")
                or card.select_one(".title")
            )
            orig_el = (
                card.select_one(".originaltitel")
                or card.select_one(".original-title")
                or card.select_one(".ov-title")
                or card.select_one("em")
            )
            ctry_el = (
                card.select_one(".land")
                or card.select_one(".herstellungsland")
                or card.select_one(".country")
            )
            title = _safe_text(title_el)
            if title and title not in seen:
                seen.add(title)
                films.append({
                    "title":          title,
                    "original_title": _safe_text(orig_el),
                    "country":        _safe_text(ctry_el),
                })
    else:
        log.warning("Abaton: no structured film cards; falling back to headings.")
        for h in soup.select("h1, h2, h3"):
            text = _safe_text(h)
            if 2 < len(text) < 120 and text not in seen:
                seen.add(text)
                films.append({"title": text, "original_title": "", "country": ""})

    log.info("Abaton: %d film(s)", len(films))
    return films


# Parser registry
PARSER_MAP: Dict[str, Any] = {
    "parse_metropole": parse_metropole,
    "parse_majestic":  parse_majestic,
    "parse_kamera":    parse_kamera,
    "parse_lichtwerk": parse_lichtwerk,
    "parse_zed":       parse_zed,
    "parse_abaton":    parse_abaton,
}

# ─────────────────────────────────────────────────────────────────────────────
# Orchestration
# ─────────────────────────────────────────────────────────────────────────────

def scrape_cinema(
    cinema: Dict[str, Any],
    existing_ids: Set[str],
) -> List[Dict[str, Any]]:
    """
    Fetch, parse, and IMDB-enrich one cinema's programme.
    Films whose IMDB tt-ID is already in *existing_ids* are skipped (dedup).
    Returns a list of row dicts ready to become DataFrame rows.
    """
    name         = cinema["name"]
    base_url     = cinema["base_url"]
    schedule_url = cinema["schedule_url"]
    parser_name  = cinema["parser"]
    js_required  = cinema.get("js_required", False)

    log.info("── Scraping: %s (%s) ──", name, cinema["city"])

    # Check robots.txt
    parsed_path = urlparse(schedule_url).path
    if not check_robots(base_url, parsed_path):
        log.warning("%s: blocked by robots.txt, skipping.", name)
        return []

    # Fetch HTML (Selenium first for JS-heavy sites, plain HTTP fallback)
    html: Optional[str] = None
    if js_required:
        html = fetch_html_selenium(schedule_url)
        if not html:
            log.warning("%s: Selenium failed; trying plain HTTP.", name)
    if not html:
        html = fetch_html(schedule_url)
    if not html:
        log.error("%s: could not retrieve programme page.", name)
        return []

    # Dispatch to parser
    parser_fn = PARSER_MAP.get(parser_name)
    if not parser_fn:
        log.error("%s: unknown parser '%s'.", name, parser_name)
        return []

    raw_films = parser_fn(html)
    if not raw_films:
        log.warning("%s: parser returned 0 films (site structure may have changed).", name)
        return []

    # De-duplicate by title within this cinema's current week
    seen_titles: Set[Tuple[str, str]] = set()
    unique_films = []
    for film in raw_films:
        key = (film["title"].lower().strip(), film.get("original_title", "").lower().strip())
        if key not in seen_titles:
            seen_titles.add(key)
            unique_films.append(film)
    log.info("%s: %d unique title(s) after title de-duplication.", name, len(unique_films))

    # IMDB enrichment with ID-based deduplication against spreadsheet
    today_str   = date.today().isoformat()
    rows: List[Dict[str, Any]] = []
    session_ids: Set[str] = set()   # IDs seen in this run (across all cinemas)

    for film in unique_films:
        title          = film["title"]
        original_title = film.get("original_title", "")
        country        = film.get("country", "")

        # Use original title for IMDB search when available (more accurate)
        search_title = original_title if original_title else title
        imdb_data    = imdb_lookup(search_title)
        imdb_id      = imdb_data.get("imdb_id", "")

        # Skip if this film is already in the spreadsheet or added this run
        if imdb_id and (imdb_id in existing_ids or imdb_id in session_ids):
            log.info(
                "Skipping duplicate IMDB ID %s ('%s') @ %s.", imdb_id, title, name
            )
            continue

        if imdb_id:
            session_ids.add(imdb_id)

        rows.append({
            "date_scraped":    today_str,
            "cinema_name":     name,
            "film_title":      title,
            "original_title":  original_title,
            "country":         country,
            "director":        imdb_data.get("director", ""),
            "imdb_rating":     imdb_data.get("imdb_rating", ""),
            "imdb_votes":      imdb_data.get("imdb_votes", ""),
            "awards":          imdb_data.get("awards", ""),
            "imdb_id":         imdb_id,
            "imdb_link":       imdb_data.get("imdb_link", ""),
            "raw_imdb_string": imdb_data.get("raw_imdb_string", ""),
        })

    log.info("%s: %d new row(s) to write.", name, len(rows))
    return rows


def run_all_cinemas(test_mode: bool = False) -> None:
    """
    Main job: scrape all cinemas, collect new rows, append to output file.
    In test_mode results are printed only; nothing is written to disk.
    """
    log.info("═══ Cinema scraper job started ═══")

    # Pre-load IMDB IDs already in the spreadsheet
    existing_ids = load_existing_imdb_ids(OUTPUT_FILE)

    all_rows: List[Dict[str, Any]] = []
    for cinema in CINEMAS:
        try:
            rows = scrape_cinema(cinema, existing_ids)
            all_rows.extend(rows)
            # Keep existing_ids current so later cinemas see IDs added this run
            for row in rows:
                if row.get("imdb_id"):
                    existing_ids.add(row["imdb_id"])
        except Exception as exc:
            log.error("Unexpected error scraping %s: %s",
                      cinema["name"], exc, exc_info=True)

    log.info("Total new rows collected this run: %d", len(all_rows))
    if not all_rows:
        log.warning("No new data to write.")
        return

    new_df = pd.DataFrame(all_rows, columns=OUTPUT_COLUMNS)

    if test_mode:
        print("\n── TEST MODE – results (not saved) ──")
        print(new_df.to_string(index=False))
        return

    append_to_file(new_df)
    log.info("═══ Job complete ═══")


# ─────────────────────────────────────────────────────────────────────────────
# File I/O
# ─────────────────────────────────────────────────────────────────────────────

def append_to_file(new_df: pd.DataFrame) -> None:
    """Route to Excel or CSV writer depending on OUTPUT_FILE extension."""
    suffix = OUTPUT_FILE.suffix.lower()
    if suffix == ".xlsx":
        _append_xlsx(new_df, OUTPUT_FILE)
    else:
        _append_csv(new_df, OUTPUT_FILE)


def _append_xlsx(new_df: pd.DataFrame, path: Path) -> None:
    """Append rows to an Excel file, creating it if necessary."""
    try:
        if path.exists():
            existing_df = pd.read_excel(path, engine="openpyxl")
            # Ensure any new columns added in later versions are present
            for col in OUTPUT_COLUMNS:
                if col not in existing_df.columns:
                    existing_df[col] = ""
            combined_df = pd.concat(
                [existing_df[OUTPUT_COLUMNS], new_df[OUTPUT_COLUMNS]],
                ignore_index=True,
            )
        else:
            combined_df = new_df

        combined_df.to_excel(path, index=False, engine="openpyxl")
        log.info("Saved %d total rows to %s", len(combined_df), path)
    except Exception as exc:
        log.error("Failed to write Excel: %s", exc)
        fallback = path.with_suffix(".csv")
        log.warning("Falling back to CSV: %s", fallback)
        _append_csv(new_df, fallback)


def _append_csv(new_df: pd.DataFrame, path: Path) -> None:
    """Append rows to a CSV file, creating it if necessary."""
    try:
        write_header = not path.exists()
        new_df.to_csv(
            path, mode="a", index=False, header=write_header,
            encoding="utf-8-sig", quoting=csv.QUOTE_ALL,
        )
        log.info("Appended %d rows to %s", len(new_df), path)
    except Exception as exc:
        log.error("Failed to write CSV: %s", exc)


# ─────────────────────────────────────────────────────────────────────────────
# Scheduler
# ─────────────────────────────────────────────────────────────────────────────
_last_wednesday_ok: bool = True


def wednesday_job() -> None:
    """The main weekly job, runs every Wednesday at 08:00."""
    global _last_wednesday_ok
    log.info("Wednesday job triggered.")
    try:
        run_all_cinemas()
        _last_wednesday_ok = True
        schedule.clear("retry")
        log.info("Wednesday job completed; no retry needed.")
    except Exception as exc:
        log.error(
            "Wednesday job FAILED: %s — retry at %02d:00 tomorrow.",
            exc, RETRY_HOUR, exc_info=True,
        )
        _last_wednesday_ok = False
        schedule.every().day.at(f"{RETRY_HOUR:02d}:00").do(retry_job).tag("retry")


def retry_job() -> None:
    """Thursday-morning retry if Wednesday's job failed."""
    log.info("Retry job triggered.")
    try:
        run_all_cinemas()
        schedule.clear("retry")
        log.info("Retry job completed successfully.")
    except Exception as exc:
        log.error("Retry job also failed: %s", exc, exc_info=True)
        schedule.clear("retry")  # give up until next Wednesday


def start_scheduler() -> None:
    """Register the weekly job and block in the event loop."""
    schedule.every().wednesday.at("08:00").do(wednesday_job)
    next_run = schedule.next_run()
    log.info(
        "Scheduler running. Next run: %s (every Wednesday 08:00). Ctrl+C to stop.",
        next_run.strftime("%Y-%m-%d %H:%M") if next_run else "unknown",
    )
    try:
        while True:
            schedule.run_pending()
            time.sleep(30)
    except KeyboardInterrupt:
        log.info("Scheduler stopped by user.")


# ─────────────────────────────────────────────────────────────────────────────
# Entry-point
# ─────────────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Weekly cinema programme scraper for 6 independent cinemas."
    )
    parser.add_argument("--now",  action="store_true",
                        help="Run once immediately and exit.")
    parser.add_argument("--test", action="store_true",
                        help="Run once, print results, do NOT write to file.")
    args = parser.parse_args()

    if args.test:
        log.info("Running in TEST mode (no file write).")
        run_all_cinemas(test_mode=True)
    elif args.now:
        log.info("Running once (--now).")
        run_all_cinemas()
    else:
        start_scheduler()


if __name__ == "__main__":
    main()
