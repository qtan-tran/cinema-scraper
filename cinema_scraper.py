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
import os
import random
import re
import sys
import time
import urllib.robotparser
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.parse import urljoin, urlparse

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

# OMDb API – set OMDB_API_KEY in your environment (free at https://www.omdbapi.com/apikey.aspx)
OMDB_API_KEY  = os.environ.get("OMDB_API_KEY", "")
OMDB_BASE_URL = "https://www.omdbapi.com/"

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
        "base_url":     "https://www.cinefil.com",
        "schedule_url": "https://www.cinefil.com/cinema/le-metropole-lille/programmation",
        "parser":       "parse_metropole",
        "js_required":  False,
    },
    {
        "name":         "Majestic",
        "city":         "Lille, France",
        "base_url":     "https://www.cinefil.com",
        "schedule_url": "https://www.cinefil.com/cinema/majestic-lille/programmation",
        "parser":       "parse_metropole",
        "js_required":  False,
    },
    {
        "name":         "Kamera",
        "city":         "Bielefeld, Germany",
        "base_url":     "https://kamera-bielefeld.critic.de",
        "schedule_url": "https://kamera-bielefeld.critic.de/kinoprogramm/",
        "parser":       "parse_kamera",
        "js_required":  False,
    },
    {
        "name":         "Lichtwerk",
        "city":         "Bielefeld, Germany",
        "base_url":     "https://lichtwerk-im-ravensberger-park-bielefeld.critic.de",
        "schedule_url": "https://lichtwerk-im-ravensberger-park-bielefeld.critic.de/kinoprogramm/",
        "parser":       "parse_lichtwerk",
        "js_required":  False,
    },
    {
        "name":         "Cinema Zed",
        "city":         "Leuven, Belgium",
        "base_url":     "https://www.cinemazed.be",
        "schedule_url": "https://www.cinemazed.be/nl/alle-films-leuven",
        "parser":       "parse_zed",
        "js_required":  False,
    },
    {
        "name":         "Abaton",
        "city":         "Hamburg, Germany",
        "base_url":     "https://www.kino-zeit.de",
        "schedule_url": "https://www.kino-zeit.de/kinoprogramm/hamburg/abaton-kino-hamburg",
        "parser":       "parse_abaton",
        "js_required":  False,
    },
]

# Canonical column order for the output spreadsheet
OUTPUT_COLUMNS = [
    "film_title",
    "original_title",
    "director",
    "year",
    "country",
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


def fetch_html_post(url: str, data: Dict[str, str], retries: int = MAX_RETRIES) -> Optional[str]:
    """Fetch *url* with POST data, retry logic and polite delay."""
    polite_delay()
    for attempt in range(1, retries + 1):
        try:
            resp = requests.post(
                url, headers=random_headers(),
                timeout=REQUEST_TIMEOUT, data=data, allow_redirects=True,
            )
            resp.raise_for_status()
            log.info("Fetched POST %s [HTTP %d]", url, resp.status_code)
            return resp.text
        except requests.HTTPError as exc:
            log.error("HTTP error for POST %s: %s", url, exc)
            if exc.response is not None and exc.response.status_code in (403, 404, 410):
                return None
        except requests.RequestException as exc:
            log.warning("Attempt %d/%d failed for POST %s: %s", attempt, retries, url, exc)
            if attempt < retries:
                time.sleep(attempt * 3)
    log.error("All %d attempts exhausted for POST %s", retries, url)
    return None


def fetch_ugc_showings(initial_url: str, html: str) -> Optional[str]:
    """Fetch the UGC showings page using the hidden cinema showings forms."""
    soup = BeautifulSoup(html, "lxml")
    filters = {
        inp.get("name"): inp.get("value", "")
        for inp in soup.select("form#filtersForm input[name]")
    }
    search = {
        inp.get("name"): inp.get("value", "")
        for inp in soup.select("form#searchForm input[name]")
    }
    if not filters:
        log.warning("UGC: filtersForm not found on %s", initial_url)
        return None
    ajax_url = urljoin(initial_url, "/showingsCinemaAjaxAction!getShowingsForCinemaPage.action")
    payload = {**filters, **search}
    log.info("UGC: fetching showings via AJAX %s", ajax_url)
    return fetch_html_post(ajax_url, payload)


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

    log.info("Selenium (headless Chrome) rendering %s", url)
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
        # Wait for body to be present (always available), then give JS a moment
        WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        time.sleep(3)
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
# OMDb enrichment
# ─────────────────────────────────────────────────────────────────────────────



def omdb_lookup(title: str, year: Optional[int] = None) -> Dict[str, str]:
    """
    Look up a film via the OMDb API and return director, year, and country.
    Returns a dict with keys: director, year, country (all str, may be empty).
    Requires OMDB_API_KEY env var; returns all-empty dict when key is absent.
    """
    empty: Dict[str, str] = {"director": "", "year": "", "country": ""}
    if not OMDB_API_KEY:
        return empty

    search_title = _clean_title(title)
    params: Dict[str, str] = {"apikey": OMDB_API_KEY, "t": search_title, "type": "movie"}
    if year:
        params["y"] = str(year)

    try:
        time.sleep(IMDB_SEARCH_DELAY)
        resp = requests.get(
            OMDB_BASE_URL, params=params,
            headers=random_headers(), timeout=REQUEST_TIMEOUT,
        )
        resp.raise_for_status()
        data = resp.json()
    except Exception as exc:
        log.warning("OMDb request failed for '%s': %s", title, exc)
        return empty

    if data.get("Response") != "True":
        log.warning("OMDb: no result for '%s' (%s)", title, data.get("Error", "unknown"))
        return empty

    def _na(val: object) -> str:
        s = str(val).strip()
        return "" if s in ("N/A", "n/a") else s

    director = _na(data.get("Director", ""))
    omdb_year = _na(data.get("Year", ""))
    country  = _na(data.get("Country", ""))

    log.info("OMDb: '%s' → year=%s | director=%s | country=%s",
             title, omdb_year or "?", director or "—", country or "—")
    return {"director": director, "year": omdb_year, "country": country}


# ─────────────────────────────────────────────────────────────────────────────
# Deduplication helpers
# ─────────────────────────────────────────────────────────────────────────────

def load_existing_title_years(path: Path) -> Set[Tuple[str, str]]:
    """
    Read the output file and return a set of (normalised_title, year) pairs
    already stored, used to skip duplicates across cinemas and runs.
    """
    if not path.exists():
        return set()
    try:
        suffix = path.suffix.lower()
        if suffix == ".xlsx":
            df = pd.read_excel(path, engine="openpyxl", usecols=["film_title", "year"])
        else:
            df = pd.read_csv(path, usecols=["film_title", "year"], encoding="utf-8-sig")
        pairs: Set[Tuple[str, str]] = set()
        for _, row in df.iterrows():
            t = str(row["film_title"]).strip().lower()
            y = str(row["year"]).strip()
            if t:
                pairs.add((t, y))
        log.info("Loaded %d existing title/year pair(s) from %s", len(pairs), path)
        return pairs
    except Exception as exc:
        log.warning("Could not load existing title/year pairs from %s: %s", path, exc)
        return set()


# ─────────────────────────────────────────────────────────────────────────────
# Parser utilities
# ─────────────────────────────────────────────────────────────────────────────

def _safe_text(el) -> str:
    """Return stripped text from a BS4 element, or '' if element is None."""
    return el.get_text(separator=" ", strip=True) if el else ""


def _clean_title(title: str) -> str:
    """Remove trailing language/subtitle qualifiers such as (OmU) from film titles."""
    if not title:
        return title

    cleaned = re.sub(
        r"\s*\((?:[A-Za-zÀ-ÖØ-öø-ÿ\s\.\-/']+)\)\s*$",
        "",
        title,
    ).strip()
    return cleaned if cleaned else title


# ─────────────────────────────────────────────────────────────────────────────
# Cinema-specific parsers
# Each receives raw HTML and returns List[Dict] with keys:
#   title, original_title, country
# IMDB enrichment is added by the orchestrator.
# ─────────────────────────────────────────────────────────────────────────────

def parse_metropole(html: str) -> List[Dict[str, str]]:
    """Ciné Metropole, Lille — https://www.cinefil.com/cinema/le-metropole-lille/programmation"""
    films: List[Dict[str, str]] = []
    if not html:
        return films
    soup = BeautifulSoup(html, "lxml")

    seen_titles: Set[str] = set()
    for title_el in soup.select('h3 a[href*="/film/"]'):
        title = _safe_text(title_el)
        if title and title not in seen_titles:
            seen_titles.add(title)
            films.append({
                "title":          title,
                "original_title": "",
                "country":        "",
            })

    log.info("Metropole: %d film(s)", len(films))
    return films


def parse_majestic(html: str) -> List[Dict[str, str]]:
    """Majestic, Lille — https://www.metropolelille.com/majestic/reserver/"""
    # Uses the same structure as Metropole
    return parse_metropole(html)


def parse_ugc(html: str) -> List[Dict[str, str]]:
    """UGC Lille cinemas — AJAX-loaded UGC showings pages."""
    films: List[Dict[str, str]] = []
    if not html:
        return films
    soup = BeautifulSoup(html, "lxml")

    seen: Set[str] = set()
    for slide in soup.select(".slider-item"):
        title_el = slide.select_one(".block--title a.color--dark-blue, .block--title a, a[title][href*='film_']")
        if not title_el:
            continue
        title = _safe_text(title_el) or title_el.get("title", "").strip()
        if not title or title in seen:
            continue
        seen.add(title)
        films.append({
            "title":          title,
            "original_title": "",
            "country":        "",
        })

    log.info("UGC: %d film(s)", len(films))
    return films


def _parse_critic_programm(html: str) -> List[Dict[str, str]]:
    """
    Shared helper for Kamera and Lichtwerk critic.de program pages.

    Each film is represented as an <article> element with a nested <h3>
    title link. We collect unique titles from those blocks.
    """
    films: List[Dict[str, str]] = []
    if not html:
        return films
    soup = BeautifulSoup(html, "lxml")
    seen: Set[str] = set()

    for article in soup.select("article"):
        title_el = article.select_one("h3 a")
        if not title_el:
            continue
        title = _safe_text(title_el)
        if not title or title in seen:
            continue
        seen.add(title)
        films.append({"title": title, "original_title": "", "country": ""})

    return films


def parse_kamera(html: str) -> List[Dict[str, str]]:
    """Kamera, Bielefeld — https://kamera-bielefeld.critic.de/kinoprogramm/"""
    films = _parse_critic_programm(html)
    log.info("Kamera: %d film(s)", len(films))
    return films


def parse_lichtwerk(html: str) -> List[Dict[str, str]]:
    """Lichtwerk, Bielefeld — https://lichtwerk-im-ravensberger-park-bielefeld.critic.de/kinoprogramm/"""
    films = _parse_critic_programm(html)
    log.info("Lichtwerk: %d film(s)", len(films))
    return films


def parse_zed(html: str) -> List[Dict[str, str]]:
    """
    Cinema Zed, Leuven — https://www.cinemazed.be/nl/alle-films-leuven

    Server-rendered Drupal page. Each film is a <li> containing an
    <a href="/nl/film/[slug]"> whose text is the title.
    """
    import copy as _copy
    films: List[Dict[str, str]] = []
    if not html:
        return films
    soup = BeautifulSoup(html, "lxml")
    seen: Set[str] = set()

    for li in soup.select("li"):
        a = li.select_one("a[href*='/film/']")
        if not a:
            continue

        # Strip any nested <img> alt text before reading the anchor text
        a_clone = _copy.copy(a)
        for img in a_clone.find_all("img"):
            img.decompose()
        title = a_clone.get_text(" ", strip=True)

        # Fallback 1: img alt attribute
        if not title:
            img_el = li.select_one("img")
            if img_el:
                title = str(img_el.get("alt") or "").strip()

        # Fallback 2: humanise the URL slug
        if not title:
            slug = str(a.get("href") or "").split("/film/")[-1].strip("/")
            title = slug.replace("-", " ").title()

        if not title or title in seen:
            continue
        seen.add(title)
        films.append({
            "title":          title,
            "original_title": "",
            "country":        "",
        })

    log.info("Zed: %d film(s)", len(films))
    return films


def parse_abaton(html: str) -> List[Dict[str, str]]:
    """
    Abaton, Hamburg — https://www.kino-zeit.de/kinoprogramm/hamburg/abaton-kino-hamburg
    """
    films: List[Dict[str, str]] = []
    if not html:
        return films

    soup = BeautifulSoup(html, "lxml")
    section = soup.select_one("section.inhalt") or soup
    seen: Set[str] = set()

    for title_el in section.select("h2"):
        title = _safe_text(title_el)
        if not title:
            continue
        lower_title = title.lower()
        if (
            'externen inhalt' in lower_title
            or 'leserbewertung' in lower_title
            or 'kino-programm' in lower_title
            or 'abaton kino' in lower_title
        ):
            continue
        if title in seen:
            continue
        seen.add(title)
        films.append({
            "title":          title,
            "original_title": "",
            "country":        "",
        })

    log.info("Abaton: %d film(s)", len(films))
    return films


# Parser registry
PARSER_MAP: Dict[str, Any] = {
    "parse_metropole": parse_metropole,
    "parse_majestic":  parse_majestic,
    "parse_ugc":       parse_ugc,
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
    existing_keys: Set[Tuple[str, str]],
) -> List[Dict[str, Any]]:
    """
    Fetch, parse, and OMDb-enrich one cinema's programme.
    Films whose (title, year) key is already in *existing_keys* are skipped.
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

    if cinema.get("ugc_cinema"):
        ugc_html = fetch_ugc_showings(schedule_url, html)
        if not ugc_html:
            log.error("%s: could not retrieve UGC showings data.", name)
            return []
        html = ugc_html

    # Dispatch to parser
    parser_fn = PARSER_MAP.get(parser_name)
    if not parser_fn:
        log.error("%s: unknown parser '%s'.", name, parser_name)
        return []

    raw_films = parser_fn(html)
    if not raw_films:
        log.warning("%s: parser returned 0 films (site structure may have changed).", name)
        return []

    # Clean titles (remove OmU etc.) before de-duplication
    for film in raw_films:
        film["title"] = _clean_title(film["title"])
        if film.get("original_title"):
            film["original_title"] = _clean_title(film["original_title"])

    # De-duplicate by title within this cinema's current week
    seen_titles: Set[Tuple[str, str]] = set()
    unique_films = []
    for film in raw_films:
        key = (film["title"].lower().strip(), film.get("original_title", "").lower().strip())
        if key not in seen_titles:
            seen_titles.add(key)
            unique_films.append(film)
    log.info("%s: %d unique title(s) after title de-duplication.", name, len(unique_films))

    # OMDb enrichment + cross-cinema deduplication by (title, year)
    rows: List[Dict[str, Any]] = []
    session_keys: Set[Tuple[str, str]] = set()  # (title_lower, year) seen this run

    for film in unique_films:
        title          = film["title"]
        original_title = film.get("original_title", "")

        # Search OMDb using original title when available (more accurate for non-English films)
        search_title = original_title if original_title else title
        omdb_data    = omdb_lookup(search_title)

        year    = omdb_data.get("year", "")
        country = omdb_data.get("country", "") or film.get("country", "")

        dedup_key = (title.lower(), year)
        if dedup_key in existing_keys or dedup_key in session_keys:
            log.info("Skipping duplicate '%s' (%s) @ %s.", title, year or "?", name)
            continue
        session_keys.add(dedup_key)

        rows.append({
            "film_title":     title,
            "original_title": original_title,
            "director":       omdb_data.get("director", ""),
            "year":           year,
            "country":        country,
        })

    log.info("%s: %d new row(s) to write.", name, len(rows))
    return rows


def run_all_cinemas(test_mode: bool = False) -> None:
    """
    Main job: scrape all cinemas, collect new rows, append to output file.
    In test_mode results are printed only; nothing is written to disk.
    """
    log.info("═══ Cinema scraper job started ═══")

    existing_keys = load_existing_title_years(OUTPUT_FILE)

    all_rows: List[Dict[str, Any]] = []
    for cinema in CINEMAS:
        try:
            rows = scrape_cinema(cinema, existing_keys)
            all_rows.extend(rows)
            # Keep existing_keys current so later cinemas see titles added this run
            for row in rows:
                existing_keys.add((row["film_title"].lower(), row.get("year", "")))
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
