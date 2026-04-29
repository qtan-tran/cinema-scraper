# 🎬 Cinema Scraper

> Automated weekly film-programme scraper for six independent arthouse cinemas.
> Collects film titles, directors, IMDB ratings, festival awards, and more — all in one spreadsheet.

---

## Cinemas tracked

| Cinema | City | Country |
|---|---|---|
| [Metropole](https://www.cinema-metropole.fr) | Lille | France |
| [Majestic](https://www.majestic-cinema.com) | Lille | France |
| [Kamera](https://www.kamera-bielefeld.de) | Bielefeld | Germany |
| [Lichtwerk](https://www.lichtwerk.de) | Bielefeld | Germany |
| [Cinema Zed](https://www.zed.be) | Leuven | Belgium |
| [Abaton](https://www.abaton.de) | Hamburg | Germany |

---

## Output spreadsheet columns

| Column | Description |
|---|---|
| `date_scraped` | ISO date the scraper ran (YYYY-MM-DD) |
| `cinema_name` | Name of the cinema |
| `film_title` | Local title (as shown on the cinema's site) |
| `original_title` | Original-language title if the site lists it |
| `country` | Country of origin (if listed) |
| `director` | Director(s) from IMDB |
| `imdb_rating` | Numeric rating, e.g. `7.5` |
| `imdb_votes` | Vote count, e.g. `124K` |
| `awards` | Cannes / Berlin / Venice wins or nominations |
| `imdb_id` | IMDB tt-identifier (e.g. `tt1234567`) — used for deduplication |
| `imdb_link` | Full URL to the IMDB title page |
| `raw_imdb_string` | Raw combined string for debugging |

**Deduplication:** if a film's IMDB ID already exists in the spreadsheet (from any previous run or cinema), it is never added again.

---

## Requirements

- Python **3.9 or newer**
- pip packages (see below)
- *(optional)* Chrome + ChromeDriver for JavaScript-heavy pages

---

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/YOUR_USERNAME/cinema-scraper.git
cd cinema-scraper
```

### 2. Create a virtual environment (recommended)

```bash
# macOS / Linux
python3 -m venv .venv
source .venv/bin/activate

# Windows
python -m venv .venv
.venv\Scripts\activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

If you don't have a `requirements.txt` yet, install manually:

```bash
pip install requests beautifulsoup4 lxml pandas openpyxl schedule
```

### 4. (Optional) Selenium for JavaScript-rendered pages

Cinema Zed uses a React calendar widget. To scrape it properly:

```bash
pip install selenium
```

Then install **ChromeDriver** matching your installed Chrome version:

- **Automated (recommended):**
  ```bash
  pip install webdriver-manager
  ```
- **Manual:** Download from https://chromedriver.chromium.org/downloads and add it to your `PATH`.
- **Debian / Ubuntu:**
  ```bash
  sudo apt-get install -y chromium-browser chromium-chromedriver
  ```
- **macOS (Homebrew):**
  ```bash
  brew install --cask chromedriver
  ```

If Selenium is not available, the scraper automatically falls back to plain HTTP for that page (some content may be missing).

---

## Usage

```bash
# Test run — scrapes all cinemas, prints results, writes NOTHING to disk
python cinema_scraper.py --test

# Run once immediately and save to cinema_films.xlsx
python cinema_scraper.py --now

# Keep-alive mode — fires automatically every Wednesday at 08:00
python cinema_scraper.py
```

---

## Scheduling (automated weekly runs)

### Linux / macOS — cron

Open your crontab:

```bash
crontab -e
```

Add this line (fires every Wednesday at 08:00; replace the paths):

```cron
0 8 * * 3 /path/to/.venv/bin/python /path/to/cinema-scraper/cinema_scraper.py --now >> /path/to/cinema-scraper/cron.log 2>&1
```

> **Tip:** Using `--now` with cron means the process exits after one run rather than keeping a long-lived process alive.

### Linux — systemd service (keep-alive / daemon mode)

Create `/etc/systemd/system/cinema-scraper.service`:

```ini
[Unit]
Description=Cinema Programme Scraper
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
User=YOUR_LINUX_USER
WorkingDirectory=/path/to/cinema-scraper
ExecStart=/path/to/.venv/bin/python /path/to/cinema-scraper/cinema_scraper.py
Restart=on-failure
RestartSec=60

[Install]
WantedBy=multi-user.target
```

Enable and start:

```bash
sudo systemctl daemon-reload
sudo systemctl enable cinema-scraper
sudo systemctl start  cinema-scraper
sudo systemctl status cinema-scraper   # verify it's running
```

View live logs:

```bash
journalctl -u cinema-scraper -f
```

### Windows — Task Scheduler

1. Open **Task Scheduler** → *Create Basic Task*.
2. **Trigger:** Weekly → Wednesday → 08:00.
3. **Action:** Start a program
   - Program/script: `C:\path\to\.venv\Scripts\python.exe`
   - Arguments: `C:\path\to\cinema-scraper\cinema_scraper.py --now`
   - Start in: `C:\path\to\cinema-scraper\`
4. Click Finish.

### macOS — launchd (alternative to cron)

Create `~/Library/LaunchAgents/com.cinema-scraper.plist`:

```xml
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
  "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key>
  <string>com.cinema-scraper</string>
  <key>ProgramArguments</key>
  <array>
    <string>/path/to/.venv/bin/python</string>
    <string>/path/to/cinema-scraper/cinema_scraper.py</string>
    <string>--now</string>
  </array>
  <key>StartCalendarInterval</key>
  <dict>
    <key>Weekday</key><integer>3</integer>
    <key>Hour</key><integer>8</integer>
    <key>Minute</key><integer>0</integer>
  </dict>
  <key>StandardOutPath</key>
  <string>/path/to/cinema-scraper/cron.log</string>
  <key>StandardErrorPath</key>
  <string>/path/to/cinema-scraper/cron.log</string>
</dict>
</plist>
```

Load it:

```bash
launchctl load ~/Library/LaunchAgents/com.cinema-scraper.plist
```

---

## Publishing to GitHub

### First-time setup

```bash
# 1. Create a new repo on github.com, then:
git init
git add cinema_scraper.py README.md requirements.txt .gitignore
git commit -m "Initial commit: cinema scraper v2"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/cinema-scraper.git
git push -u origin main
```

### Recommended `.gitignore`

```gitignore
# Python
__pycache__/
*.py[cod]
*.pyo
.venv/
venv/
env/

# Scraper outputs — don't commit personal data to the public repo
cinema_films.xlsx
cinema_films.csv
scraper.log
cron.log

# OS noise
.DS_Store
Thumbs.db
```

### Recommended `requirements.txt`

```
requests>=2.31.0
beautifulsoup4>=4.12.0
lxml>=5.0.0
pandas>=2.0.0
openpyxl>=3.1.0
schedule>=1.2.0
selenium>=4.18.0   # optional; remove if you don't need JS rendering
```

### Keeping your fork updated

```bash
git pull origin main
```

---

## Configuration

Edit the constants near the top of `cinema_scraper.py`:

| Constant | Default | Description |
|---|---|---|
| `OUTPUT_FILE` | `cinema_films.xlsx` | Output path; use `.csv` suffix for CSV |
| `REQUEST_DELAY_MIN/MAX` | `1.0` / `2.5` s | Random pause between HTTP requests |
| `IMDB_SEARCH_DELAY` | `2.5` s | Extra pause before each IMDB lookup |
| `RETRY_HOUR` | `9` | Hour for the Thursday retry on failure |
| `REQUEST_TIMEOUT` | `20` s | Per-request HTTP timeout |
| `AWARD_FESTIVALS` | (list) | Festival keywords to track in the awards column |

---

## Adding a new cinema

1. Add an entry to the `CINEMAS` list in `cinema_scraper.py`:

```python
{
    "name":         "My Cinema",
    "city":         "City, Country",
    "base_url":     "https://www.mycinema.example",
    "schedule_url": "https://www.mycinema.example/programme/",
    "parser":       "parse_my_cinema",   # name of your new function
    "js_required":  False,
},
```

2. Write a parser function following the existing pattern:

```python
def parse_my_cinema(html: str) -> List[Dict[str, str]]:
    """My Cinema — /programme/"""
    soup = BeautifulSoup(html, "lxml")
    # ... select film cards, extract title / original_title / country
    return films
```

3. Register it in `PARSER_MAP`:

```python
"parse_my_cinema": parse_my_cinema,
```

4. Test:

```bash
python cinema_scraper.py --test
```

---

## Logging

All activity is written to `scraper.log` at INFO level and above. Errors include full tracebacks.

```bash
tail -f scraper.log          # live monitoring
grep ERROR scraper.log       # show only errors
```

Rotate the log on Linux with `logrotate` to prevent it growing indefinitely.

---

## Retry behaviour

When running in keep-alive mode (no `--now` flag), if the Wednesday job fails the
scraper automatically schedules a retry at `RETRY_HOUR` (default 09:00) the
following morning. If the retry also fails, the scraper waits until the next
Wednesday.

---

## Troubleshooting

| Symptom | Likely cause | Fix |
|---|---|---|
| `Missing dependency` on startup | Package not installed | `pip install <package>` |
| `0 films` for a cinema | Site HTML structure changed | Update the parser's CSS selectors; test with `--test` |
| Selenium `chromedriver not found` | ChromeDriver missing or wrong version | Re-install ChromeDriver matching your Chrome |
| IMDB columns empty | IMDB page structure changed | Update `imdb_lookup()` selectors; inspect in browser |
| `File permission error` on `.xlsx` | File open in Excel | Close Excel, re-run |
| `robots.txt disallows` warning | Site explicitly blocks scrapers | Respect the restriction — do not bypass |
| Duplicate films appearing | Film has no IMDB ID (lookup failed) | Check IMDB manually; the film is stored without dedup protection |

---

## Legal & ethical notes

- The scraper respects each site's `robots.txt` and enforces a 1–2.5 second
  random delay between requests.
- IMDB does not provide an official public API; scraping their search is done
  slowly and respectfully. For high-volume use, consider the
  [IMDB Datasets](https://developer.imdb.com/non-commercial-datasets/) instead.
- This tool is intended for personal, non-commercial use only.

---

## License

MIT — see `LICENSE` file.
