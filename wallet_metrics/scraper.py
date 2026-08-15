#!/usr/bin/env python3
"""
Scrapes exact (non-rounded, non-abbreviated) social media metrics for four
Indonesian digital wallet brands (ShopeePay, Dana, OVO, GoPay) across five
platforms (Instagram, TikTok, Facebook, X/Twitter, Threads).

Output: wallet_metrics_<date>.csv and .xlsx with columns:
  Date of Snapshot, Social Media, Brand, Total Followers, Total Post, Total Likes

Every metric that cannot be confirmed as an exact integer is written as "N/A" --
values are never rounded, estimated, or converted from K/M/B notation.
"""

import csv
import json
import random
import re
import time
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------

SNAPSHOT_DATE = date.today().isoformat()
OUTPUT_DIR = Path(__file__).parent / "output"

BRANDS = ["ShopeePay", "Dana", "OVO", "GoPay"]
PLATFORMS = ["Instagram", "TikTok", "Facebook", "X (Twitter)", "Threads"]

HANDLES = {
    "Instagram": {
        "ShopeePay": "shopeepay_id",
        "Dana": "dana.id",
        "OVO": "ovo_id",
        "GoPay": "gopayindonesia",
    },
    "TikTok": {
        "ShopeePay": "shopeepay_id",
        "Dana": "dana.indonesia",
        "OVO": "ovo.id",
        "GoPay": "gopayindonesia",
    },
    "Facebook": {
        "ShopeePay": "shopeepayid",
        "Dana": "danawallet",
        "OVO": "OVOIDN",
        "GoPay": "gopayindonesia",
    },
    "X (Twitter)": {
        "ShopeePay": "ShopeePay_ID",
        "Dana": "danawallet",
        "OVO": "ovo_id",
        "GoPay": "gopayindonesia",
    },
    "Threads": {
        "ShopeePay": "shopeepay_id",
        "Dana": "dana.id",
        "OVO": "ovo_id",
        "GoPay": "gopayindonesia",
    },
}

NA = "N/A"
MIN_DELAY, MAX_DELAY = 3.0, 5.0
MAX_ATTEMPTS = 3
REQUEST_TIMEOUT = 15

UA_CHROME = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)
UA_GOOGLEBOT = "Mozilla/5.0 (compatible; Googlebot/2.1; +http://www.google.com/bot.html)"

HEADERS_CHROME = {
    "User-Agent": UA_CHROME,
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
}
HEADERS_GOOGLEBOT = {
    "User-Agent": UA_GOOGLEBOT,
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

# Numbers with a K/M/B (or Indonesian "rb"/"jt") suffix are abbreviated -- we
# must reject them rather than convert/estimate, per the exact-numbers rule.
ABBREVIATED_RE = re.compile(r"\d\s*(?:[kKmMbB]|rb|jt)\b")


# --------------------------------------------------------------------------
# Result / logging types
# --------------------------------------------------------------------------

@dataclass
class MetricResult:
    followers: object = NA
    posts: object = NA
    likes: object = NA
    method: str = "none"
    status: str = "failed"  # "success" | "partial" | "failed"


LOG_ENTRIES = []  # rows for the verification log


def log(brand, platform, method, outcome, detail=""):
    LOG_ENTRIES.append(
        {"brand": brand, "platform": platform, "method": method, "outcome": outcome, "detail": detail}
    )


# --------------------------------------------------------------------------
# HTTP helpers
# --------------------------------------------------------------------------

def polite_sleep():
    time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))


def fetch(url, headers, attempts=MAX_ATTEMPTS):
    """GET with retry logic. Returns (text, error) -- error is None on success.
    Sleeps politely before every attempt to respect rate limits."""
    last_error = None
    for attempt in range(1, attempts + 1):
        polite_sleep()
        try:
            resp = requests.get(url, headers=headers, timeout=REQUEST_TIMEOUT)
            if resp.status_code == 200:
                return resp.text, None
            last_error = f"HTTP {resp.status_code}"
        except requests.exceptions.RequestException as exc:
            last_error = f"{type(exc).__name__}: {exc}"
        if attempt < attempts:
            time.sleep(2 * attempt)  # backoff before retrying
    return None, last_error


# --------------------------------------------------------------------------
# Number parsing helpers
# --------------------------------------------------------------------------

def clean_exact_int(raw):
    """Turn a matched number string into an exact int, or None if it looks
    abbreviated/unparseable. Never rounds or estimates."""
    if raw is None:
        return None
    raw = raw.strip()
    if ABBREVIATED_RE.search(raw):
        return None
    digits = raw.replace(",", "").replace(".", "")
    if not digits.isdigit():
        return None
    return int(digits)


def find_labeled_number(text, labels):
    """Search text for a number adjacent to any of the given labels, in
    either 'NUMBER label' or 'label NUMBER' order. Returns int or None."""
    for label in labels:
        for pattern in (rf"([\d][\d,\.]*)\s*{label}", rf"{label}[^\d]{{0,15}}([\d][\d,\.]*)"):
            m = re.search(pattern, text, re.IGNORECASE)
            if m:
                value = clean_exact_int(m.group(1))
                if value is not None:
                    return value
    return None


# --------------------------------------------------------------------------
# Platform scrapers
# --------------------------------------------------------------------------

def scrape_tiktok(brand, handle):
    result = MetricResult()

    # Primary: Countik.com real-time counters
    for path in (
        f"https://countik.com/tiktok-live-follower-count/{handle}",
        f"https://countik.com/live-follower-count/{handle}",
        f"https://countik.com/@{handle}",
    ):
        html, err = fetch(path, HEADERS_CHROME)
        if html:
            soup = BeautifulSoup(html, "html.parser")
            text = soup.get_text(" ", strip=True)
            followers = find_labeled_number(text, ["Followers"])
            likes = find_labeled_number(text, ["Likes", "Hearts"])
            videos = find_labeled_number(text, ["Videos", "Posts"])
            if followers or likes or videos:
                result.followers = followers if followers is not None else NA
                result.likes = likes if likes is not None else NA
                result.posts = videos if videos is not None else NA
                result.method = f"countik.com ({path})"
                result.status = "success" if followers and likes and videos else "partial"
                log(brand, "TikTok", "countik.com", result.status, path)
                return result
            log(brand, "TikTok", "countik.com", "failed", f"{path} -> page loaded but no labeled numbers found")
        else:
            log(brand, "TikTok", "countik.com", "failed", f"{path} -> {err}")

    # Fallback: TikTok's own profile page embedded JSON, which carries exact stats.
    html, err = fetch(f"https://www.tiktok.com/@{handle}", HEADERS_CHROME)
    if html:
        soup = BeautifulSoup(html, "html.parser")
        stats = None
        for script_id in ("__UNIVERSAL_DATA_FOR_REHYDRATION__", "SIGI_STATE"):
            tag = soup.find("script", id=script_id)
            if not tag or not tag.string:
                continue
            try:
                data = json.loads(tag.string)
            except json.JSONDecodeError:
                continue
            try:
                if script_id == "__UNIVERSAL_DATA_FOR_REHYDRATION__":
                    stats = data["__DEFAULT_SCOPE__"]["webapp.user-detail"]["userInfo"]["stats"]
                else:
                    stats = next(iter(data["UserModule"]["stats"].values()))
            except (KeyError, StopIteration, TypeError):
                stats = None
            if stats:
                break
        if stats:
            result.followers = stats.get("followerCount", NA)
            result.posts = stats.get("videoCount", NA)
            result.likes = stats.get("heartCount", stats.get("heart", NA))
            result.method = "tiktok.com embedded JSON"
            result.status = "success"
            log(brand, "TikTok", "tiktok.com embedded JSON", "success", "")
            return result
        log(brand, "TikTok", "tiktok.com embedded JSON", "failed", "stats block not found in page")
    else:
        log(brand, "TikTok", "tiktok.com embedded JSON", "failed", str(err))

    return result


def scrape_instagram(brand, handle):
    result = MetricResult()

    # Primary: Social Blade
    html, err = fetch(f"https://socialblade.com/instagram/user/{handle}", HEADERS_CHROME)
    if html:
        soup = BeautifulSoup(html, "html.parser")
        followers = None
        for span_id in ("rawUserFollowerCount", "youtube-stats-header-followers"):
            tag = soup.find(id=span_id)
            if tag:
                followers = clean_exact_int(tag.get_text())
                if followers is not None:
                    break
        text = soup.get_text(" ", strip=True)
        if followers is None:
            followers = find_labeled_number(text, ["Followers"])
        posts = find_labeled_number(text, ["Media Uploads", "Posts", "Uploads"])
        if followers is not None or posts is not None:
            result.followers = followers if followers is not None else NA
            result.posts = posts if posts is not None else NA
            result.method = "socialblade.com"
            result.status = "success" if followers is not None and posts is not None else "partial"
            log(brand, "Instagram", "socialblade.com", result.status, "")
        else:
            log(brand, "Instagram", "socialblade.com", "failed", "no numbers found on page")
    else:
        log(brand, "Instagram", "socialblade.com", "failed", str(err))

    # Fallback: Googlebot crawl of instagram.com, parsing embedded JSON / og:description
    if result.followers == NA or result.posts == NA:
        html, err = fetch(f"https://www.instagram.com/{handle}/", HEADERS_GOOGLEBOT)
        if html:
            fw = None
            po = None
            m = re.search(r'"edge_followed_by":\{"count":(\d+)\}', html)
            if m:
                fw = int(m.group(1))
            m = re.search(r'"edge_owner_to_timeline_media":\{"count":(\d+)', html)
            if m:
                po = int(m.group(1))
            if fw is None or po is None:
                soup = BeautifulSoup(html, "html.parser")
                meta = soup.find("meta", property="og:description")
                if meta and meta.get("content") and not ABBREVIATED_RE.search(meta["content"]):
                    fw = fw if fw is not None else find_labeled_number(meta["content"], ["Followers"])
                    po = po if po is not None else find_labeled_number(meta["content"], ["Posts"])
            if fw is not None:
                result.followers = fw
            if po is not None:
                result.posts = po
            if fw is not None or po is not None:
                result.method = (result.method + " + " if result.method != "none" else "") + "instagram.com Googlebot crawl"
                result.status = "success" if result.followers != NA and result.posts != NA else "partial"
                log(brand, "Instagram", "instagram.com Googlebot crawl", "success", "")
            else:
                log(brand, "Instagram", "instagram.com Googlebot crawl", "failed",
                    "no exact counts in embedded JSON/meta tag (likely abbreviated or login-gated)")
        else:
            log(brand, "Instagram", "instagram.com Googlebot crawl", "failed", str(err))

    # Total likes would require summing/averaging per-post like counts, which
    # Instagram does not expose without an authenticated session.
    if result.likes == NA:
        log(brand, "Instagram", "engagement-based likes estimate", "failed",
            "per-post like data not available without an authenticated session")

    return result


def scrape_facebook(brand, handle):
    result = MetricResult()
    html, err = fetch(f"https://www.facebook.com/{handle}", HEADERS_GOOGLEBOT)
    if not html:
        log(brand, "Facebook", "facebook.com Googlebot crawl", "failed", str(err))
        return result

    soup = BeautifulSoup(html, "html.parser")
    meta = soup.find("meta", property="og:description")
    content = meta["content"] if meta and meta.get("content") else soup.get_text(" ", strip=True)

    if ABBREVIATED_RE.search(content):
        log(brand, "Facebook", "facebook.com Googlebot crawl", "failed",
            "og:description only contained an abbreviated number")
        return result

    followers = find_labeled_number(content, ["followers", "people follow this"])
    likes = find_labeled_number(content, ["likes", "people like this"])

    result.followers = followers if followers is not None else NA
    result.likes = likes if likes is not None else NA
    result.posts = NA  # Facebook does not publicly expose total post count
    if followers is not None or likes is not None:
        result.method = "facebook.com Googlebot crawl (og:description)"
        result.status = "success" if followers is not None and likes is not None else "partial"
        log(brand, "Facebook", "facebook.com Googlebot crawl", result.status, "")
    else:
        log(brand, "Facebook", "facebook.com Googlebot crawl", "failed",
            "no follower/like numbers found in og:description")
    return result


def scrape_twitter(brand, handle):
    result = MetricResult()

    # Third-party live counters (best-effort; these sites change layout often
    # and may require JS rendering, so failures here are expected/logged).
    for name, url in (
        ("mediamister.com", f"https://mediamister.com/free-twitter-follower-count?username={handle}"),
        ("circleboom.com", f"https://circleboom.com/tools/twitter-follower-count?username={handle}"),
    ):
        html, err = fetch(url, HEADERS_CHROME)
        if html:
            soup = BeautifulSoup(html, "html.parser")
            text = soup.get_text(" ", strip=True)
            followers = find_labeled_number(text, ["Followers"])
            if followers is not None:
                result.followers = followers
                result.method = name
                result.status = "partial"  # tweet count still needed
                log(brand, "X (Twitter)", name, "success (followers only)", "")
                break
            log(brand, "X (Twitter)", name, "failed", "page loaded but no follower count found")
        else:
            log(brand, "X (Twitter)", name, "failed", str(err))

    # Fallback / tweet count: Googlebot crawl of x.com profile
    if result.followers == NA or result.posts == NA:
        html, err = fetch(f"https://x.com/{handle}", HEADERS_GOOGLEBOT)
        if html:
            soup = BeautifulSoup(html, "html.parser")
            meta = soup.find("meta", property="og:description")
            content = meta["content"] if meta and meta.get("content") else ""
            if content and not ABBREVIATED_RE.search(content):
                fw = find_labeled_number(content, ["Followers"])
                tw = find_labeled_number(content, ["Tweets", "Posts"])
                if fw is not None and result.followers == NA:
                    result.followers = fw
                if tw is not None:
                    result.posts = tw
                if fw is not None or tw is not None:
                    result.method = (result.method + " + " if result.method != "none" else "") + "x.com Googlebot crawl"
                    result.status = "success" if result.followers != NA and result.posts != NA else "partial"
                    log(brand, "X (Twitter)", "x.com Googlebot crawl", "success", "")
                else:
                    log(brand, "X (Twitter)", "x.com Googlebot crawl", "failed", "no exact numbers found")
            else:
                log(brand, "X (Twitter)", "x.com Googlebot crawl", "failed",
                    "empty/abbreviated og:description (X gates full data behind login)")
        else:
            log(brand, "X (Twitter)", "x.com Googlebot crawl", "failed", str(err))

    result.likes = NA  # X does not expose total likes at the profile level
    return result


def scrape_threads(brand, handle):
    result = MetricResult()
    html, err = fetch(f"https://www.threads.net/@{handle}", HEADERS_GOOGLEBOT)
    if not html:
        log(brand, "Threads", "threads.net Googlebot crawl", "failed", str(err))
        return result

    m = re.search(r'"follower_count":(\d+)', html)
    if m:
        result.followers = int(m.group(1))
    else:
        soup = BeautifulSoup(html, "html.parser")
        meta = soup.find("meta", property="og:description")
        if meta and meta.get("content") and not ABBREVIATED_RE.search(meta["content"]):
            fw = find_labeled_number(meta["content"], ["Followers"])
            if fw is not None:
                result.followers = fw

    result.posts = NA   # thread/post count is not reliably exposed pre-login
    result.likes = NA   # Threads does not expose total likes at profile level

    if result.followers != NA:
        result.method = "threads.net Googlebot crawl"
        result.status = "partial"
        log(brand, "Threads", "threads.net Googlebot crawl", "success (followers only)", "")
    else:
        log(brand, "Threads", "threads.net Googlebot crawl", "failed",
            "no follower_count found (Threads gates data behind login)")

    return result


SCRAPERS = {
    "Instagram": scrape_instagram,
    "TikTok": scrape_tiktok,
    "Facebook": scrape_facebook,
    "X (Twitter)": scrape_twitter,
    "Threads": scrape_threads,
}


# --------------------------------------------------------------------------
# Main run
# --------------------------------------------------------------------------

def run():
    rows = []
    total = len(PLATFORMS) * len(BRANDS)
    n = 0
    for platform in PLATFORMS:
        for brand in BRANDS:
            n += 1
            handle = HANDLES[platform][brand]
            print(f"[{n}/{total}] Scraping {brand} on {platform} (@{handle}) ...")
            try:
                result = SCRAPERS[platform](brand, handle)
            except Exception as exc:  # noqa: BLE001 - must not crash the whole run
                print(f"    ERROR: unhandled exception: {exc}")
                log(brand, platform, "unhandled exception", "failed", str(exc))
                result = MetricResult()
            print(
                f"    -> followers={result.followers} posts={result.posts} "
                f"likes={result.likes} [{result.status}] via {result.method}"
            )
            rows.append(
                {
                    "Date of Snapshot": SNAPSHOT_DATE,
                    "Social Media": platform,
                    "Brand": brand,
                    "Total Followers": result.followers,
                    "Total Post": result.posts,
                    "Total Likes": result.likes,
                }
            )
    return rows


# --------------------------------------------------------------------------
# Output writers
# --------------------------------------------------------------------------

COLUMNS = ["Date of Snapshot", "Social Media", "Brand", "Total Followers", "Total Post", "Total Likes"]


def write_csv(rows, path):
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=COLUMNS)
        writer.writeheader()
        writer.writerows(rows)


def write_xlsx(rows, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Wallet Metrics"
    ws.append(COLUMNS)
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append([row[c] for c in COLUMNS])
    for col_cells in ws.columns:
        width = max(len(str(c.value)) for c in col_cells) + 4
        ws.column_dimensions[col_cells[0].column_letter].width = width
    wb.save(path)


def write_verification_log(path):
    with open(path, "w", encoding="utf-8") as f:
        f.write(f"Wallet metrics scrape verification log -- {SNAPSHOT_DATE}\n")
        f.write("=" * 70 + "\n\n")
        for entry in LOG_ENTRIES:
            f.write(
                f"[{entry['brand']:<11}] [{entry['platform']:<12}] "
                f"{entry['method']:<45} -> {entry['outcome']}\n"
            )
            if entry["detail"]:
                f.write(f"    detail: {entry['detail']}\n")


# --------------------------------------------------------------------------
# Verification checks
# --------------------------------------------------------------------------

def print_table(rows):
    widths = {c: max(len(c), *(len(str(r[c])) for r in rows)) for c in COLUMNS}
    header = " | ".join(c.ljust(widths[c]) for c in COLUMNS)
    print(header)
    print("-" * len(header))
    for r in rows:
        print(" | ".join(str(r[c]).ljust(widths[c]) for c in COLUMNS))


def verify(rows):
    numeric_cols = ["Total Followers", "Total Post", "Total Likes"]
    total_cells = len(rows) * len(numeric_cols)
    na_cells = sum(1 for r in rows for c in numeric_cols if r[c] == NA)
    numeric_cells = total_cells - na_cells

    abbreviation_hits = []
    suspicious = []
    for r in rows:
        for c in numeric_cols:
            v = r[c]
            if v == NA:
                continue
            if not isinstance(v, int):
                abbreviation_hits.append((r["Brand"], r["Social Media"], c, v))
                continue
            if ABBREVIATED_RE.search(str(v)):
                abbreviation_hits.append((r["Brand"], r["Social Media"], c, v))
        if r["Total Followers"] == 0:
            suspicious.append(f"{r['Brand']} / {r['Social Media']}: Total Followers == 0")

    print("\n=== Verification ===")
    print(f"Numeric cells: {numeric_cells}/{total_cells}   N/A cells: {na_cells}/{total_cells}")
    print(f"Abbreviated/non-integer values found: {len(abbreviation_hits)}")
    for hit in abbreviation_hits:
        print(f"  SUSPECT: {hit}")
    print(f"Suspicious zero-follower values: {len(suspicious)}")
    for s in suspicious:
        print(f"  FLAG: {s}")

    success = sum(1 for e in LOG_ENTRIES if str(e["outcome"]).startswith("success"))
    print(f"\nLog entries: {len(LOG_ENTRIES)} total, {success} successful method calls")


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    rows = run()

    print("\n=== Final table ===")
    print_table(rows)

    csv_path = OUTPUT_DIR / f"wallet_metrics_{SNAPSHOT_DATE}.csv"
    xlsx_path = OUTPUT_DIR / f"wallet_metrics_{SNAPSHOT_DATE}.xlsx"
    log_path = OUTPUT_DIR / f"verification_log_{SNAPSHOT_DATE}.txt"

    write_csv(rows, csv_path)
    write_xlsx(rows, xlsx_path)
    write_verification_log(log_path)

    verify(rows)

    print(f"\nSaved: {csv_path}")
    print(f"Saved: {xlsx_path}")
    print(f"Saved: {log_path}")


if __name__ == "__main__":
    main()
