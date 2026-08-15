# Wallet Metrics Scraper

Scrapes exact (non-rounded, non-abbreviated) social media metrics for four
Indonesian digital wallet brands — ShopeePay, Dana, OVO, GoPay — across five
platforms — Instagram, TikTok, Facebook, X (Twitter), Threads — and writes a
20-row CSV + XLSX with columns:

```
Date of Snapshot | Social Media | Brand | Total Followers | Total Post | Total Likes
```

## Usage

```bash
pip install -r requirements.txt
python3 scraper.py
```

Output lands in `output/`:
- `wallet_metrics_<date>.csv`
- `wallet_metrics_<date>.xlsx`
- `verification_log_<date>.txt` — per brand/platform, which method(s) were
  tried, which succeeded/failed, and why.

A full run takes roughly 10–15 minutes: 20 rows × up to 2–3 HTTP attempts
each, with a mandatory 3–5s polite delay before every request and backoff on
retries, as specified.

## Methodology per platform

| Platform | Primary method | Fallback | Notes |
|---|---|---|---|
| TikTok | Countik.com live counter page | tiktok.com profile page's embedded JSON (`__UNIVERSAL_DATA_FOR_REHYDRATION__` / `SIGI_STATE`) | The TikTok-page fallback is the most reliable of the two — Countik's HTML structure isn't publicly documented and may drift. |
| Instagram | Social Blade profile page | Googlebot crawl of instagram.com, parsing `edge_followed_by` / `edge_owner_to_timeline_media` counts embedded in the page, or `og:description` | Instagram increasingly requires a logged-in session for this data; expect partial results. "Total Likes" needs per-post like data that isn't exposed to logged-out/bot requests, so it is very often `N/A` — this script does **not** fabricate an estimate. |
| Facebook | Googlebot crawl, `og:description` meta tag | — | Facebook does not expose total post count publicly (`N/A` by design). |
| X (Twitter) | Third-party counters (Media Mister, Circleboom) | Googlebot crawl of x.com `og:description` | X has largely closed off logged-out profile data; both methods frequently fail. Total Likes is always `N/A` — not exposed at the profile level on any platform. |
| Threads | Googlebot crawl, `follower_count` field in embedded page data | — | Threads gates most profile data behind login; post count and total likes are `N/A` by design. |

**No value is ever rounded, abbreviated (K/M/B), or estimated.** Any number
that looks abbreviated (`ABBREVIATED_RE` in `scraper.py`) is rejected in favor
of `N/A` rather than silently converted.

## Known limitations (read before trusting the numbers)

1. **Anti-scraping measures.** Instagram, Facebook, X, and Threads all
   actively detect and block non-browser / bot traffic, increasingly requiring
   a logged-in session even for basic profile counts. Expect a meaningful
   fraction of cells — especially Instagram/Twitter "Total Likes" and
   Threads "Total Post" — to legitimately come back `N/A` even when the
   script itself is working correctly.
2. **Third-party site fragility.** Countik, Social Blade, Media Mister, and
   Circleboom are not stable public APIs — their page structure isn't
   documented and can change without notice, silently breaking the
   label-based parsing in this script. `verification_log_<date>.txt` will
   show exactly which of these calls failed and why on any given run, so
   check it after every run rather than trusting the CSV blindly.
3. **This particular execution environment could not be network-tested
   live.** This script was built and syntax/logic-tested in a sandboxed
   session whose network policy blocks all outbound internet access
   (confirmed via `curl` returning `403` even for `google.com`). It has
   **not** been validated against the live HTML of any of these sites. Run
   it on a machine with normal internet access, watch the console output and
   `verification_log_<date>.txt`, and be ready to adjust the CSS
   selectors/regexes in `scraper.py` if a given site's markup differs from
   what's assumed here.
4. **Terms of service.** Automated scraping of Instagram, Facebook, X, and
   Threads is against those platforms' terms of service. Use at your own
   risk and consider each platform's official Graph/Business API for
   production use.
