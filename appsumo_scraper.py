"""
AppSumo HR Deals - Reviews & Questions Scraper
================================================
Run this with Claude Code or directly: python appsumo_scraper.py

Requirements (install first):
    pip install requests beautifulsoup4 openpyxl

What it does:
    1. Fetches all review pages for each product (paginated)
    2. Fetches all question pages for each product (paginated)
    3. Writes everything to appsumo_reviews_questions.xlsx

Takes ~2-5 minutes depending on your connection.

Extraction strategy:
    AppSumo is a Next.js app. Page data is embedded in a
    <script id="__NEXT_DATA__"> JSON blob. We parse that first.
    If unavailable, we fall back to HTML/text heuristics.

Pass --debug to save raw HTML files for inspection.
"""

import json
import re
import sys
import time

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

PRODUCTS = [
    "xinterview",
    "hirevire",
    "qpage-2020",
    "cvviz-ats",
    "gohire",
    "recooty",
    "vidbites-video-pre-screening-for-recruiting-and-hiring",
    "interviewerai-video-interview-software-plus-exclusive",
    "tapflow",
    "petrova-ai",
    "easyjobs",
    "pyjamahr",
]

BASE = "https://appsumo.com/products"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}

DELAY = 1.5  # seconds between requests to be polite
DEBUG = "--debug" in sys.argv


# ---------------------------------------------------------------------------
# Networking
# ---------------------------------------------------------------------------

def fetch_page(url):
    """Fetch a page and return (BeautifulSoup, raw_html), or (None, None)."""
    try:
        resp = requests.get(url, headers=HEADERS, timeout=30)
        if resp.status_code == 200:
            return BeautifulSoup(resp.text, "html.parser"), resp.text
        print(f"  HTTP {resp.status_code} for {url}")
    except Exception as e:
        print(f"  Error fetching {url}: {e}")
    return None, None


def save_debug(slug, kind, page, html):
    """Save raw HTML to disk when --debug is active."""
    if DEBUG and html:
        fname = f"debug_{slug}_{kind}_p{page}.html"
        with open(fname, "w", encoding="utf-8") as f:
            f.write(html)
        print(f"  [debug] saved {fname}")


# ---------------------------------------------------------------------------
# __NEXT_DATA__ JSON extraction (primary strategy)
# ---------------------------------------------------------------------------

def get_next_data(soup):
    """Extract and return parsed __NEXT_DATA__ JSON, or None."""
    tag = soup.find("script", id="__NEXT_DATA__")
    if tag and tag.string:
        try:
            return json.loads(tag.string)
        except json.JSONDecodeError:
            pass
    return None


def _deep_find(obj, keys):
    """Walk a nested dict/list looking for any of *keys*; return first match."""
    if isinstance(obj, dict):
        for k in keys:
            if k in obj:
                return obj[k]
        for v in obj.values():
            result = _deep_find(v, keys)
            if result is not None:
                return result
    elif isinstance(obj, list):
        for item in obj:
            result = _deep_find(item, keys)
            if result is not None:
                return result
    return None


def _get(d, *keys, default=""):
    """Try multiple possible key names on a dict, return first hit."""
    if not isinstance(d, dict):
        return default
    for k in keys:
        if k in d:
            v = d[k]
            if isinstance(v, dict):
                # nested author objects → try to get name
                return v.get("name", v.get("username", v.get("display_name", str(v))))
            return v if v is not None else default
    return default


def extract_reviews_from_json(nd, product_name):
    """Pull reviews out of __NEXT_DATA__ JSON."""
    page_props = nd.get("props", {}).get("pageProps", {})

    # Try several likely locations for the review list
    reviews_list = None
    for key in ("reviews", "items", "results", "data"):
        if key in page_props and isinstance(page_props[key], list):
            reviews_list = page_props[key]
            break

    # Maybe nested under deal / product
    if reviews_list is None:
        container = page_props.get("deal") or page_props.get("product") or {}
        for key in ("reviews", "items", "results"):
            if key in container and isinstance(container[key], list):
                reviews_list = container[key]
                break

    # Last resort: deep search for a list of dicts that look like reviews
    if reviews_list is None:
        candidate = _deep_find(page_props, ["reviews", "reviewList", "reviewItems"])
        if isinstance(candidate, list):
            reviews_list = candidate

    if not reviews_list:
        return [], get_total_pages_from_json(page_props)

    extracted = []
    for r in reviews_list:
        if not isinstance(r, dict):
            continue
        title = _get(r, "title", "headline", "subject", default="")
        body = _get(r, "body", "content", "text", "review", "description", default="")
        if isinstance(body, str):
            body = body[:2000]
        rating = _get(r, "rating", "score", "stars", "taco_rating", "tacos", default="")
        reviewer = _get(r, "author", "user", "reviewer", "username",
                        "user_name", "display_name", default="")
        date = _get(r, "created_at", "date", "created", "published_at",
                    "timestamp", "created_date", default="")
        # Founder reply detection
        reply = _get(r, "reply", "response", "founder_reply",
                     "official_response", "vendor_response", default="")
        founder_replied = "Yes" if reply else "No"

        if title or body:
            extracted.append({
                "product": product_name,
                "reviewer": str(reviewer),
                "rating": str(rating),
                "date": str(date),
                "title": str(title),
                "body": str(body),
                "founder_replied": founder_replied,
            })

    return extracted, get_total_pages_from_json(page_props)


def extract_questions_from_json(nd, product_name):
    """Pull questions out of __NEXT_DATA__ JSON."""
    page_props = nd.get("props", {}).get("pageProps", {})

    q_list = None
    for key in ("questions", "items", "results", "data"):
        if key in page_props and isinstance(page_props[key], list):
            q_list = page_props[key]
            break

    if q_list is None:
        container = page_props.get("deal") or page_props.get("product") or {}
        for key in ("questions", "items", "results"):
            if key in container and isinstance(container[key], list):
                q_list = container[key]
                break

    if q_list is None:
        candidate = _deep_find(page_props, ["questions", "questionList", "questionItems"])
        if isinstance(candidate, list):
            q_list = candidate

    if not q_list:
        return [], get_total_pages_from_json(page_props)

    extracted = []
    for q in q_list:
        if not isinstance(q, dict):
            continue
        question = _get(q, "title", "question", "body", "subject", "text", default="")
        if isinstance(question, str):
            question = question[:2000]
        answer = _get(q, "answer", "reply", "response", "official_answer", default="")
        if isinstance(answer, str):
            answer = answer[:2000]
        # Sometimes answers are in a nested list
        if not answer:
            answers_list = q.get("answers") or q.get("replies") or []
            if isinstance(answers_list, list) and answers_list:
                first = answers_list[0]
                if isinstance(first, dict):
                    answer = _get(first, "body", "text", "content", default="")
                elif isinstance(first, str):
                    answer = first
        asker = _get(q, "author", "user", "asker", "username", default="")
        date = _get(q, "created_at", "date", "created", "published_at", default="")

        if question:
            extracted.append({
                "product": product_name,
                "asker": str(asker),
                "date": str(date),
                "question": str(question),
                "answer": str(answer),
            })

    return extracted, get_total_pages_from_json(page_props)


def get_total_pages_from_json(page_props):
    """Try to find total page count from the JSON pagination data."""
    # Look for pagination info
    pag = page_props.get("pagination") or page_props.get("meta") or {}
    if isinstance(pag, dict):
        for key in ("total_pages", "totalPages", "num_pages", "last_page", "pageCount"):
            if key in pag:
                try:
                    return int(pag[key])
                except (ValueError, TypeError):
                    pass
        # Compute from total + per_page
        total = pag.get("total") or pag.get("count") or pag.get("totalCount")
        per = pag.get("per_page") or pag.get("perPage") or pag.get("pageSize")
        if total and per:
            try:
                return -(-int(total) // int(per))  # ceil division
            except (ValueError, TypeError, ZeroDivisionError):
                pass
    # Also check top-level keys
    for key in ("total_pages", "totalPages", "num_pages", "pageCount"):
        if key in page_props:
            try:
                return int(page_props[key])
            except (ValueError, TypeError):
                pass
    return None  # unknown


# ---------------------------------------------------------------------------
# HTML / text fallback extraction
# ---------------------------------------------------------------------------

def get_max_page_html(soup):
    """Extract max page number from pagination links in HTML."""
    pages = set()
    for a in soup.find_all("a", href=True):
        m = re.search(r'[?&]page=(\d+)', a["href"])
        if m:
            pages.add(int(m.group(1)))
    return max(pages) if pages else 1


def extract_reviews_html(soup, product_name):
    """Fallback: extract reviews from rendered HTML text."""
    reviews = []
    text = soup.get_text(separator="\n", strip=True)
    lines = text.split("\n")

    DATE_RE = re.compile(
        r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2},\s+\d{4}'
    )

    i = 0
    while i < len(lines):
        line = lines[i].strip()
        date_match = DATE_RE.search(line)
        if date_match:
            date_str = date_match.group(0)
            title = ""
            body = ""
            reviewer = ""
            rating = ""
            founder_replied = "No"

            # Search backwards for reviewer name and rating
            for j in range(max(0, i - 5), i):
                l = lines[j].strip()
                if "taco" in l.lower() or "star" in l.lower():
                    rm = re.search(r'(\d+\.?\d*)\s*(taco|star)', l, re.I)
                    if rm:
                        rating = rm.group(1)
                if l and not any(skip in l.lower() for skip in
                                 ["verified", "deals bought", "member since",
                                  "taco", "star", "see detail", "showing",
                                  "reviews", "sort by"]):
                    if len(l) < 40 and l not in ["Founder Team", "PLUS"]:
                        reviewer = l

            # Search forward for title and body
            for j in range(i + 1, min(len(lines), i + 30)):
                l = lines[j].strip()
                if not title and l and len(l) > 5 and l not in ["Read less", "Read more"]:
                    title = l
                elif title and not body and l and len(l) > 20:
                    body = l[:500]
                    break
                if "Founder Team" in l:
                    founder_replied = "Yes"
                    break

            for j in range(i, min(len(lines), i + 40)):
                if "Founder Team" in lines[j]:
                    founder_replied = "Yes"
                    break

            if title or body:
                reviews.append({
                    "product": product_name,
                    "reviewer": reviewer,
                    "rating": rating,
                    "date": date_str,
                    "title": title,
                    "body": body,
                    "founder_replied": founder_replied,
                })
        i += 1

    return reviews


def extract_questions_html(soup, product_name):
    """Fallback: extract questions from rendered HTML text."""
    questions = []
    text = soup.get_text(separator="\n", strip=True)

    if "No one has asked a question" in text:
        return questions

    DATE_RE = re.compile(
        r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2},\s+\d{4}'
    )
    lines = text.split("\n")

    i = 0
    while i < len(lines):
        line = lines[i].strip()
        date_match = DATE_RE.search(line)
        if date_match and i > 0:
            date_str = date_match.group(0)
            question_text = ""
            answer_text = ""
            asker = ""

            for j in range(max(0, i - 3), i):
                l = lines[j].strip()
                if l and len(l) > 10 and "?" in l:
                    question_text = l[:500]
                elif l and len(l) < 30:
                    asker = l

            for j in range(i + 1, min(len(lines), i + 20)):
                l = lines[j].strip()
                if l and len(l) > 20 and l not in ["Read more", "Read less"]:
                    answer_text = l[:500]
                    break

            if question_text:
                questions.append({
                    "product": product_name,
                    "asker": asker,
                    "date": date_str,
                    "question": question_text,
                    "answer": answer_text,
                })
        i += 1

    return questions


# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------

def scrape_all():
    all_reviews = []
    all_questions = []

    for slug in PRODUCTS:
        name = slug.replace("-", " ").title()
        print(f"\n{'='*60}")
        print(f"Scraping: {name}")
        print(f"{'='*60}")

        # --- REVIEWS ---
        reviews_url = f"{BASE}/{slug}/reviews/"
        print(f"  Fetching reviews page 1...")
        soup, raw_html = fetch_page(reviews_url)
        save_debug(slug, "reviews", 1, raw_html)
        time.sleep(DELAY)

        if soup:
            nd = get_next_data(soup)
            max_page = 1

            if nd:
                print("  [info] Found __NEXT_DATA__ JSON - using JSON extraction")
                page_reviews, json_pages = extract_reviews_from_json(nd, name)
                if json_pages:
                    max_page = json_pages
                else:
                    max_page = get_max_page_html(soup)
            else:
                print("  [info] No __NEXT_DATA__ - falling back to HTML parsing")
                page_reviews = extract_reviews_html(soup, name)
                max_page = get_max_page_html(soup)

            all_reviews.extend(page_reviews)
            print(f"  Found {max_page} review page(s)")
            print(f"  Page 1: {len(page_reviews)} reviews extracted")

            for page in range(2, max_page + 1):
                page_url = f"{reviews_url}?page={page}"
                print(f"  Fetching reviews page {page}/{max_page}...")
                page_soup, page_html = fetch_page(page_url)
                save_debug(slug, "reviews", page, page_html)
                time.sleep(DELAY)

                if page_soup:
                    nd2 = get_next_data(page_soup)
                    if nd2:
                        pr, _ = extract_reviews_from_json(nd2, name)
                    else:
                        pr = extract_reviews_html(page_soup, name)
                    all_reviews.extend(pr)
                    print(f"  Page {page}: {len(pr)} reviews extracted")
        else:
            print(f"  Could not fetch reviews for {name}")

        # --- QUESTIONS ---
        questions_url = f"{BASE}/{slug}/questions/"
        print(f"  Fetching questions page 1...")
        soup, raw_html = fetch_page(questions_url)
        save_debug(slug, "questions", 1, raw_html)
        time.sleep(DELAY)

        if soup:
            nd = get_next_data(soup)
            max_page = 1

            if nd:
                print("  [info] Found __NEXT_DATA__ JSON - using JSON extraction")
                page_questions, json_pages = extract_questions_from_json(nd, name)
                if json_pages:
                    max_page = json_pages
                else:
                    max_page = get_max_page_html(soup)
            else:
                print("  [info] No __NEXT_DATA__ - falling back to HTML parsing")
                page_questions = extract_questions_html(soup, name)
                max_page = get_max_page_html(soup)

            all_questions.extend(page_questions)
            print(f"  Found {max_page} question page(s)")
            print(f"  Page 1: {len(page_questions)} questions extracted")

            for page in range(2, max_page + 1):
                page_url = f"{questions_url}?page={page}"
                print(f"  Fetching questions page {page}/{max_page}...")
                page_soup, page_html = fetch_page(page_url)
                save_debug(slug, "questions", page, page_html)
                time.sleep(DELAY)

                if page_soup:
                    nd2 = get_next_data(page_soup)
                    if nd2:
                        pq, _ = extract_questions_from_json(nd2, name)
                    else:
                        pq = extract_questions_html(page_soup, name)
                    all_questions.extend(pq)
                    print(f"  Page {page}: {len(pq)} questions extracted")
        else:
            print(f"  Could not fetch questions for {name}")

    return all_reviews, all_questions


# ---------------------------------------------------------------------------
# Excel output
# ---------------------------------------------------------------------------

def write_xlsx(reviews, questions, filename="appsumo_reviews_questions.xlsx"):
    wb = Workbook()

    hfont = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    hfill = PatternFill("solid", fgColor="2F5496")
    halign = Alignment(horizontal="center", vertical="center", wrap_text=True)
    dfont = Font(name="Arial", size=10)
    dalign = Alignment(vertical="top", wrap_text=True)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(bottom=thin)

    # --- Reviews Tab ---
    ws = wb.active
    ws.title = "Reviews"
    rev_headers = ["Product", "Reviewer", "Rating", "Date", "Title",
                   "Review Text", "Founder Replied"]

    for col, h in enumerate(rev_headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = hfont
        c.fill = hfill
        c.alignment = halign

    for r, rev in enumerate(reviews, 2):
        vals = [rev["product"], rev["reviewer"], rev["rating"], rev["date"],
                rev["title"], rev["body"], rev["founder_replied"]]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.font = dfont
            cell.alignment = dalign
            cell.border = border

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 45
    ws.column_dimensions["F"].width = 80
    ws.column_dimensions["G"].width = 14
    ws.auto_filter.ref = f"A1:G{len(reviews)+1}"
    ws.freeze_panes = "A2"

    # --- Questions Tab ---
    ws2 = wb.create_sheet("Questions")
    q_headers = ["Product", "Asker", "Date", "Question", "Answer"]

    for col, h in enumerate(q_headers, 1):
        c = ws2.cell(row=1, column=col, value=h)
        c.font = hfont
        c.fill = hfill
        c.alignment = halign

    for r, q in enumerate(questions, 2):
        vals = [q["product"], q["asker"], q["date"],
                q["question"], q["answer"]]
        for c, val in enumerate(vals, 1):
            cell = ws2.cell(row=r, column=c, value=val)
            cell.font = dfont
            cell.alignment = dalign
            cell.border = border

    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["C"].width = 16
    ws2.column_dimensions["D"].width = 60
    ws2.column_dimensions["E"].width = 60
    ws2.auto_filter.ref = f"A1:E{len(questions)+1}"
    ws2.freeze_panes = "A2"

    # --- Summary Tab ---
    ws3 = wb.create_sheet("Summary")
    ws3.cell(row=1, column=1, value="Product").font = hfont
    ws3.cell(row=1, column=1).fill = hfill
    ws3.cell(row=1, column=2, value="Reviews Count").font = hfont
    ws3.cell(row=1, column=2).fill = hfill
    ws3.cell(row=1, column=3, value="Questions Count").font = hfont
    ws3.cell(row=1, column=3).fill = hfill

    products_seen = {}
    for rev in reviews:
        products_seen.setdefault(rev["product"], {"reviews": 0, "questions": 0})
        products_seen[rev["product"]]["reviews"] += 1
    for q in questions:
        products_seen.setdefault(q["product"], {"reviews": 0, "questions": 0})
        products_seen[q["product"]]["questions"] += 1

    for r, (prod, counts) in enumerate(sorted(products_seen.items()), 2):
        ws3.cell(row=r, column=1, value=prod).font = dfont
        ws3.cell(row=r, column=2, value=counts["reviews"]).font = dfont
        ws3.cell(row=r, column=3, value=counts["questions"]).font = dfont

    ws3.column_dimensions["A"].width = 30
    ws3.column_dimensions["B"].width = 16
    ws3.column_dimensions["C"].width = 16

    wb.save(filename)
    print(f"\nSaved to {filename}")
    print(f"Total reviews: {len(reviews)}")
    print(f"Total questions: {len(questions)}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    print("AppSumo HR Deals Scraper")
    print("=" * 60)
    print(f"Scraping {len(PRODUCTS)} products...")
    print(f"Delay between requests: {DELAY}s")
    if DEBUG:
        print("[debug mode] Raw HTML will be saved to debug_*.html files")
    print()

    reviews, questions = scrape_all()
    write_xlsx(reviews, questions)

    print("\nDone! Open appsumo_reviews_questions.xlsx to see results.")
