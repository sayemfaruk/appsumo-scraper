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
"""

import requests
import time
import re
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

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
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}

DELAY = 1.5  # seconds between requests to be polite


def fetch_page(url):
    """Fetch a page and return BeautifulSoup object, or None on failure."""
    try:
        resp = requests.get(url, headers=HEADERS, timeout=30)
        if resp.status_code == 200:
            return BeautifulSoup(resp.text, "html.parser")
        print(f"  HTTP {resp.status_code} for {url}")
    except Exception as e:
        print(f"  Error fetching {url}: {e}")
    return None


def get_max_page(soup):
    """Extract max page number from pagination links."""
    pages = set()
    for a in soup.find_all("a", href=True):
        m = re.search(r'\?page=(\d+)', a["href"])
        if m:
            pages.add(int(m.group(1)))
    return max(pages) if pages else 1


def extract_reviews(soup, product_name):
    """Extract review data from a reviews page."""
    reviews = []

    # Look for review containers - AppSumo uses various structures
    # Try multiple selectors to find review blocks
    review_blocks = soup.find_all("div", {"data-testid": re.compile(r"review", re.I)})

    if not review_blocks:
        # Fallback: look for sections with star ratings and review text
        # AppSumo reviews typically have a title, rating, date, and body
        # We'll parse the text content more broadly
        text = soup.get_text(separator="\n", strip=True)
        lines = text.split("\n")

        i = 0
        while i < len(lines):
            # Look for patterns: username, date, title, review body
            # Reviews often follow pattern: "Posted: DATE" or "DATE" near a star rating
            line = lines[i].strip()

            # Check for "Showing X - Y of Z reviews" to confirm we're on reviews page
            if "Showing" in line and "reviews" in line:
                i += 1
                continue

            # Look for taco/star rating indicators followed by date patterns
            date_match = re.search(
                r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2},\s+\d{4}',
                line
            )
            if date_match:
                date_str = date_match.group(0)
                # The title is typically on the next line or nearby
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
                    # Username is often a link text before the date
                    if l and not any(skip in l.lower() for skip in
                                     ["verified", "deals bought", "member since",
                                      "taco", "star", "see detail"]):
                        if len(l) < 40 and l not in ["Founder Team", "PLUS"]:
                            reviewer = l

                # Search forward for title and body
                for j in range(i + 1, min(len(lines), i + 30)):
                    l = lines[j].strip()
                    if not title and l and len(l) > 5 and l not in ["Read less", "Read more"]:
                        title = l
                    elif title and not body and l and len(l) > 20:
                        body = l[:500]  # Cap at 500 chars
                        break
                    if "Founder Team" in l:
                        founder_replied = "Yes"
                        break

                # Check for founder reply in nearby lines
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


def extract_questions(soup, product_name):
    """Extract question data from a questions page."""
    questions = []
    text = soup.get_text(separator="\n", strip=True)

    # Check if there are actually questions
    if "No one has asked a question" in text:
        return questions

    lines = text.split("\n")
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        # Questions typically have a date and Q&A format
        date_match = re.search(
            r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2},\s+\d{4}',
            line
        )
        if date_match and i > 0:
            date_str = date_match.group(0)
            # Look for question text nearby
            question_text = ""
            answer_text = ""
            asker = ""

            for j in range(max(0, i - 3), i):
                l = lines[j].strip()
                if l and len(l) > 10 and "?" in l:
                    question_text = l[:500]
                elif l and len(l) < 30:
                    asker = l

            # Look for answer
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
        soup = fetch_page(reviews_url)
        time.sleep(DELAY)

        if soup:
            max_page = get_max_page(soup)
            print(f"  Found {max_page} review pages")

            page_reviews = extract_reviews(soup, name)
            all_reviews.extend(page_reviews)
            print(f"  Page 1: {len(page_reviews)} reviews extracted")

            for page in range(2, max_page + 1):
                page_url = f"{reviews_url}?page={page}"
                print(f"  Fetching reviews page {page}/{max_page}...")
                page_soup = fetch_page(page_url)
                time.sleep(DELAY)

                if page_soup:
                    page_reviews = extract_reviews(page_soup, name)
                    all_reviews.extend(page_reviews)
                    print(f"  Page {page}: {len(page_reviews)} reviews extracted")
        else:
            print(f"  Could not fetch reviews for {name}")

        # --- QUESTIONS ---
        questions_url = f"{BASE}/{slug}/questions/"
        print(f"  Fetching questions page 1...")
        soup = fetch_page(questions_url)
        time.sleep(DELAY)

        if soup:
            max_page = get_max_page(soup)
            print(f"  Found {max_page} question pages")

            page_questions = extract_questions(soup, name)
            all_questions.extend(page_questions)
            print(f"  Page 1: {len(page_questions)} questions extracted")

            for page in range(2, max_page + 1):
                page_url = f"{questions_url}?page={page}"
                print(f"  Fetching questions page {page}/{max_page}...")
                page_soup = fetch_page(page_url)
                time.sleep(DELAY)

                if page_soup:
                    page_questions = extract_questions(page_soup, name)
                    all_questions.extend(page_questions)
                    print(f"  Page {page}: {len(page_questions)} questions extracted")
        else:
            print(f"  Could not fetch questions for {name}")

    return all_reviews, all_questions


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
    rev_headers = ["Product", "Reviewer", "Rating", "Date", "Title", "Review Text", "Founder Replied"]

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

    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 16
    ws.column_dimensions['E'].width = 45
    ws.column_dimensions['F'].width = 80
    ws.column_dimensions['G'].width = 14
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
        vals = [q["product"], q["asker"], q["date"], q["question"], q["answer"]]
        for c, val in enumerate(vals, 1):
            cell = ws2.cell(row=r, column=c, value=val)
            cell.font = dfont
            cell.alignment = dalign
            cell.border = border

    ws2.column_dimensions['A'].width = 20
    ws2.column_dimensions['B'].width = 18
    ws2.column_dimensions['C'].width = 16
    ws2.column_dimensions['D'].width = 60
    ws2.column_dimensions['E'].width = 60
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

    ws3.column_dimensions['A'].width = 30
    ws3.column_dimensions['B'].width = 16
    ws3.column_dimensions['C'].width = 16

    wb.save(filename)
    print(f"\nSaved to {filename}")
    print(f"Total reviews: {len(reviews)}")
    print(f"Total questions: {len(questions)}")


if __name__ == "__main__":
    print("AppSumo HR Deals Scraper")
    print("=" * 60)
    print(f"Scraping {len(PRODUCTS)} products...")
    print(f"Delay between requests: {DELAY}s")
    print()

    reviews, questions = scrape_all()
    write_xlsx(reviews, questions)

    print("\nDone! Open appsumo_reviews_questions.xlsx to see results.")
