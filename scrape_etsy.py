"""
Etsy Shop Scraper — General-purpose scraper that extracts rich data from Etsy store pages.
Uses nodriver (undetected Chrome) in visible mode to bypass DataDome anti-bot protection.
Pulls shop info, owner details, sales stats, ratings, social links, listings, and contact emails.
"""
import asyncio
import json
import re
import csv
import sys
import time
import random
import requests
from pathlib import Path
from datetime import datetime
import nodriver as uc
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUTPUT_DIR = Path(__file__).parent / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

DELAY_MIN = 4.0
DELAY_MAX = 8.0


def extract_json_ld(page_content):
    blocks = []
    for match in re.finditer(
        r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>',
        page_content, re.DOTALL
    ):
        try:
            data = json.loads(match.group(1))
            blocks.append(data)
        except (json.JSONDecodeError, TypeError):
            continue
    return blocks


def extract_shop_data(page_content, url):
    data = {
        "shop_url": url,
        "shop_name": "",
        "shop_id": "",
        "owner_name": "",
        "location": "",
        "tagline": "",
        "description": "",
        "member_since": "",
        "total_sales": "",
        "star_rating": "",
        "review_count": "",
        "total_listings": "",
        "is_star_seller": False,
        "shop_logo_url": "",
        "website_link": "",
        "contact_email": "",
        "instagram": "",
        "facebook": "",
        "pinterest": "",
        "twitter": "",
        "tiktok": "",
        "other_social": "",
        "top_sections": "",
    }

    json_ld_blocks = extract_json_ld(page_content)
    for block in json_ld_blocks:
        block_type = block.get("@type", "")

        if block_type == "Organization":
            data["shop_name"] = block.get("name", "")
            data["shop_logo_url"] = block.get("logo", "")
            data["location"] = block.get("location", "")
            data["tagline"] = block.get("slogan", "")
            data["description"] = block.get("description", "")[:300]
            rating_obj = block.get("aggregateRating", {})
            if rating_obj:
                data["star_rating"] = str(rating_obj.get("ratingValue", ""))
                data["review_count"] = str(rating_obj.get("reviewCount", ""))

        elif block_type == "ItemList":
            items = block.get("itemListElement", [])
            if items:
                data["total_listings"] = str(len(items))

    if not data["shop_name"]:
        match = re.search(r'<meta\s+property="og:title"\s+content="([^"]+)"', page_content)
        if match:
            data["shop_name"] = match.group(1).replace(" - Etsy", "")

    id_match = re.search(r'data-shop-id="(\d+)"', page_content)
    if id_match:
        data["shop_id"] = id_match.group(1)
    else:
        ios_match = re.search(r'content="etsy://shop/(\d+)"', page_content)
        if ios_match:
            data["shop_id"] = ios_match.group(1)

    if not data["shop_id"]:
        js_id = re.search(r'"shopId"\s*:\s*(\d+)', page_content)
        if js_id:
            data["shop_id"] = js_id.group(1)

    owner_match = re.search(r'/people/[^"]+">([^<]+)</a>', page_content)
    if owner_match:
        data["owner_name"] = owner_match.group(1).strip()
    if not data["owner_name"]:
        js_owner = re.search(r'"shopOwnerName"\s*:\s*"([^"]+)"', page_content)
        if js_owner:
            data["owner_name"] = js_owner.group(1)

    sales_match = re.search(r'([\d,]+)\s+sales?', page_content, re.I)
    if sales_match:
        data["total_sales"] = sales_match.group(1).replace(",", "")

    member_match = re.search(r'(?:On Etsy since|Member since|Etsian since)\s+(\d{4})', page_content, re.I)
    if member_match:
        data["member_since"] = member_match.group(1)

    data["is_star_seller"] = bool(re.search(r'star.seller.badge|StarSeller|"starSeller"\s*:\s*true|aria-label="Star Seller"', page_content, re.I))

    social_patterns = {
        "instagram": r'href="(https?://(?:www\.)?instagram\.com/[^"]+)"',
        "facebook": r'href="(https?://(?:www\.)?facebook\.com/(?!2008/)[^"]+)"',
        "pinterest": r'href="(https?://(?:www\.)?pinterest\.com/[^"]+)"',
        "twitter": r'href="(https?://(?:www\.)?(?:twitter|x)\.com/[^"]+)"',
        "tiktok": r'href="(https?://(?:www\.)?tiktok\.com/[^"]+)"',
    }
    for platform, pattern in social_patterns.items():
        match = re.search(pattern, page_content, re.I)
        if match:
            data[platform] = match.group(1)

    website_candidates = re.findall(r'href="(https?://[^"]+)"', page_content)
    skip_domains = {
        "etsy.com", "etsystatic.com", "instagram.com", "facebook.com",
        "pinterest.com", "twitter.com", "x.com", "tiktok.com",
        "google.com", "youtube.com", "amazon.com", "ebay.com",
        "w3.org", "schema.org", "cloudflare.com", "googleapis.com",
        "gstatic.com", "doubleclick.net", "bing.com", "braintreegateway.com",
        "paypal.com", "apple.com", "microsoft.com", "transcend-cdn.com",
        "googletagmanager.com", "captcha-delivery.com",
    }
    for href in website_candidates:
        try:
            domain = re.search(r'https?://(?:www\.)?([^/]+)', href).group(1).lower()
            if not any(s in domain for s in skip_domains):
                data["website_link"] = href
                break
        except (AttributeError, IndexError):
            continue

    sections = re.findall(r'section_id=\d+[^"]*">([^<]+)</a>', page_content)
    seen = []
    for s in sections:
        s = s.strip()
        if s and s not in seen:
            seen.append(s)
    data["top_sections"] = " | ".join(seen[:10])

    return data


def find_emails_on_website(url, timeout=10):
    if not url:
        return ""
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "text/html",
    }
    try:
        resp = requests.get(url, headers=headers, timeout=timeout, allow_redirects=True)
        resp.raise_for_status()
        emails = set(re.findall(
            r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}",
            resp.text
        ))
        junk_domains = {"wixpress.com", "sentry.io", "example.com", "email.com",
                "domain.com", "yoursite.com", "yourdomain.com", "test.com",
                "w3.org", "schema.org", "googleapis.com", "google.com",
                "sentry-next.wixpress.com", "wix.com", "infegy.com",
                "xyz.com", "placeholder.com", "shopify.com"}
        junk_extensions = {".jpg", ".jpeg", ".png", ".gif", ".svg", ".webp",
                          ".css", ".js", ".ico", ".woff", ".woff2", ".ttf"}
        cleaned = []
        for e in emails:
            lower = e.lower()
            if any(j in lower for j in junk_domains):
                continue
            if any(lower.endswith(ext) for ext in junk_extensions):
                continue
            if "u003e" in lower or "@2x" in lower or "@3x" in lower:
                continue
            # Skip retina image patterns (500x@2x, _300x@, etc.)
            if re.search(r'\d+x@', lower):
                continue
            # Skip if the local part looks like a filename (has underscores + numbers typical of assets)
            local_part = lower.split("@")[0]
            if re.search(r'_\d+x$', local_part) or re.search(r'^\w+-\w+@\d+', lower):
                continue
            # Must have a real TLD, not a version number
            domain_part = lower.split("@")[1]
            tld = domain_part.split(".")[-1]
            if tld.isdigit() or len(tld) > 10:
                continue
            cleaned.append(e)
        return ", ".join(sorted(cleaned)[:5])
    except Exception:
        return ""


def save_to_excel(results, filename):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Etsy Shops"

    columns = [
        ("Shop Name", 25),
        ("Shop URL", 35),
        ("Owner Name", 20),
        ("Location", 25),
        ("Total Sales", 14),
        ("Star Rating", 12),
        ("Review Count", 14),
        ("Total Listings", 14),
        ("Star Seller", 12),
        ("Member Since", 14),
        ("Tagline", 40),
        ("Website", 35),
        ("Contact Email", 30),
        ("Instagram", 30),
        ("Facebook", 30),
        ("Pinterest", 30),
        ("Twitter/X", 30),
        ("TikTok", 30),
        ("Top Sections", 50),
    ]

    header_fill = PatternFill(start_color="F97316", end_color="F97316", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    link_font = Font(name="Calibri", size=10, color="0563C1", underline="single")
    data_font = Font(name="Calibri", size=10)
    thin_border = Border(bottom=Side(style="thin", color="E0E0E0"))

    for col_idx, (header, width) in enumerate(columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[1].height = 30
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}1"
    ws.freeze_panes = "A2"

    field_keys = [
        "shop_name", "shop_url", "owner_name", "location",
        "total_sales", "star_rating", "review_count", "total_listings",
        "is_star_seller", "member_since", "tagline", "website_link",
        "contact_email", "instagram", "facebook", "pinterest", "twitter",
        "tiktok", "top_sections",
    ]

    link_columns = {2, 12, 14, 15, 16, 17, 18}

    for row_idx, shop in enumerate(results, 2):
        bg = PatternFill(start_color="FFF7ED", end_color="FFF7ED", fill_type="solid") if row_idx % 2 == 0 else None
        for col_idx, key in enumerate(field_keys, 1):
            value = shop.get(key, "")
            if key == "is_star_seller":
                value = "Yes" if value else "No"
            cell = ws.cell(row=row_idx, column=col_idx, value=str(value) if value else "")
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=(col_idx in {12, 20}))
            if bg:
                cell.fill = bg
            if col_idx in link_columns and value and str(value).startswith("http"):
                cell.hyperlink = str(value)
                cell.font = link_font

    ws_stats = wb.create_sheet("Summary", 0)
    stats_fill = PatternFill(start_color="1B1B1B", end_color="1B1B1B", fill_type="solid")
    stats_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")

    stat_labels = ["Total Shops", "With Emails", "With Websites", "Star Sellers", "Avg Rating", "Total Sales"]
    total = len(results)
    with_emails = sum(1 for r in results if r.get("contact_email"))
    with_websites = sum(1 for r in results if r.get("website_link"))
    star_sellers = sum(1 for r in results if r.get("is_star_seller"))
    ratings = [float(r["star_rating"]) for r in results if r.get("star_rating") and r["star_rating"].replace(".", "").isdigit()]
    avg_rating = f"{sum(ratings) / len(ratings):.1f}" if ratings else "N/A"
    total_sales_all = sum(int(r.get("total_sales", 0) or 0) for r in results)
    stat_values = [total, with_emails, with_websites, star_sellers, avg_rating, f"{total_sales_all:,}"]

    for col, (label, val) in enumerate(zip(stat_labels, stat_values), 1):
        hcell = ws_stats.cell(row=1, column=col, value=label)
        hcell.fill = stats_fill
        hcell.font = stats_font
        hcell.alignment = Alignment(horizontal="center")
        vcell = ws_stats.cell(row=2, column=col, value=str(val))
        vcell.font = Font(name="Calibri", size=14, bold=True, color="F97316")
        vcell.alignment = Alignment(horizontal="center")
        ws_stats.column_dimensions[get_column_letter(col)].width = 22

    filepath = OUTPUT_DIR / filename
    wb.save(filepath)
    print(f"\nSaved to {filepath}")
    return filepath


def load_shop_urls(source):
    if source == "demo":
        return [
            "https://www.etsy.com/shop/TheBeadChest",
            "https://www.etsy.com/shop/CaitlynMinimalist",
            "https://www.etsy.com/shop/ModParty",
            "https://www.etsy.com/shop/PlannerKate1",
            "https://www.etsy.com/shop/MignonandMignon",
            "https://www.etsy.com/shop/Personalizationlab",
            "https://www.etsy.com/shop/TomDesign",
            "https://www.etsy.com/shop/Pegai",
            "https://www.etsy.com/shop/SilverRainSilver",
            "https://www.etsy.com/shop/LilyDailyBoutique",
            "https://www.etsy.com/shop/WarungBeads",
            "https://www.etsy.com/shop/SeedGeeks",
            "https://www.etsy.com/shop/OuferJewelry",
            "https://www.etsy.com/shop/Beadboat1",
            "https://www.etsy.com/shop/Wunderwunsch",
            "https://www.etsy.com/shop/PaperSceneCo",
            "https://www.etsy.com/shop/MugvoyageCo",
            "https://www.etsy.com/shop/Stonesdirect",
            "https://www.etsy.com/shop/IndiePattern",
            "https://www.etsy.com/shop/CrcbeadsShop",
        ]

    path = Path(source)
    if path.exists():
        urls = []
        with open(path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                if not line.startswith("http"):
                    line = f"https://www.etsy.com/shop/{line}"
                urls.append(line)
        return urls

    return [f"https://www.etsy.com/shop/{source}"]


async def scrape_shops(urls, skip_emails=False):
    results = []
    browser = await uc.start(headless=False)

    for i, url in enumerate(urls, 1):
        shop_name = url.rstrip("/").split("/")[-1]
        print(f"[{i}/{len(urls)}] Scraping {shop_name}...")

        try:
            page = await browser.get(url)
            await page.sleep(5)
            content = await page.get_content()

            if len(content) < 5000 or "captcha" in content.lower()[:3000]:
                print(f"  Got CAPTCHA/blocked, waiting longer...")
                await page.sleep(10)
                content = await page.get_content()

            if len(content) < 5000:
                print(f"  SKIP: page too small ({len(content)} bytes), likely blocked")
                continue

            if '"@type":"Organization"' not in content and "'@type':'Organization'" not in content:
                if 'application/ld+json' not in content or 'favorite items' in content.lower():
                    print(f"  SKIP: not a shop page (redirected or closed)")
                    continue

            data = extract_shop_data(content, url)

            if not data.get("total_sales"):
                data["total_sales"] = "0"
            if not data.get("location"):
                data["location"] = "Not listed"

            if not skip_emails and data.get("website_link"):
                print(f"  Checking website for emails: {data['website_link'][:60]}")
                data["contact_email"] = find_emails_on_website(data["website_link"])

            results.append(data)
            sales = data.get("total_sales", "?")
            rating = data.get("star_rating", "?")
            email = data.get("contact_email", "")
            star = " [Star Seller]" if data.get("is_star_seller") else ""
            print(f"  -> {data.get('shop_name', '?')} | {sales} sales | {rating}*{star} | email: {email or 'none'}")

        except Exception as e:
            print(f"  ERROR: {e}")

        if i < len(urls):
            delay = random.uniform(DELAY_MIN, DELAY_MAX)
            await asyncio.sleep(delay)

    browser.stop()
    return results


def main():
    source = sys.argv[1] if len(sys.argv) > 1 else "demo"
    skip_emails = "--no-emails" in sys.argv

    print("=" * 60)
    print("  ETSY SHOP SCRAPER  (nodriver)")
    print("=" * 60)

    urls = load_shop_urls(source)
    print(f"\nLoaded {len(urls)} shop URLs")
    print(f"Email extraction: {'OFF' if skip_emails else 'ON'}")
    print()

    results = asyncio.run(scrape_shops(urls, skip_emails))

    print(f"\n{'=' * 60}")
    print(f"  RESULTS: {len(results)}/{len(urls)} shops scraped")
    print(f"{'=' * 60}")

    if results:
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        excel_file = f"Etsy_Shops_{timestamp}.xlsx"

        save_to_excel(results, excel_file)

        csv_path = OUTPUT_DIR / f"Etsy_Shops_{timestamp}.csv"
        exclude_keys = {"shop_id", "shop_logo_url"}
        csv_keys = [k for k in results[0].keys() if k not in exclude_keys]
        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=csv_keys, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(results)
        print(f"CSV backup: {csv_path}")

        json_path = OUTPUT_DIR / f"Etsy_Shops_{timestamp}.json"
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(results, f, indent=2, ensure_ascii=False)
        print(f"JSON backup: {json_path}")

        with_emails = sum(1 for r in results if r.get("contact_email"))
        with_websites = sum(1 for r in results if r.get("website_link"))
        print(f"\nStats:")
        print(f"  Shops scraped:  {len(results)}")
        print(f"  With websites:  {with_websites}")
        print(f"  With emails:    {with_emails}")


if __name__ == "__main__":
    main()
