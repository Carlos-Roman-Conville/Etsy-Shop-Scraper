# Etsy Shop Scraper

Extracts complete shop profiles from Etsy store pages — owner details, sales history, ratings, listings, social links, and contact emails.

Built for lead generation and competitor research, where you need structured data on many shops rather than a handful looked up by hand.

## What it pulls

| Field group | Examples |
|---|---|
| Shop | Name, URL, location, opening date, announcement |
| Owner | Display name, bio, join date |
| Performance | Total sales, review count, average rating |
| Listings | Titles, prices, URLs, thumbnails |
| Contact | Email addresses found on the shop page and linked sites |
| Social | Instagram, Facebook, Pinterest, external website |

## Why undetected Chrome

Etsy runs DataDome bot protection, which blocks `requests` and standard Selenium immediately. This uses `nodriver` in visible mode, driving a real Chrome profile so the check passes without fingerprint spoofing.

Practical consequence: it runs at human pace, not at scale. That is the right tradeoff for building a qualified list of a few hundred shops.

## Setup

```bash
pip install -r requirements.txt
```

Create a `.env`:

```
OUTPUT_DIR=./output
```

## Usage

```bash
python scrape_etsy.py
```

Output lands in `output/` as structured JSON, ready to flatten into CSV or Excel.

## Stack

Python · nodriver (undetected Chrome) · asyncio

## Notes

Respect Etsy's terms of service and robots.txt. Built for research on publicly visible shop pages at reasonable volume, not bulk harvesting.
