
import argparse
import json
import logging
import re
import time
from typing import List, Set
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode

from playwright.sync_api import sync_playwright
import openpyxl
from openpyxl.styles import Font, Alignment

import utils.transport
import utils.session
# ------------------ LOGGING ------------------ #
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# ------------------ REGEX ------------------ #
PHONE_REGEXES = [
    r"\+995\s*\d{3}\s*\d{3}\s*\d{3}",
    r"\+995\d{9}",
    r"995\s*\d{3}\s*\d{3}\s*\d{3}",
    r"995\d{9}",
    r"\b5\d{8}\b",
    r"\b\d{3}\s*\d{3}\s*\d{3}\b",
    r"\b5\d{2}\s*\d{3}\s*\d{3}\b",
    r"\b5\d{2}\d{3}\d{3}\b",
    r"\b\d{2}\s*\d{3}\s*\d{3}\b",
    r"\b\d{2}\d{3}\d{3}\b",
    r"\+\d{1,3}\s*\d{1,4}\s*\d{1,4}\s*\d{1,4}",
    r"\b\d{10,15}\b",
]

# ------------------ HELPERS ------------------ #
def normalize_phone(phone: str) -> str:
    digits = re.sub(r"\D+", "", phone)
    if len(digits) == 9 and digits.startswith("5"):
        return f"995{digits}"
    if digits.startswith("995") and len(digits) >= 12:
        return digits[:12]
    return digits

def extract_phones_from_text(text: str) -> List[str]:
    found, seen = [], set()
    for pattern in PHONE_REGEXES:
        for match in re.findall(pattern, text):
            norm = normalize_phone(match)
            if norm and norm not in seen:
                seen.add(norm)
                found.append(norm)
    return found

def add_phone(results, seen, phone, owner):
    if phone and phone not in seen:
        seen.add(phone)
        results["phones"].append(phone)
        results["records"].append({"number": phone, "owner": owner})
        logger.info(f"✅ Found phone: {phone} | Owner: {owner}")

# ------------------ PAGE HELPERS ------------------ #
def collect_listing_urls_from_search(page) -> List[str]:
    urls = []
    anchors = page.locator('a[href*="/ka/"], a[href*="/en/"]')
    for i in range(min(anchors.count(), 500)):
        href = anchors.nth(i).get_attribute('href')
        if href and any(seg.isdigit() and len(seg) >= 5 for seg in href.strip("/").split("/")):
            urls.append(href if href.startswith("http") else f"https://www.myhome.ge{href}")
    return list(dict.fromkeys(urls))  # Dedup

def build_page_url(base_url: str, page_num: int) -> str:
    parts = urlsplit(base_url)
    q_items = [(k, v) for k, v in parse_qsl(parts.query, keep_blank_values=True) if k.lower() != "page"]
    q_items.append(("page", str(page_num)))
    return urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(q_items, doseq=True), parts.fragment))

def collect_all_listing_urls(page, base_search_url) -> List[str]:
    all_urls, seen = [], set()
    for page_num in range(1, 2000):
        page_url = build_page_url(base_search_url, page_num)
        logger.info(f"🔍 Collecting page {page_num}: {page_url}")
        page.goto(page_url, wait_until="domcontentloaded", timeout=90000)
        time.sleep(2)
        urls = collect_listing_urls_from_search(page)
        new_urls = [u for u in urls if u not in seen]
        seen.update(new_urls)
        all_urls.extend(new_urls)
        if not new_urls:
            break
    return all_urls
    

def reveal_and_collect_phones(page, results, seen):
    owner_name = page.title()[:200]

  
    try:
        page.wait_for_load_state("networkidle", timeout=30000)
    except Exception:
        logger.warning("⚠️ Page did not reach network idle state")

   
    phones_found = extract_all_visible_phones(page)
    
    for phone in phones_found:
        if phone not in seen:
            seen.add(phone)
            results["phones"].append(phone)
            results["records"].append({"number": phone, "owner": owner_name})
            logger.info(f"✅ Found phone: {phone} | Owner: {owner_name}")

def extract_all_visible_phones(page):
   
    phones = set()
    
 
    phone_pattern = r"(?:\+?995\s*)?[5-9]\d{2}\s*\d{3}\s*\d{3}"
    
    try:
        
        buttons = page.locator("button")
        for i in range(buttons.count()):
            btn = buttons.nth(i)
            try:
               
                text = btn.inner_text() or ""
                found_phones = re.findall(phone_pattern, text)
                for phone in found_phones:
                    clean_phone = normalize_phone_number(phone)
                    if clean_phone:
                        phones.add(clean_phone)
                
               
                name_attr = btn.get_attribute("name") or ""
                found_phones = re.findall(phone_pattern, name_attr)
                for phone in found_phones:
                    clean_phone = normalize_phone_number(phone)
                    if clean_phone:
                        phones.add(clean_phone)
                
                
                aria_label = btn.get_attribute("aria-label") or ""
                found_phones = re.findall(phone_pattern, aria_label)
                for phone in found_phones:
                    clean_phone = normalize_phone_number(phone)
                    if clean_phone:
                        phones.add(clean_phone)
                        
            except Exception as e:
                logger.debug(f"Error checking button {i}: {e}")
                continue
        

        page_text = page.locator('body').inner_text()
        found_phones = re.findall(phone_pattern, page_text)
        for phone in found_phones:
            clean_phone = normalize_phone_number(phone)
            if clean_phone:
                phones.add(clean_phone)
        
   
        tel_links = page.locator("a[href*='tel:']")
        for i in range(tel_links.count()):
            link = tel_links.nth(i)
            try:
                href = link.get_attribute("href") or ""
            
                tel_number = href.replace("tel:", "").replace("+", "").replace("-", "").replace(" ", "")
                if tel_number.startswith("995") and len(tel_number) >= 12:
                    phones.add(tel_number)
            except Exception as e:
                logger.debug(f"Error checking tel link {i}: {e}")
                continue
                
    except Exception as e:
        logger.warning(f"Error extracting phones: {e}")
    
    return list(phones)

def normalize_phone_number(phone):
  
    clean_phone = re.sub(r'[^\d+]', '', phone)
    
    # Remove + if present
    clean_phone = clean_phone.replace('+', '')
    
    # Ensure it starts with 995
    if not clean_phone.startswith('995'):
        if len(clean_phone) == 9 and clean_phone[0] in '56789':  
            clean_phone = '995' + clean_phone
        else:
            return None  
    
  
    if len(clean_phone) == 12 and clean_phone.startswith('995'):
        return clean_phone

# ------------------ MAIN SCRAPER ------------------ #
def run_scraper(search_url=None, urls_file=None):
    results = {"phones": [], "records": [], "total_phones": 0, "urls_processed": 0}

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Linux; Android 6.0; Nexus 5) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/138 Mobile Safari/537.36"
        )
        page = context.new_page()

        seen_phones: Set[str] = set()

        # API phone capture
        def on_response(response):
            try:
                if "/v1/statements/phone/show" in response.url and response.request.method == "POST" and response.status == 200:
                    text = json.dumps(response.json())
                    for phone in extract_phones_from_text(text):
                        add_phone(results, seen_phones, phone, "")
            except Exception:
                pass

        page.on("response", on_response)

        # Collect URLs
        if urls_file:
            with open(urls_file, "r", encoding="utf-8") as f:
                urls = [line.strip() for line in f if line.strip()]
        elif search_url:
            page.goto(search_url, wait_until="domcontentloaded", timeout=90000)
            urls = collect_all_listing_urls(page, search_url)
        else:
            logger.error("❌ No input provided.")
            return results

        # Process each listing
        for idx, url in enumerate(urls, 1):
            logger.info(f"[{idx}/{len(urls)}] Visiting {url}")
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=90000)
                reveal_and_collect_phones(page, results, seen_phones)
                results["urls_processed"] += 1
            except Exception as e:
                logger.warning(f"⚠️ Failed {url}: {e}")

        browser.close()

    results["total_phones"] = len(results["phones"])

    # Save Excel
    ts = time.strftime("%Y%m%d_%H%M%S")
    excel_path = f"owner_phones_{ts}.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["No", "Number", "Owner"])
    for i, rec in enumerate(results["records"], 1):
        ws.append([i, rec["number"], rec["owner"]])
    for col in ["A", "B", "C"]:
        ws.column_dimensions[col].width = 20
    wb.save(excel_path)

    # Save JSON
    with open("owner_results.json", "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2, ensure_ascii=False)

    logger.info(f"💾 Saved Excel: {excel_path}")
    logger.info("💾 Saved JSON: owner_results.json")
    return results

# ------------------ ENTRY POINT ------------------ #
if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--search-url", type=str, help="Search results URL")
    parser.add_argument("--urls", type=str, help="File with listing URLs")
    args = parser.parse_args()
    run_scraper(args.search_url, args.urls)
