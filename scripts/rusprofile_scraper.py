#!/usr/bin/env python3
import argparse
import os
import re
import sys
from datetime import datetime
from typing import Optional, List

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


RUSPROFILE_ENTRY_URL = "https://www.rusprofile.ru/articles/yridicheskiy-adres"
SEARCH_URL_TEMPLATE = "https://www.rusprofile.ru/search?query={query}"


def open_or_create_workbook(path: str) -> tuple[Workbook, Worksheet]:
    if os.path.exists(path):
        wb = load_workbook(path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "data"
        ws.append([
            "timestamp",
            "query",
            "company_name",
            "legal_address",
            "company_url",
        ])
    return wb, ws


def normalize_space(s: Optional[str]) -> str:
    if not s:
        return ""
    return re.sub(r"\s+", " ", s).strip()


def looks_like_generic_landing(page) -> bool:
    try:
        body_text = page.locator("body").inner_text(timeout=2000)
    except Exception:
        return False
    snippet = "информация о российских юридических лицах и предпринимателях"
    if snippet in body_text.lower():
        return True
    # Also consider the exact entry URL as suspicious after a search attempt
    if page.url.rstrip("/") == RUSPROFILE_ENTRY_URL.rstrip("/"):
        return True
    return False


def extract_company_name(page) -> str:
    # Try a few likely places
    selectors = [
        "h1",
        "h1 span",
        "css=[itemprop='name']",
        "css=meta[property='og:title']",
    ]
    for sel in selectors:
        try:
            loc = page.locator(sel)
            if loc.count() == 0:
                continue
            if sel.startswith("css=meta"):
                content = loc.first.get_attribute("content")
                if content:
                    return normalize_space(content)
            text = loc.first.inner_text(timeout=1000)
            if text:
                return normalize_space(text)
        except Exception:
            continue
    try:
        return normalize_space(page.title())
    except Exception:
        return ""


def extract_legal_address(page) -> str:
    def is_address_like(val: str) -> bool:
        if not val:
            return False
        s = normalize_space(val)
        # Common address cues: postal index, region words, street markers
        if re.search(r"\b\d{5,6}\b", s):
            return True
        if re.search(r"\b(Республика|область|край|город|г\.|пос(\.|елок)?|р-н|ул\.|улица|просп\.|проспект|ш\.|шоссе|дом|д\.|строение|стр\.)\b", s, re.I):
            return True
        # Has multiple commas typical for Russian addresses
        if s.count(",") >= 2 and len(s) > 20:
            return True
        return False

    # 1) Strict: definition list row <dt>Юридический адрес</dt><dd>...</dd>
    strict_pairs = [
        "//dt[normalize-space()='Юридический адрес']/following-sibling::dd[1]",
        "//th[normalize-space()='Юридический адрес']/following-sibling::td[1]",
        # Sometimes label may include colon or extra spaces
        "//dt[contains(normalize-space(),'Юридический адрес')]/following-sibling::dd[1]",
        "//th[contains(normalize-space(),'Юридический адрес')]/following-sibling::td[1]",
    ]
    for xp in strict_pairs:
        try:
            loc = page.locator(f"xpath={xp}").first
            if loc.count() > 0:
                text = normalize_space(loc.inner_text(timeout=1000))
                if is_address_like(text):
                    return text
        except Exception:
            continue

    # 2) Microdata hint
    try:
        loc = page.locator("[itemprop='address']").first
        if loc.count() > 0:
            text = normalize_space(loc.inner_text(timeout=1000))
            if is_address_like(text):
                return text
    except Exception:
        pass

    # 3) Label proximity scan: find a node with the label and check its next siblings
    try:
        label = page.get_by_text(re.compile(r"^\s*Юридический адрес\s*$"), exact=False).first
        if label.count() > 0:
            # Nearby siblings within the same block
            for rel in [
                "xpath=following-sibling::*[1]",
                "xpath=following-sibling::*[2]",
                "xpath=parent::*/following-sibling::*[1]",
                "xpath=ancestor::*[1]/following-sibling::*[1]",
            ]:
                try:
                    cand = label.locator(rel)
                    if cand.count() > 0:
                        text = normalize_space(cand.inner_text(timeout=1000))
                        # Remove the label if included
                        text = re.sub(r"^Юридический адрес[:：]?\s*", "", text)
                        if is_address_like(text):
                            return text
                except Exception:
                    continue
    except Exception:
        pass

    # 4) Broad scan: any visible block that looks like an address
    try:
        blocks = page.locator("p, span, div, td, dd").filter(has_text=re.compile(r"(Республика|область|край|город|г\.|ул\.|просп\.|ш\.|д\.|стр\.|\b\d{5,6}\b)", re.I))
        count = min(blocks.count(), 5)
        for i in range(count):
            text = normalize_space(blocks.nth(i).inner_text(timeout=800))
            if is_address_like(text):
                return text
    except Exception:
        pass

    return ""


def extract_address_by_labels(page) -> str:
    # Broader set of labels if the strict legal address is missing
    label_variants = [
        "Адрес",
        "Адрес организации",
        "Адрес регистрации",
        "Место нахождения",
        "Адрес местонахождения",
        "Адрес (юридический)",
        "Адрес (фактический)",
        "Юр. адрес",
    ]

    def is_address_like(val: str) -> bool:
        s = normalize_space(val)
        if not s:
            return False
        if re.search(r"\b\d{5,6}\b", s):
            return True
        if re.search(r"\b(Республика|область|край|город|г\.|ул\.|улица|просп\.|проспект|ш\.|шоссе|дом|д\.|строение|стр\.)\b", s, re.I):
            return True
        if s.count(",") >= 2 and len(s) > 20:
            return True
        return False

    # Table/definition styles
    for lbl in label_variants:
        xps = [
            f"//dt[normalize-space()='{lbl}']/following-sibling::dd[1]",
            f"//th[normalize-space()='{lbl}']/following-sibling::td[1]",
            f"//dt[contains(normalize-space(),'{lbl}')]/following-sibling::dd[1]",
            f"//th[contains(normalize-space(),'{lbl}')]/following-sibling::td[1]",
        ]
        for xp in xps:
            try:
                loc = page.locator(f"xpath={xp}").first
                if loc.count() > 0:
                    text = normalize_space(loc.inner_text(timeout=1000))
                    if is_address_like(text):
                        return text
            except Exception:
                continue

    # Label proximity
    for lbl in label_variants:
        try:
            label = page.get_by_text(re.compile(rf"^\s*{re.escape(lbl)}\s*$"), exact=False).first
            if label.count() > 0:
                for rel in [
                    "xpath=following-sibling::*[1]",
                    "xpath=following-sibling::*[2]",
                    "xpath=parent::*/following-sibling::*[1]",
                ]:
                    cand = label.locator(rel)
                    if cand.count() > 0:
                        text = normalize_space(cand.inner_text(timeout=1000))
                        text = re.sub(rf"^{re.escape(lbl)}[:：]?\s*", "", text)
                        if is_address_like(text):
                            return text
        except Exception:
            continue
    return ""


def pick_address_from_text(text: str) -> str:
    text = normalize_space(text)
    # Try to find line after word 'Адрес' first
    m = re.search(r"Адрес[:：]?\s*([^;\n]+)", text, re.I)
    if m:
        cand = normalize_space(m.group(1))
        if len(cand) > 5:
            return cand
    # Otherwise, return a likely address-like substring
    parts = re.split(r"[\n;]", text)
    for part in parts:
        part_n = normalize_space(part)
        if re.search(r"\b\d{5,6}\b", part_n) or re.search(r"\b(г\.|ул\.|просп\.|ш\.|д\.|стр\.)\b", part_n, re.I):
            if len(part_n) > 10:
                return part_n
    return ""


def process_query(page, inn: str, prefer_dropdown: bool = False) -> dict:
    # Go directly to search results using query parameter (faster and more robust)
    page.goto(SEARCH_URL_TEMPLATE.format(query=inn), wait_until="domcontentloaded")

    # Handle cookies/consent if present (sometimes overlay hides links)
    for pattern in [r"Соглас", r"Приня", r"Понятно", r"Accept"]:
        try:
            page.get_by_role("button", name=re.compile(pattern, re.I)).click(timeout=1500)
            break
        except Exception:
            continue

    try:
        page.wait_for_load_state("domcontentloaded", timeout=10000)
    except PlaywrightTimeoutError:
        pass

    # If on search results, click the first matching company link
    search_addr_candidate = ""
    if "/search" in page.url:
        # Prefer a card/link that contains 'ИНН <number>' or visible INN in text
        try:
            # 1) Locate the inn badge/text
            inn_text = re.compile(rf"(ИНН\s*|\b){re.escape(inn)}\b")
            badge = page.get_by_text(inn_text).first
            target_link = None
            container = None
            if badge.count() > 0:
                container = badge.locator("xpath=ancestor::*[self::li or self::div or self::tr][1]")
                # Try to find link to company inside the same container
                target_link = container.locator("xpath=.//a[contains(@href,'/id/') or contains(@href,'/company/')]").first
            # 2) If not found, try global link selector containing the INN
            if not target_link or target_link.count() == 0:
                target_link = page.locator(
                    f"xpath=(//a[(contains(@href,'/id/') or contains(@href,'/company/')) and contains(., '{inn}')])[1]"
                )

            # Read address-like snippet from container if present
            try:
                if container and container.count() > 0:
                    cont_text = container.inner_text(timeout=1000)
                    cand = pick_address_from_text(cont_text)
                    if cand:
                        search_addr_candidate = cand
            except Exception:
                pass

            if target_link and target_link.count() > 0:
                target_link.click()
                page.wait_for_load_state("domcontentloaded")
        except Exception:
            # Fallback: click first result-like link
            try:
                card = page.locator("xpath=(//a[contains(@href,'/id/') or contains(@href,'/company/')])[1]")
                if card.count() > 0:
                    try:
                        cont_text = card.locator("xpath=ancestor::*[self::li or self::div or self::tr][1]").inner_text(timeout=1000)
                        cand = pick_address_from_text(cont_text)
                        if cand:
                            search_addr_candidate = cand
                    except Exception:
                        pass
                    card.click()
                    page.wait_for_load_state("domcontentloaded")
            except Exception:
                pass

    # Attempt to scroll to the label before extraction
    try:
        # Wait a bit for the requisites block/label to appear
        addr_anchor = page.locator(
            "xpath=//dt[contains(normalize-space(),'Юридический адрес')] | "
            "xpath=//th[contains(normalize-space(),'Юридический адрес')] | "
            "[itemprop='address']"
        ).first
        if addr_anchor.count() > 0:
            try:
                addr_anchor.wait_for(state="visible", timeout=5000)
            except Exception:
                pass
            addr_anchor.scroll_into_view_if_needed()
        else:
            page.get_by_text("Юридический адрес", exact=False).first.scroll_into_view_if_needed()
    except Exception:
        pass

    company_url = page.url
    company_name = extract_company_name(page)
    legal_address = extract_legal_address(page)
    if not legal_address:
        # Try broader labels on the company page
        try:
            legal_address = extract_address_by_labels(page)
        except Exception:
            pass
    if not legal_address:
        # Last resort: use address from search results card if we captured it
        legal_address = search_addr_candidate

    return {
        "company_url": company_url,
        "company_name": company_name,
        "legal_address": legal_address,
    }


def run(inn_list: List[str], output: str, headless: bool, slowmo_ms: int, prefer_dropdown: bool, max_retries: int, block_resources: bool, default_timeout_ms: int) -> None:
    # Open workbook once and save at the end
    wb, ws = open_or_create_workbook(output)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless, args=["--disable-blink-features=AutomationControlled"])
        context = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/123.0.0.0 Safari/537.36"
            ),
            locale="ru-RU",
        )
        if block_resources:
            def _route(route, request):
                rt = request.resource_type
                if rt in ("image", "media", "font"):
                    return route.abort()
                url = request.url
                if any(host in url for host in ["googletagmanager.com", "google-analytics.com", "yandex.ru/ads", "doubleclick.net"]):
                    return route.abort()
                return route.continue_()

            context.route("**/*", _route)
        page = context.new_page()
        # Lower default timeout for snappier failures
        page.set_default_timeout(default_timeout_ms)

        for inn in inn_list:
            inn = inn.strip()
            if not inn:
                continue
            try:
                data = {}
                attempts = 0
                while attempts < max_retries:
                    attempts += 1
                    data = process_query(page, inn, prefer_dropdown=prefer_dropdown)
                    # If we end up on a generic landing-like page, retry
                    if looks_like_generic_landing(page):
                        page.wait_for_timeout(400)
                        continue
                    # Otherwise accept the result
                    break
                row = [
                    datetime.now().isoformat(timespec="seconds"),
                    inn,
                    data.get("company_name", ""),
                    data.get("legal_address", ""),
                    data.get("company_url", ""),
                ]
                ws.append(row)
                print(f"OK: {inn} -> {data.get('legal_address','')} ")
            except Exception as e:
                row = [
                    datetime.now().isoformat(timespec="seconds"),
                    inn,
                    "",
                    f"ERROR: {e}",
                    "",
                ]
                ws.append(row)
                print(f"ERROR processing INN '{inn}': {e}", file=sys.stderr)

        context.close()
        browser.close()
        wb.save(output)


def parse_args():
    ap = argparse.ArgumentParser(
        description=(
            "Открывает rusprofile.ru, ищет по ИНН, извлекает юридический адрес и экспортирует в Excel."
        )
    )
    ap.add_argument(
        "--inn-file",
        required=True,
        help="Путь к текстовому файлу со списком ИНН (по одному в строке)",
    )
    ap.add_argument(
        "--output",
        default="rusprofile_addresses.xlsx",
        help="Файл Excel для результатов (xlsx)",
    )
    # По умолчанию — тихий режим (headless). Флаг --headed включает окно браузера.
    ap.add_argument(
        "--headed",
        action="store_true",
        help="Показать окно браузера (по умолчанию скрыто)",
    )
    ap.add_argument(
        "--slowmo",
        type=int,
        default=0,
        help="Замедление (мс) между действиями для стабильности (опц.)",
    )
    ap.add_argument(
        "--no-dropdown",
        action="store_true",
        help="Не выбирать из выпадающего списка, сразу жать Enter",
    )
    ap.add_argument(
        "--max-retries",
        type=int,
        default=3,
        help="Максимум попыток при общих страницах (по умолчанию 3)",
    )
    ap.add_argument(
        "--no-block-resources",
        action="store_true",
        help="Не блокировать изображения/медиа/шрифты (по умолчанию блокируются)",
    )
    ap.add_argument(
        "--timeout",
        type=int,
        default=12000,
        help="Таймаут действий Playwright в мс (по умолчанию 12000)",
    )
    return ap.parse_args()


def sanitize_inn(value: str) -> Optional[str]:
    digits = re.sub(r"\D", "", value or "")
    if len(digits) in (10, 12):
        return digits
    return None


def main():
    args = parse_args()
    with open(args.inn_file, "r", encoding="utf-8") as f:
        raw = [line.strip() for line in f.readlines() if line.strip()]
    inns: List[str] = []
    for line in raw:
        inn = sanitize_inn(line)
        if inn:
            inns.append(inn)
        else:
            print(f"Skip invalid INN line: '{line}'", file=sys.stderr)

    if not inns:
        print("No valid INNs found in file.", file=sys.stderr)
        sys.exit(1)

    headless = not args.headed

    run(
        inn_list=inns,
        output=args.output,
        headless=headless,
        slowmo_ms=args.slowmo,
        prefer_dropdown=not args.no_dropdown,
        max_retries=max(1, args.max_retries),
        block_resources=not args.no_block_resources,
        default_timeout_ms=max(3000, args.timeout),
    )


if __name__ == "__main__":
    main()
