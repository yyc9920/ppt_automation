#!/usr/bin/env python3
"""Probe tistory search results for songs without downloading."""
import asyncio
from playwright.async_api import async_playwright

TISTORY_URL = "https://cwy0675.tistory.com"
PASSWORD = "0675"
QUERIES = ["주의 친절한 팔에 안기세", "깊어진 삶을 주께", "깊어진 삶"]

async def unlock(page):
    try:
        pwd = page.locator('input[name="password"]')
        if await pwd.count() > 0 and await pwd.is_visible(timeout=1500):
            await pwd.fill(PASSWORD)
            await pwd.press("Enter")
            await page.wait_for_load_state("networkidle")
    except Exception:
        pass

async def probe(browser, q):
    print(f"\n=== QUERY: {q} ===")
    page = await browser.new_page()
    try:
        await page.goto(f"{TISTORY_URL}/search/{q}", wait_until="networkidle", timeout=30000)
        await unlock(page)
        links = page.locator("a")
        n = await links.count()
        seen = set()
        for i in range(n):
            href = await links.nth(i).get_attribute("href") or ""
            text = (await links.nth(i).inner_text() or "").strip()
            if "/entry/" in href and text and "글쓰기" not in text and "관리자" not in text:
                key = href
                if key in seen:
                    continue
                seen.add(key)
                print(f"  POST: {text[:70]}  ->  {href}")
        if not seen:
            print("  (no /entry/ posts found)")
    except Exception as e:
        print(f"  ERROR: {e}")
    finally:
        await page.close()

async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        for q in QUERIES:
            await probe(browser, q)
        await browser.close()

asyncio.run(main())
