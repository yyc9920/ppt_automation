#!/usr/bin/env python3
"""Dump tistory search result post titles for a few queries."""
import asyncio
from playwright.async_api import async_playwright

URL = "https://cwy0675.tistory.com"
PWD = "0675"
QUERIES = ["예수 사랑합니다", "더 원합니다", "온 마음 다하여"]


async def unlock(page):
    try:
        pwd = page.locator('input[name="password"]')
        if await pwd.count() > 0 and await pwd.is_visible(timeout=1500):
            await pwd.fill(PWD); await pwd.press("Enter")
            await page.wait_for_load_state("networkidle")
    except Exception:
        pass


async def main():
    async with async_playwright() as p:
        b = await p.chromium.launch(headless=True)
        pg = await b.new_page()
        for q in QUERIES:
            await pg.goto(f"{URL}/search/{q}", wait_until="networkidle", timeout=30000)
            await unlock(pg)
            links = pg.locator('a')
            titles = []
            for i in range(await links.count()):
                href = await links.nth(i).get_attribute("href") or ""
                txt = (await links.nth(i).inner_text()).strip()
                if "/entry/" in href and txt:
                    titles.append(txt)
            seen, uniq = set(), []
            for t in titles:
                if t not in seen:
                    seen.add(t); uniq.append(t)
            print(f"\n[{q}] {len(uniq)} posts")
            for t in uniq:
                mark = "  <-- MATCH" if ("더 원합니다" in t or "온 마음 다하여" in t or ("예수 사랑합니다" in t and "원합니다" in t)) else ""
                print(f"   - {t[:75]}{mark}")
        await b.close()


asyncio.run(main())
