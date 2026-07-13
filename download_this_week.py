#!/usr/bin/env python3
"""Download the two confirmed song PPTs from tistory posts."""
import asyncio
from pathlib import Path
from playwright.async_api import async_playwright

TISTORY_URL = "https://cwy0675.tistory.com"
PASSWORD = "0675"
OUT_DIR = Path("ppt/2026-06-27")

# (save title, post path)
POSTS = [
    ("주의 친절한 팔에 안기세",
     "/entry/%EC%A3%BC%EC%9D%98-%EC%B9%9C%EC%A0%88%ED%95%9C-%ED%8C%94%EC%97%90-%EC%95%88%EA%B8%B0%EC%84%B8-%EC%9A%B0%EB%A6%AC-%EB%A7%98%EC%9D%B4-%ED%8F%89%EC%95%88%ED%95%98%EB%A6%AC%EB%8B%88-%ED%95%AD%EC%83%81-%EA%B8%B0%EC%81%98%EA%B3%A0-NWC-PPT-%EC%95%85%EB%B3%B4-%EA%B0%80%EC%82%AC"),
    ("깊어진 삶을 주께",
     "/entry/%EC%9D%80%ED%98%9C%EB%A1%9C-%EB%82%A0-%EB%B3%B4%EB%93%AC%EC%9C%BC%EC%8B%9C%EA%B3%A0-%EC%82%AC%EB%9E%91%EC%9C%BC%EB%A1%9C-%ED%92%88%EC%96%B4-%EC%A3%BC%EC%85%94%EB%8F%84-%EA%B9%8A%EC%96%B4%EC%A7%84-%EC%82%B6%EC%9D%84-%EC%A3%BC%EA%BB%98-NWC-PPT-%EC%95%85%EB%B3%B4-%EA%B0%80%EC%82%AC"),
]

async def unlock(page):
    try:
        pwd = page.locator('input[name="password"]')
        if await pwd.count() > 0 and await pwd.is_visible(timeout=1500):
            await pwd.fill(PASSWORD)
            await pwd.press("Enter")
            await page.wait_for_load_state("networkidle")
    except Exception:
        pass

async def dl(browser, title, path):
    print(f"\n[{title}]")
    page = await browser.new_page()
    try:
        await page.goto(TISTORY_URL + path, wait_until="networkidle", timeout=30000)
        await unlock(page)
        links = page.locator("a")
        n = await links.count()
        cands = []  # (priority, link, text, href)
        for i in range(n):
            href = await links.nth(i).get_attribute("href") or ""
            text = (await links.nth(i).inner_text() or "").strip()
            hl = href.lower(); tl = text.lower()
            is_ppt = (".ppt" in hl) or ("daumcdn" in href and ("attach" in hl or "fname" in hl))
            if not is_ppt:
                continue
            wide = ("wide" in tl) or ("wide" in hl) or ("16" in tl and "9" in tl)
            cands.append((0 if wide else 1, links.nth(i), text, href))
        if not cands:
            # list every attachment link for debugging
            print("  no ppt link found; dumping attachment-ish links:")
            for i in range(n):
                href = await links.nth(i).get_attribute("href") or ""
                text = (await links.nth(i).inner_text() or "").strip()
                if "daumcdn" in href or ".ppt" in href.lower() or ".pdf" in href.lower():
                    print(f"    {text[:40]!r} -> {href[:90]}")
            return False
        cands.sort(key=lambda c: c[0])
        for _, link, text, href in cands:
            print(f"  trying: {text[:50]!r}")
            try:
                async with page.expect_download(timeout=30000) as di:
                    await link.click()
                d = await di.value
                OUT_DIR.mkdir(parents=True, exist_ok=True)
                ext = ".pptx"
                sug = d.suggested_filename or ""
                if sug.lower().endswith(".ppt"):
                    ext = ".ppt"
                out = OUT_DIR / f"{title}{ext}"
                await d.save_as(out)
                print(f"  OK saved {out} ({out.stat().st_size/1024/1024:.2f}MB) [from {text[:30]!r}]")
                return True
            except Exception as e:
                print(f"  click/download failed: {e}")
        return False
    finally:
        await page.close()

async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        ok = 0
        for title, path in POSTS:
            if await dl(browser, title, path):
                ok += 1
        await browser.close()
    print(f"\nDONE {ok}/{len(POSTS)}")

asyncio.run(main())
