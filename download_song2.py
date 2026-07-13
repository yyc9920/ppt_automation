#!/usr/bin/env python3
"""Download '더 원합니다 (예수 사랑합니다)' PPT from tistory."""
import asyncio, sys
from pathlib import Path
from playwright.async_api import async_playwright

TISTORY_URL = "https://cwy0675.tistory.com"
PASSWORD = "0675"
SEARCH_QUERIES = [
    "온 마음 다하여",
    "더 원합니다",
    "예수 사랑합니다",
]
OUT_DIR = Path("ppt/2026-06-21")
TITLE = "더 원합니다 (예수 사랑합니다)"

# A post is only the target if its title matches these. Avoids grabbing a
# random Wide PPT from an unrelated post (previous bug).
def title_matches(t):
    t = t.replace(" ", "")
    return ("더원합니다" in t) or ("예수사랑합니다" in t and "온마음" in t)


async def unlock(page):
    try:
        pwd = page.locator('input[name="password"]')
        if await pwd.count() > 0 and await pwd.is_visible(timeout=2000):
            await pwd.fill(PASSWORD)
            await pwd.press("Enter")
            await page.wait_for_load_state("networkidle")
            return True
    except Exception:
        pass
    return False


async def find_posts(page):
    out = []
    links = page.locator('a')
    for i in range(await links.count()):
        link = links.nth(i)
        href = await link.get_attribute("href") or ""
        text = (await link.inner_text()).strip()
        if "/entry/" in href and text and "글쓰기" not in text and "관리자" not in text:
            full = href if href.startswith("http") else TISTORY_URL + href
            out.append((full, text))
    # dedupe preserving order
    seen, uniq = set(), []
    for u, t in out:
        if u not in seen:
            seen.add(u); uniq.append((u, t))
    return uniq


async def try_download_from_post(page, url, title):
    print(f"    → open {url}")
    await page.goto(url, wait_until="networkidle", timeout=30000)
    await unlock(page)
    links = page.locator("a")
    cands = []
    for i in range(await links.count()):
        link = links.nth(i)
        href = await link.get_attribute("href") or ""
        text = (await link.inner_text()).strip()
        low = (text + " " + href).lower()
        if "daumcdn" in href and (".ppt" in low):
            score = 2 if "wide" in low else 1
            cands.append((score, link, text, href))
    cands.sort(key=lambda c: -c[0])
    for score, link, text, href in cands:
        print(f"    → try dl ({'wide' if score==2 else 'ppt'}): {text[:50]}")
        try:
            async with page.expect_download(timeout=30000) as dl:
                await link.click()
            d = await dl.value
            OUT_DIR.mkdir(parents=True, exist_ok=True)
            ext = ".pptx" if href.lower().endswith("x") else ".ppt"
            out = OUT_DIR / f"{title}_Wide{ext}"
            await d.save_as(out)
            print(f"    ✓ saved {out} ({out.stat().st_size/1024/1024:.2f}MB)")
            return True
        except Exception as e:
            print(f"    ✗ dl fail: {e}")
    return False


async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page()
        for q in SEARCH_QUERIES:
            print(f"\n[search] {q}")
            await page.goto(f"{TISTORY_URL}/search/{q}", wait_until="networkidle", timeout=30000)
            await unlock(page)
            posts = await find_posts(page)
            matched = [(u, t) for u, t in posts if title_matches(t)]
            print(f"    → {len(posts)} posts, {len(matched)} matched")
            for u, t in matched:
                print(f"       * {t[:70]}")
            for u, t in matched:
                if await try_download_from_post(page, u, TITLE):
                    await browser.close()
                    print("DONE")
                    return
        await browser.close()
        print("NO DOWNLOAD")


if __name__ == "__main__":
    asyncio.run(main())
