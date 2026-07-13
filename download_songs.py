#!/usr/bin/env python3
"""Download song PPTs from tistory."""
import asyncio
import sys
from pathlib import Path

try:
    from playwright.async_api import async_playwright
except ImportError:
    print("Error: playwright not installed")
    sys.exit(1)

TISTORY_URL = "https://cwy0675.tistory.com"
PASSWORD = "0675"
SONGS = [
    ("가서 제자삼으라", "가서 제자삼으라"),
    ("전능하신 나의주 하나님", "전능하신 나의주"),
    ("비 준비하시니", "우리주는 위대하며"),  # 가사 첫 줄로 재검색
]
OUT_DIR = Path("ppt/2026-06-10")

async def unlock_blog(page):
    """Enter blog password if needed."""
    try:
        pwd_input = page.locator('input[name="password"]')
        if await pwd_input.count() > 0 and await pwd_input.is_visible(timeout=2000):
            print(f"    → Unlocking...")
            await pwd_input.fill(PASSWORD)

            # Find submit button
            buttons = page.locator('button')
            for i in range(await buttons.count()):
                text = (await buttons.nth(i).inner_text()).strip()
                if "확인" in text or "confirm" in text.lower():
                    await buttons.nth(i).click()
                    await page.wait_for_load_state("networkidle")
                    return True

            # Try Enter key as fallback
            await pwd_input.press("Enter")
            await page.wait_for_load_state("networkidle")
            return True
    except Exception as e:
        print(f"    → Unlock attempt: {e}")
    return False

async def download_song(browser, title, search_query):
    """Download song PPT."""
    print(f"\n[{title}] Searching...")
    page = await browser.new_page()

    try:
        # Search
        search_url = f"{TISTORY_URL}/search/{search_query}"
        await page.goto(search_url, wait_until="networkidle", timeout=30000)

        # Unlock if needed
        await unlock_blog(page)

        # Find first actual post link (look for entry links in search results)
        # Skip navigation links like "글쓰기", "관리자"
        all_links = page.locator('a')
        count = await all_links.count()
        print(f"    → Found {count} total links on page")

        post_url = None
        post_title = None

        for i in range(count):
            link = all_links.nth(i)
            text = await link.inner_text()
            href = await link.get_attribute("href")

            if href and "/entry/" in href and text.strip() and "글쓰기" not in text and "관리자" not in text:
                post_url = href
                post_title = text
                print(f"    → Found post: {post_title[:60]}")
                break

        if not post_url:
            print(f"    ✗ No post found")
            await page.close()
            return False

        # Navigate to post
        if not post_url.startswith("http"):
            post_url = TISTORY_URL + post_url

        print(f"    → Opening: {post_url}")
        await page.goto(post_url, wait_until="networkidle", timeout=30000)
        await unlock_blog(page)

        # Find PPTX download links (case-insensitive)
        # Look for daumcdn links or .ppt/.PPT extensions
        all_links = page.locator("a")
        count = await all_links.count()

        wide_link = None
        ppt_link = None

        for i in range(count):
            link = all_links.nth(i)
            text = (await link.inner_text()).lower()
            href = await link.get_attribute("href") or ""

            # Prefer "Wide" or "wide"
            if ("wide" in text or "wide" in href) and ("daumcdn" in href or ".ppt" in href.lower()):
                wide_link = (link, text, href)
                break

        # Fallback to first PPT link
        if not wide_link:
            for i in range(count):
                link = all_links.nth(i)
                href = await link.get_attribute("href") or ""
                if "daumcdn" in href and ".ppt" in href.lower():
                    text = await link.inner_text()
                    ppt_link = (link, text, href)
                    break

        target_link = wide_link or ppt_link

        if not target_link:
            print(f"    ✗ No PPT download links found")
            await page.close()
            return False

        link, link_text, link_href = target_link
        print(f"    → Downloading: {link_text[:50]}")

        # Download
        try:
            async with page.expect_download(timeout=30000) as dl_info:
                await link.click()

            download = await dl_info.value
            OUT_DIR.mkdir(parents=True, exist_ok=True)
            out_path = OUT_DIR / f"{title}.pptx"
            await download.save_as(out_path)
            size = out_path.stat().st_size
            print(f"    ✓ Saved: {out_path} ({size/1024/1024:.1f}MB)")
            await page.close()
            return True
        except Exception as e:
            print(f"    ✗ Download failed: {e}")
            await page.close()
            return False

    except Exception as e:
        print(f"    ✗ Error: {e}")
        await page.close()
        return False

async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)

        success = 0
        for title, search_query in SONGS:
            if await download_song(browser, title, search_query):
                success += 1

        await browser.close()

    print(f"\n✓ Complete: {success}/{len(SONGS)} songs downloaded")
    if success > 0:
        print(f"  Path: {OUT_DIR}/")

if __name__ == "__main__":
    asyncio.run(main())
