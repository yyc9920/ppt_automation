#!/usr/bin/env python3
"""Probe cwy0675 tistory search for this week's songs."""
import asyncio
import os
from playwright.async_api import async_playwright

URL = "https://cwy0675.tistory.com"
PWD = "0675"
QUERIES = [
    "주의 자비가 내려와",
    "주의 자비가 봄비같이",
    "바다에 길을 하늘에 빛을",
    "모세의 노래",
    "빛을 잃고 한숨 가득한",
]


def _launch_kwargs():
    """Use the image's pre-installed Chromium when playwright's own copy is absent."""
    exe = os.environ.get("PW_CHROMIUM", "/opt/pw-browsers/chromium")
    return {"executable_path": exe} if os.path.exists(exe) else {}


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
        b = await p.chromium.launch(headless=True, **_launch_kwargs())
        pg = await b.new_page()
        for q in QUERIES:
            try:
                await pg.goto(f"{URL}/search/{q}", wait_until="networkidle", timeout=40000)
            except Exception as e:
                print(f"\n[{q}] FAILED {e}")
                continue
            await unlock(pg)
            links = pg.locator('a')
            out = []
            for i in range(await links.count()):
                href = await links.nth(i).get_attribute("href") or ""
                txt = (await links.nth(i).inner_text()).strip()
                if "/entry/" in href and txt:
                    out.append((txt, href))
            seen, uniq = set(), []
            for t, h in out:
                if t not in seen:
                    seen.add(t); uniq.append((t, h))
            print(f"\n[{q}] {len(uniq)} posts")
            for t, h in uniq[:25]:
                print(f"   - {t[:80]}")
                print(f"     {h}")
        await b.close()


asyncio.run(main())
