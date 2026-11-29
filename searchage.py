from playwright.sync_api import sync_playwright

TARGET_URL = "https://www.ris.gov.tw/app/portal/346"
KEYWORDS = ("年齡", "歲", "人口結構", "結構")
FILE_EXTS = (".csv", ".ods", ".xls", ".xlsx", ".zip", ".pdf", "download", "export")

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False, slow_mo=300)
    page = browser.new_page()
    page.goto(TARGET_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(4000)

    for idx, frame in enumerate(page.frames):
        print(f"\n================ Frame {idx}: {frame.url} ================")

        # 1. 掃描連結與按鈕文字
        items = frame.eval_on_selector_all(
            "a, button, [role='button'], td, tr",
            """els => els.map(el => ({
                tag: el.tagName.toLowerCase(),
                text: (el.innerText || '').replace(/\\s+/g, ' ').trim(),
                href: el.href || el.getAttribute('data-href') || ''
            }))"""
        )

        seen = set()
        for item in items:
            text = item["text"]
            href = item["href"]
            if not text and not href:
                continue
            # 過濾太長的整段