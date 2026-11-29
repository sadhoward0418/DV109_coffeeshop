from playwright.sync_api import sync_playwright

TARGET_URL = "https://www.ris.gov.tw/app/portal/346"

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False, slow_mo=300)
    page = browser.new_page()
    page.goto(TARGET_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(5000)

    # 找出 awFastDownload 的 frame，若沒找到就退回主頁
    target_frame = next(
        (f for f in page.frames if "awFastDownload" in f.url),
        page.main_frame
    )
    print(f"鎖定 Frame: {target_frame.url}\n")

    # 印出常見互動與文字元素（限制長度避免洗版）
    elements = target_frame.eval_on_selector_all(
        "a, button, label, select, option, li, td, th, [role='treeitem'], [role='tab']",
        """els => els.map(el => ({
            tag: el.tagName.toLowerCase(),
            role: el.getAttribute('role') || '',
            text: (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim(),
            href: el.href || ''
        })).filter(x => x.text && x.text.length <= 60)"""
    )

    seen = set()
    for el in elements:
        key = (el["tag"], el["text"], el["href"])
        if key not in seen:
            seen.add(key)
            extra = f" -> {el['href']}" if el["href"] else ""
            print(f"[{el['tag']}{':' + el['role'] if el['role'] else ''}] {el['text']}{extra}")

    page.wait_for_timeout(10000)
    browser.close()