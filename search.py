from playwright.sync_api import sync_playwright

URL = "https://www.ris.gov.tw/app/portal"

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False, slow_mo=300)
    page = browser.new_page()
    page.goto(URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(2000)

    # 嘗試點擊包含「人口統計」的連結或按鈕
    pop_link = page.locator("a, button").filter(has_text="人口統計").first
    if pop_link.count() > 0:
        print("找到人口統計入口，準備點擊...")
        pop_link.click()
        page.wait_for_load_state("domcontentloaded", timeout=60000)
        page.wait_for_timeout(3000)
    else:
        print("首頁未直接找到「人口統計」字樣，請留意瀏覽器畫面。")

    # 掃描主頁面與所有 frame 中與「年齡」或「人口」相關的連結
    for idx, frame in enumerate(page.frames):
        links = frame.eval_on_selector_all(
            "a",
            "els => els.map(el => ({text: (el.innerText || '').trim(), href: el.href}))"
        )
        matched = [
            item for item in links
            if any(k in item["text"] for k in ("年齡", "人口", "統計")) and item["href"]
        ]
        if matched:
            print(f"\n--- Frame {idx} ({frame.url}) ---")
            for item in matched[:30]:
                print(f"[{item['text']}] -> {item['href']}")

    # 停留 10 秒讓你觀察畫面與網路變化
    page.wait_for_timeout(10000)
    browser.close()