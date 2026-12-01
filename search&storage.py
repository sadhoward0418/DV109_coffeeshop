"""
search&storage.py
內政部戶政司「人口統計資料 > 快速下載」自動下載 + 臺北市大安、信義、中山三區資料整理

每次執行會：
1. 到戶政司快速下載頁檢查兩份資料有沒有更新，有就下載到 data/raw/：
   - 03. 鄉鎮戶數及人口數(9701)          （每月更新，取最新月份）
   - 16. 鄉鎮市區人口數按性別及年齡分(96)  （每年更新，取最新年度）
2. 在畫面上印出三區「最新月份」與「最新年度」的資料，讓你確認。
3. 加上 --csv 才會存成乾淨的 CSV 到 data/clean/。

安裝
    pip install -r requirements.txt
    （瀏覽器第一次執行時會自動安裝；也可以手動執行 python -m playwright install chromium）

使用（在 C:\\咖啡廳分析 底下）
    python "search&storage.py"             # 檢查更新 + 印出資料
    python "search&storage.py" --offline   # 不上網，只印出已下載的資料
    python "search&storage.py" --csv       # 確認無誤後，印出並存成 CSV
    python "search&storage.py" --show      # 顯示瀏覽器（除錯用）
    python "search&storage.py" --force     # 不管多久前檢查過，立刻上網檢查

資料夾結構（預設在程式旁的 data）
    data/
    ├── raw/        原始 Excel（每次有更新就多一個檔）
    ├── clean/      --csv 產生的乾淨 CSV
    └── state.json  上次下載紀錄，用來判斷有沒有更新
"""

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

from playwright.sync_api import sync_playwright

# ======================== 設定區 ========================
# 預設存到「這支程式所在資料夾/data」，也就是 C:\咖啡廳分析\data
DEFAULT_DIR = os.environ.get("RIS_DOWNLOAD_DIR", str(Path(__file__).resolve().parent / "data"))

PANEL_URL = "https://www.ris.gov.tw/info-popudata/app/awFastDownload/toMain_panel"
PORTAL_URL = "https://www.ris.gov.tw/app/portal/346"

DATASETS = [
    {"key": "鄉鎮戶數及人口數_月", "title": "鄉鎮戶數及人口數(9701)"},
    {"key": "鄉鎮市區人口數按性別及年齡分_年", "title": "鄉鎮市區人口數按性別及年齡分(96)"},
]

PREFERRED_FORMAT = "XLS"          # 也可改成 "ODS"
TARGET_CITY = "臺北市"
TARGET_DISTRICTS = ["大安區", "信義區", "中山區"]
CHECK_INTERVAL_HOURS = 12        # 距離上次檢查不到 12 小時就不再上網（資料最快也是每月才更新）
TAIPEI_CODE_PREFIX = "63000"      # 臺北市區域代碼開頭（大安 63000030、臺中市大安是 66000220）
# ========================================================

MODAL_SELECTOR = ".modal:visible, [role='dialog']:visible, .ui-dialog:visible"
HAN = r"\u4e00-\u9fff"


# ---------------- 狀態檔 ----------------
def load_state(path: Path) -> dict:
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    return {}


def save_state(path: Path, state: dict) -> None:
    path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def sha256_of(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------- 下載攔截 ----------------
class DownloadCatcher:
    """收集瀏覽器裡任何分頁（含彈出視窗）觸發的下載。"""

    def __init__(self, context):
        self.items = []
        for p in context.pages:
            self._attach(p)
        context.on("page", lambda p: self._attach(p))

    def _attach(self, p):
        p.on("download", lambda d: self.items.append(d))

    def clear(self):
        self.items.clear()

    def wait(self, page, seconds: float):
        # 同步版 Playwright 只有在呼叫 Playwright API 時才會處理事件，所以用 wait_for_timeout 輪詢
        for _ in range(int(seconds * 4)):
            if self.items:
                return self.items.pop(0)
            page.wait_for_timeout(250)
        return None


# ---------------- 網頁操作 ----------------
def open_panel(page):
    """回傳含有快速下載清單的 frame。先直接開清單頁，不行再從入口頁找 iframe。"""
    probe = DATASETS[0]["title"]
    for url in (PANEL_URL, PORTAL_URL):
        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        for _ in range(60):                       # 清單一出現就繼續，最多等 15 秒
            frames = [f for f in page.frames if "awFastDownload" in f.url] + [page.main_frame]
            for f in frames:
                try:
                    if f.get_by_text(probe).count() > 0:
                        return f
                except Exception:
                    pass
            page.wait_for_timeout(250)
    raise RuntimeError("找不到快速下載清單，網站可能改版了，請用 --show 觀察畫面。")


def trigger_item(frame, title: str) -> None:
    """點擊項目。若項目旁邊有 XLS 連結就點 XLS，否則點標題（會跳出選年月的視窗）。"""
    title_el = frame.get_by_text(title).first
    title_el.scroll_into_view_if_needed()
    for level in (1, 2, 3):
        anc = title_el.locator(f"xpath=ancestor::*[{level}]")
        fmt_links = anc.locator(f"xpath=.//*[normalize-space(text())='{PREFERRED_FORMAT}']")
        n = fmt_links.count()
        if n == 1:
            fmt_links.first.click()
            return
        if n > 1:   # 往上找太多層，已經包到別的項目
            break
    title_el.click()


def find_modal(frame, page, seconds: float = 8):
    for _ in range(max(1, int(seconds * 4))):
        for fr in [frame] + [f for f in page.frames if f is not frame]:
            loc = fr.locator(MODAL_SELECTOR)
            if loc.count() > 0:
                return loc.last
        page.wait_for_timeout(250)
    return None


def _digits(s: str) -> str:
    return re.sub(r"\D", "", s or "")


def configure_modal(modal, page, inspect: bool) -> str:
    """把視窗內的下拉選單設成最新期別、偏好格式。回傳期別字串（例如 '115-10'）。"""
    if inspect:
        print("\n----- 下載視窗 HTML（前 6000 字）-----")
        print(modal.inner_html()[:6000])
        print("----- END -----\n")

    period_parts = []
    selects = modal.locator("select")
    for i in range(selects.count()):
        s = selects.nth(i)
        if not s.is_visible():
            continue
        opts = s.evaluate(
            "s => [...s.options].filter(o => !o.disabled)"
            ".map(o => ({v: o.value, t: o.text.trim()}))"
        )
        opts = [o for o in opts if o["v"] or o["t"]]
        if inspect:
            print(f"select #{i}: {opts}")
        if not opts:
            continue

        fmt = [o for o in opts if PREFERRED_FORMAT.lower() in (o["t"] + o["v"]).lower()]
        places = [o for o in opts if re.search(r"[市縣]|全國|總計|全部", o["t"])]
        nums = [o for o in opts if _digits(o["v"]) or _digits(o["t"])]

        if fmt:                                   # 格式選單
            s.select_option(value=fmt[0]["v"])
        elif places:                              # 地區選單：優先臺北市，否則全國
            pick = next((o for o in places if TARGET_CITY in o["t"]), None) \
                or next((o for o in places if re.search("全國|總計|全部", o["t"])), places[0])
            s.select_option(value=pick["v"])
        elif nums:                                # 年 / 月選單：取最大值 = 最新
            best = max(nums, key=lambda o: int(_digits(o["v"]) or _digits(o["t"])))
            s.select_option(value=best["v"])
            period_parts.append(_digits(best["t"]) or _digits(best["v"]))
        page.wait_for_timeout(500)               # 選了年份後月份可能要重新載入

    # 若格式是用 radio 選的
    radios = modal.locator("input[type=radio]")
    for i in range(radios.count()):
        r = radios.nth(i)
        label = (r.get_attribute("value") or "") + (r.evaluate(
            "el => (el.labels && el.labels[0]) ? el.labels[0].innerText : ''") or "")
        if PREFERRED_FORMAT.lower() in label.lower():
            r.check()
            break

    return "-".join(period_parts)


def click_modal_button(modal, frame, name: str) -> bool:
    for loc in (
        modal.get_by_role("button", name=name),
        modal.get_by_text(name, exact=True),
        frame.get_by_role("button", name=name),
    ):
        if loc.count() > 0:
            loc.first.click()
            return True
    return False


# ---------------- 單一資料集 ----------------
def process_dataset(ds, frame, page, catcher, state, out_dir: Path, force: bool, inspect: bool):
    key, title = ds["key"], ds["title"]
    prev = state.get(key, {})
    if not resolve_file(prev, out_dir):
        # 紀錄說下載過，但這台電腦上沒有檔案（例如 state.json 從別台電腦帶過來）→ 當作沒下載過
        prev = {}
    print(f"\n=== {title} ===")

    catcher.clear()
    trigger_item(frame, title)
    period = ""

    # 同時等「直接下載」或「跳出選年月視窗」，哪個先出現就處理哪個（不再空等）
    dl, modal = None, None
    for _ in range(60):                           # 最多 15 秒
        if catcher.items:
            dl = catcher.items.pop(0)
            break
        modal = find_modal(frame, page, seconds=0)
        if modal is not None:
            break
        page.wait_for_timeout(250)

    if dl is None:   # 跳出了選年月的視窗
        if modal is None:
            raise RuntimeError("點了項目但沒有下載也沒有視窗，請用 --show --inspect 檢查。")
        period = configure_modal(modal, page, inspect)
        print(f"網站最新期別：{period or '（無法判斷）'}　上次：{prev.get('period', '（無）')}")

        if period and period == prev.get("period") and not force:
            print("沒有新資料，略過。")
            click_modal_button(modal, frame, "取消")
            return None

        if not click_modal_button(modal, frame, "下載"):
            raise RuntimeError("找不到「下載」按鈕。")
        dl = catcher.wait(page, 90)
        if dl is None:
            raise RuntimeError("按了下載但沒收到檔案。")

    if dl.failure():
        raise RuntimeError(f"下載失敗：{dl.failure()}")

    tmp_dir = out_dir / ".tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    tmp = tmp_dir / dl.suggested_filename
    dl.save_as(tmp)
    digest = sha256_of(tmp)

    if digest == prev.get("sha256") and not force:
        print(f"檔案內容與上次相同（{dl.suggested_filename}），沒有更新。")
        tmp.unlink()
        if period:
            prev["period"] = period
            state[key] = prev
        return None

    stamp = period or datetime.now().strftime("%Y%m%d")
    dest_dir = out_dir / "raw" / key
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / f"{stamp}_{dl.suggested_filename}"
    shutil.move(str(tmp), dest)

    state[key] = {
        "period": period or prev.get("period", ""),
        "sha256": digest,
        "file": dest.relative_to(out_dir).as_posix(),   # 存相對路徑，換電腦也能用
        "downloaded_at": datetime.now().isoformat(timespec="seconds"),
    }
    print(f"已下載新檔：{dest}")
    return dest




# ======================== 讀取與整理 ========================
def _norm(v) -> str:
    s = "" if v is None else str(v)
    return "" if s.lower() == "nan" else re.sub(r"\s+", "", s)


def _num(v):
    """把 '130,132'、'130132.0' 轉成數字；不是數字回傳 None。"""
    s = _norm(v).replace(",", "")
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


class Workbook:
    """只在需要時才讀某個工作表（年度檔有 19 張表，只讀最新那張就好）。
    有裝 python-calamine 就用它（快很多、沒有棄用警告），否則用預設引擎。"""

    def __init__(self, xls_path: Path):
        import pandas as pd
        try:
            self._book = pd.ExcelFile(xls_path, engine="calamine")
        except (ImportError, ValueError):
            self._book = pd.ExcelFile(xls_path)
        self.sheet_names = [str(n) for n in self._book.sheet_names]

    def sheet(self, name):
        return self._book.parse(name, header=None, dtype=str)

    def items(self):
        for n in self.sheet_names:
            yield n, self.sheet(n)


COUNTY_RE = re.compile(rf"^([{HAN}]{{2}}[市縣])(?![{HAN}])")
DISTRICT_RE = re.compile(rf"^([{HAN}]{{1,3}}[區鄉鎮市])(?![{HAN}])")
COMBINED_RE = re.compile(rf"^([{HAN}]{{2}}[市縣])([{HAN}]{{1,3}}[區鄉鎮市])(?![{HAN}])")


# ---------- 每月：鄉鎮戶數及人口數 ----------
def parse_monthly(xls_path: Path):
    """
    回傳 DataFrame：每列一個行政區（大安、信義、中山），欄位沿用 Excel 的表頭（例如 戶數、人口數-男…）。
    做法：逐列掃描並追蹤目前所在縣市，只取臺北市底下的目標行政區；
    表頭 = 第一筆資料列上方的那幾列，合併儲存格往右補齊後上下串起來。
    """
    import pandas as pd

    for sheet_name, df in Workbook(xls_path).items():   # 逐張讀，找到就停
        cells = [[_norm(v) for v in row] for row in df.itertuples(index=False)]
        city = TARGET_CITY if TARGET_CITY in sheet_name else None
        first_data, hits = None, {}

        for r, row in enumerate(cells):
            label = next((c for c in row[:3] if c), "")
            m = COMBINED_RE.match(label)
            if m:
                city, dist = m.group(1), m.group(2)
            elif COUNTY_RE.match(label) or label.startswith("總計") or label.startswith("全國"):
                city, dist = (COUNTY_RE.match(label).group(1) if COUNTY_RE.match(label) else None), None
            elif DISTRICT_RE.match(label):
                dist = DISTRICT_RE.match(label).group(1)
            else:
                continue
            if first_data is None:
                first_data = r
            if city == TARGET_CITY and dist in TARGET_DISTRICTS and dist not in hits:
                hits[dist] = r

        if not hits:
            continue

        # 表頭：第一筆資料列上方、至少有 2 格文字的列
        header_rows = [cells[r] for r in range(first_data) if sum(1 for c in cells[r] if c) >= 2]
        width = max(len(r) for r in cells)
        filled = []
        for i, hrow in enumerate(header_rows):
            hrow = hrow + [""] * (width - len(hrow))
            if i < len(header_rows) - 1:          # 上層表頭是合併儲存格 → 往右補
                last = ""
                for c in range(width):
                    last = hrow[c] or last
                    hrow[c] = hrow[c] or last
            filled.append(hrow)
        names = []
        for c in range(width):
            parts = []
            for hrow in filled:
                if hrow[c] and hrow[c] not in parts:
                    parts.append(hrow[c])
            names.append("-".join(parts) or f"欄{c + 1}")

        rows = []
        for dist in TARGET_DISTRICTS:
            if dist not in hits:
                continue
            raw = cells[hits[dist]] + [""] * (width - len(cells[hits[dist]]))
            rec = {"縣市": TARGET_CITY, "區域別": dist}
            for c in range(width):
                v = _num(raw[c])
                if v is not None:
                    rec[names[c]] = v
            rows.append(rec)
        return pd.DataFrame(rows), sheet_name

    return None, None


# ---------- 每年：鄉鎮市區人口數按性別及年齡分 ----------
def _find_header(df):
    """找出含「性別 / 區域代碼 / 區域別 / 總計」的標題列。"""
    for r in range(min(15, len(df))):
        vals = [_norm(v) for v in df.iloc[r].tolist()]
        if "區域代碼" in vals and "區域別" in vals and "總計" in vals:
            c_sex = vals.index("性別") if "性別" in vals else 0
            return r, c_sex, vals.index("區域代碼"), vals.index("區域別"), vals.index("總計")
    return None


def _age_value(label: str):
    m = re.fullmatch(r"(\d+)\+?", label)
    return int(m.group(1)) if m else None


def parse_yearly_latest(xls_path: Path):
    """
    只讀最新年度的工作表（工作表名稱是年度：114、113…）。
    用區域代碼 63000xxx 鎖定臺北市，避免抓到臺中市大安區（66000220）。
    回傳 (年度, 長表格 DataFrame[區域代碼, 區域別, 性別, 年齡, 人口數])，性別含男/女/合計。
    """
    import pandas as pd

    book = Workbook(xls_path)
    years = {int(_digits(n)): n for n in book.sheet_names if _digits(n)}
    if not years:
        return None, None
    year = max(years)
    df = book.sheet(years[year])                  # 只讀最新年度這一張

    h = _find_header(df)
    if not h:
        return year, None
    hr, c_sex, c_code, c_area, c_total = h
    top = [_norm(v) for v in df.iloc[hr].tolist()]
    sub = [_norm(v) for v in df.iloc[hr + 1].tolist()]
    age_cols = {}
    for c in range(c_total + 1, len(top)):
        a = _age_value(sub[c] if c < len(sub) and sub[c] else top[c])
        if a is not None:
            age_cols[c] = a

    records = []
    for _, row in df.iloc[hr + 1:].iterrows():
        code, area, sex = _norm(row.iloc[c_code]), _norm(row.iloc[c_area]), _norm(row.iloc[c_sex])
        if not (code.startswith(TAIPEI_CODE_PREFIX) and area in TARGET_DISTRICTS):
            continue
        total, ages_sum = _num(row.iloc[c_total]), 0
        for c, a in age_cols.items():
            n = _num(row.iloc[c]) or 0
            ages_sum += n
            records.append({"區域代碼": code, "區域別": area, "性別": sex, "年齡": a, "人口數": n})
        if total is not None and total != ages_sum:
            print(f"  注意：{year}年 {area} {sex} 總計 {total} ≠ 各年齡加總 {ages_sum}")

    if not records:
        return year, None
    detail = pd.DataFrame(records)
    both = (detail.groupby(["區域代碼", "區域別", "年齡"], as_index=False)["人口數"].sum()
            .assign(性別="合計"))
    detail = pd.concat([detail, both], ignore_index=True)
    detail["性別"] = pd.Categorical(detail["性別"], ["合計", "男", "女"], ordered=True)
    detail["區域別"] = pd.Categorical(detail["區域別"], TARGET_DISTRICTS, ordered=True)
    return year, detail.sort_values(["區域別", "性別", "年齡"]).reset_index(drop=True)


def yearly_summary(detail):
    """每區一列：總人口、男女、性比例、三階段年齡結構、扶養比、老化指數。"""
    import pandas as pd

    rows = []
    for dist, g in detail.groupby("區域別", observed=True):
        def s(sex, lo=0, hi=999):
            return int(g[(g["性別"] == sex) & g["年齡"].between(lo, hi)]["人口數"].sum())
        tot, m, f = s("合計"), s("男"), s("女")
        kid, work, old = s("合計", 0, 14), s("合計", 15, 64), s("合計", 65)
        rows.append({
            "區域別": dist, "總人口": tot, "男": m, "女": f,
            "性比例(男/女×100)": round(m / f * 100, 1) if f else None,
            "0-14歲": kid, "15-64歲": work, "65歲以上": old,
            "0-14歲%": round(kid / tot * 100, 1) if tot else None,
            "15-64歲%": round(work / tot * 100, 1) if tot else None,
            "65歲以上%": round(old / tot * 100, 1) if tot else None,
            "扶養比": round((kid + old) / work * 100, 1) if work else None,
            "老化指數": round(old / kid * 100, 1) if kid else None,
        })
    return pd.DataFrame(rows)


def five_year_groups(detail):
    """五歲年齡組 × (區域, 性別) 的人口表，方便在畫面上看年齡結構。"""
    d = detail.copy()
    d["年齡組"] = d["年齡"].map(lambda a: "100+" if a >= 100 else f"{a // 5 * 5}-{a // 5 * 5 + 4}")
    order = [f"{i}-{i + 4}" for i in range(0, 100, 5)] + ["100+"]
    t = d.pivot_table(index="年齡組", columns=["區域別", "性別"], values="人口數",
                      aggfunc="sum", observed=True)
    return t.reindex(order)


# ======================== 印出與存檔 ========================
def setup_pandas_display():
    import pandas as pd
    pd.set_option("display.unicode.east_asian_width", True)   # 中文對齊
    pd.set_option("display.width", 250)
    pd.set_option("display.max_columns", None)
    pd.set_option("display.max_rows", 200)


def resolve_file(info: dict, out_dir: Path):
    """把 state.json 裡的檔案路徑轉成這台電腦上的實際路徑；檔案不存在就回傳 None。"""
    if not info.get("file"):
        return None
    f = Path(info["file"])
    if not f.is_absolute():
        f = out_dir / f
    return f if f.exists() else None


def latest_file(state, key, out_dir: Path):
    info = state.get(key, {})
    f = resolve_file(info, out_dir)
    return (f, info.get("period", "")) if f else (None, "")


def show_and_save(state, out_dir: Path, save_csv: bool):
    setup_pandas_display()
    clean_dir = out_dir / "clean"

    # ---- 最新月份 ----
    f, period = latest_file(state, DATASETS[0]["key"], out_dir)
    print("\n" + "=" * 70)
    if not f:
        print("【每月】還沒有下載到「鄉鎮戶數及人口數」。")
    else:
        monthly, sheet = parse_monthly(f)
        print(f"【每月】鄉鎮戶數及人口數　期別：{period}　檔案：{f.name}")
        if monthly is None or monthly.empty:
            print("  找不到臺北市三區的資料，請把 Excel 前 15 列貼給我。")
        else:
            print(monthly.set_index("區域別").drop(columns="縣市").T.to_string())
            if save_csv:
                clean_dir.mkdir(parents=True, exist_ok=True)
                out = clean_dir / f"戶數人口數_月_{period or 'latest'}_臺北市三區.csv"
                monthly.insert(0, "統計期別", period)
                monthly.to_csv(out, index=False, encoding="utf-8-sig")
                print(f"  → 已存 {out}")

    # ---- 最新年度 ----
    f, _ = latest_file(state, DATASETS[1]["key"], out_dir)
    print("\n" + "=" * 70)
    if not f:
        print("【每年】還沒有下載到「鄉鎮市區人口數按性別及年齡分」。")
        return
    year, detail = parse_yearly_latest(f)
    print(f"【每年】鄉鎮市區人口數按性別及年齡分　最新年度：{year} 年底　檔案：{f.name}")
    if detail is None:
        print("  找不到臺北市三區的資料。")
        return
    summary = yearly_summary(detail)
    print("\n◆ 人口概況與年齡結構")
    t = summary.set_index("區域別").T.astype(object)
    for idx in t.index:   # 人數顯示千分位整數，比例類顯示一位小數
        is_ratio = idx.endswith("%") or "比" in idx or "指數" in idx
        t.loc[idx] = [f"{v:.1f}" if is_ratio else f"{int(v):,}" for v in t.loc[idx]]
    print(t.to_string())
    print("\n◆ 以五歲為一組進行年齡組區分")
    print(five_year_groups(detail).to_string())

    if save_csv:
        clean_dir.mkdir(parents=True, exist_ok=True)
        d = detail.copy()
        d.insert(0, "年度", year)
        d["年齡標示"] = d["年齡"].map(lambda a: "100+" if a >= 100 else str(a))
        s = summary.copy()
        s.insert(0, "年度", year)
        out1 = clean_dir / f"人口按性別年齡_{year}_臺北市三區.csv"
        out2 = clean_dir / f"人口結構摘要_{year}_臺北市三區.csv"
        d.to_csv(out1, index=False, encoding="utf-8-sig")
        s.to_csv(out2, index=False, encoding="utf-8-sig")
        print(f"\n  → 已存 {out1}\n  → 已存 {out2}")


# ======================== 主程式 ========================
def launch_browser(p, show: bool):
    """啟動 Chromium；新電腦還沒裝瀏覽器時，自動執行 playwright install chromium 再試一次。"""
    try:
        return p.chromium.launch(headless=not show, slow_mo=200 if show else 0)
    except Exception as e:
        if "Executable doesn't exist" not in str(e):
            raise
        print("這台電腦還沒安裝 Playwright 的瀏覽器，正在自動安裝（只需要一次，約 1–2 分鐘）...")
        import subprocess
        subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], check=True)
        return p.chromium.launch(headless=not show, slow_mo=200 if show else 0)


def run_downloads(args, out_dir, state, state_path, errors):
    new_files = []
    with sync_playwright() as p:
        browser = launch_browser(p, args.show)
        context = browser.new_context(accept_downloads=True, locale="zh-TW")
        page = context.new_page()
        catcher = DownloadCatcher(context)
        for ds in DATASETS:
            try:
                frame = open_panel(page)   # 每個項目都重新載入頁面，避免殘留視窗干擾
                f = process_dataset(ds, frame, page, catcher, state, out_dir, args.force, args.inspect)
                if f:
                    new_files.append(f)
            except Exception as e:
                errors.append(f"{ds['title']}：{e}")
                print(f"錯誤：{e}")
                page.screenshot(path=str(out_dir / f"error_{ds['key']}.png"), full_page=True)
            save_state(state_path, state)
        browser.close()
    if not errors:
        state["_last_check"] = datetime.now().isoformat(timespec="seconds")
        save_state(state_path, state)
    return new_files


def hours_since_last_check(state):
    try:
        return (datetime.now() - datetime.fromisoformat(state["_last_check"])).total_seconds() / 3600
    except (KeyError, ValueError):
        return None


def main():
    import time
    t0 = time.perf_counter()

    ap = argparse.ArgumentParser(description="自動下載戶政司人口統計，並印出臺北市三區最新資料")
    ap.add_argument("--dir", default=DEFAULT_DIR, help="資料夾（預設：程式旁的 data）")
    ap.add_argument("--offline", action="store_true", help="不上網，只讀已下載的檔案並印出")
    ap.add_argument("--csv", action="store_true", help="確認印出的資料正確後，加這個參數存成乾淨 CSV")
    ap.add_argument("--show", action="store_true", help="顯示瀏覽器視窗")
    ap.add_argument("--force", action="store_true", help="不管多久前檢查過，都上網重新檢查並下載")
    ap.add_argument("--inspect", action="store_true", help="印出下載視窗結構以便除錯")
    args = ap.parse_args()

    out_dir = Path(args.dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    state_path = out_dir / "state.json"
    state = load_state(state_path)
    print(f"資料夾：{out_dir}")

    errors = []
    since = hours_since_last_check(state)
    have_files = all(latest_file(state, ds["key"], out_dir)[0] for ds in DATASETS)
    if args.offline:
        print("離線模式：不檢查網站。")
    elif since is not None and since < CHECK_INTERVAL_HOURS and have_files and not args.force:
        print(f"{since:.1f} 小時前才檢查過網站（間隔設定 {CHECK_INTERVAL_HOURS} 小時），這次略過。"
              "要立刻檢查請加 --force")
    else:
        t = time.perf_counter()
        new_files = run_downloads(args, out_dir, state, state_path, errors)
        print("\n下載結果：" + (f"新下載 {len(new_files)} 個檔案。" if new_files else "網站沒有新資料，使用現有檔案。")
              + f"（檢查網站花 {time.perf_counter() - t:.1f} 秒）")

    t = time.perf_counter()
    show_and_save(state, out_dir, args.csv)
    print(f"\n讀取並整理 Excel 花 {time.perf_counter() - t:.1f} 秒，總共 {time.perf_counter() - t0:.1f} 秒。")

    if errors:
        print("\n有錯誤：\n  " + "\n  ".join(errors))
        sys.exit(1)


if __name__ == "__main__":
    main()