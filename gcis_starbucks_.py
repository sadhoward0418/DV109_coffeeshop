"""
從商工行政資料開放平臺 API 抓「星巴克」相關登記資料
用法:pip install requests pandas ; python gcis_starbucks.py

注意:
1. API_ID 請到網站「資料目錄」→ 找「公司登記基本資料-應用一」→ 查看 API 路徑,確認 GUID 是否正確。
2. 若要抓「分公司」(門市常登記為分公司),請在資料目錄另找分公司相關資料集,換上它的 API_ID 與欄位。
3. 此腳本我無法在這裡連網測試,第一次跑請先看 print 出來的欄位名稱。
"""
import sqlite3
import time

import pandas as pd
import requests

API_ID = "5F64D864-61CB-4D0D-8AD9-492047CC1EA6"  # 公司登記基本資料-應用一(請自行核對)
BASE = f"https://data.gcis.nat.gov.tw/od/data/api/{API_ID}"
KEYWORD = "星巴克"
PAGE = 500


def fetch_all():
    rows, skip = [], 0
    while True:
        params = {
            "$format": "json",
            "$filter": f"Company_Name like {KEYWORD} and Company_Status eq 01",  # 01 = 核准設立
            "$skip": skip,
            "$top": PAGE,
        }
        r = requests.get(BASE, params=params, timeout=30)
        r.raise_for_status()
        data = r.json() if r.text.strip() else []
        if not data:
            break
        rows.extend(data)
        print(f"已取得 {len(rows)} 筆")
        if len(data) < PAGE:
            break
        skip += PAGE
        time.sleep(1)  # 禮貌性間隔
    return rows


if __name__ == "__main__":
    df = pd.DataFrame(fetch_all())
    print(df.columns.tolist())
    print(df.head())
    df.to_csv("starbucks_gcis.csv", index=False, encoding="utf-8-sig")
    with sqlite3.connect("starbucks_gcis.db") as con:
        df.to_sql("gcis_starbucks", con, if_exists="replace", index=False)

if df.empty:
    print("查無資料，略過匯出 CSV 與寫入 SQLite。")
else:
    df.to_csv("starbucks_gcis.csv", index=False, encoding="utf-8-sig")
    with sqlite3.connect("starbucks_gcis.db") as con:
        df.to_sql("gcis_starbucks", con, if_exists="replace", index=False)