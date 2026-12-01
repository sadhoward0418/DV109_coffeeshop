import requests
import pandas as pd
from shapely.geometry import shape, Point

TARGET_DISTRICTS = ["中山區", "大安區", "信義區"]
# ==========================================
# 3. 抓取 內政部戶政司 三區人口與年齡結構
# ==========================================
def fetch_population():
    print("\n[3/4] 正在抓取內政部戶政司人口與年齡結構資料...")
    candidate_months = ["11510", "11509", "11508", "11507"]
    latest_ym = None

    for ym in candidate_months:
        url = f"https://www.ris.gov.tw/rs-opendata/api/v1/datastore/ODRP014/{ym}"
        resp = requests.get(url, params={"COUNTY": "臺北市", "TOWN": "大安區", "page": 1}, timeout=15)
        if resp.status_code == 200 and resp.json().get("responseData"):
            latest_ym = ym
            print(f"   使用最新統計月份：民國 {ym[:3]} 年 {ym[3:]} 月")
            break

    if not latest_ym:
        print("   無法取得內政部戶政司資料，跳過此步驟。")
        return

    results = []
    for district in TARGET_DISTRICTS:
        url = f"https://www.ris.gov.tw/rs-opendata/api/v1/datastore/ODRP014/{latest_ym}"
        page = 1
        district_rows = []
        while True:
            resp = requests.get(
                url, params={"COUNTY": "臺北市", "TOWN": district, "page": page}, timeout=15
            ).json()
            rows = resp.get("responseData", [])
            if not rows:
                break
            for r in rows:
                if district in str(r.get("site_id", "")):
                    district_rows.append(r)
            if page >= int(resp.get("totalPage", 1)):
                break
            page += 1

        age_0_19 = age_20_39 = age_40_59 = age_60_up = 0
        for row in district_rows:
            for age in range(0, 100):
                cnt = int(row.get(f"people_age_{age:03d}_m", 0) or 0) + int(row.get(f"people_age_{age:03d}_f", 0) or 0)
                if age < 20:
                    age_0_19 += cnt
                elif age < 40:
                    age_20_39 += cnt
                elif age < 60:
                    age_40_59 += cnt
                else:
                    age_60_up += cnt
            age_60_up += int(row.get("people_age_100up_m", 0) or 0) + int(row.get("people_age_100up_f", 0) or 0)

        total_pop = age_0_19 + age_20_39 + age_40_59 + age_60_up
        ratio_20_39 = round((age_20_39 / total_pop * 100), 2) if total_pop > 0 else 0

        results.append({
            "統計年月": latest_ym,
            "行政區": district,
            "總人口數": total_pop,
            "20歲以下": age_0_19,
            "20-39歲(主力客群)": age_20_39,
            "40-59歲(中壯年)": age_40_59,
            "60歲以上(銀髮族)": age_60_up,
            "20-39歲佔比(%)": ratio_20_39,
        })

    df = pd.DataFrame(results)
    df.to_csv("target_3_districts_population.csv", index=False, encoding="utf-8-sig")
    print(f"完成！共 {len(df)} 區 -> target_3_districts_population.csv")