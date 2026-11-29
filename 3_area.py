import json
from pathlib import Path
import pandas as pd

TARGET_DISTRICTS = ["中山區", "大安區", "信義區"]

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"

FILE_115 = DATA_DIR / "鄉鎮戶數及人口數-115年10月.xls"
FILE_AGE_HISTORY = DATA_DIR / "鄉鎮市區人口數按性別及年齡分(96).xls"


def clean_text(val) -> str:
  if pd.isna(val):
    return ""
  return str(val).replace(" ", "").replace(" ", "").strip()


def get_115_population_list(
    filepath: Path, districts: list[str]
) -> list[dict]:
  """從 115年10月 資料擷取指定行政區戶數與人口數，回傳 list[dict]。"""
  df = pd.read_excel(
      filepath, sheet_name="臺北市", header=None, engine="calamine"
  )

  data = df.iloc[3:].copy()
  data.columns = ["區域別", "戶數", "人口數_計", "人口數_男", "人口數_女"]
  data["區域別"] = data["區域別"].apply(clean_text)

  filtered = data[data["區域別"].isin(districts)].copy()
  records: list[dict] = []

  for _, row in filtered.iterrows():
    records.append({
        "統計期間": "115年10月底",
        "行政區": row["區域別"],
        "戶數": int(pd.to_numeric(row["戶數"], errors="coerce") or 0),
        "人口數_計": int(pd.to_numeric(row["人口數_計"], errors="coerce") or 0),
        "人口數_男": int(pd.to_numeric(row["人口數_男"], errors="coerce") or 0),
        "人口數_女": int(pd.to_numeric(row["人口數_女"], errors="coerce") or 0),
    })

  return records


def get_gender_age_list(
    filepath: Path, districts: list[str]
) -> list[dict]:
  """從 96～114年 資料擷取指定行政區各年度、性別、年齡人口數，回傳 list[dict]。"""
  records: list[dict] = []

  with pd.ExcelFile(filepath, engine="calamine") as xls:
    for sheet_name in xls.sheet_names:
      df = pd.read_excel(xls, sheet_name=sheet_name, header=None)

      header_row = 3
      for r in range(min(8, len(df))):
        row_texts = [clean_text(x) for x in df.iloc[r].tolist()]
        if "區域別" in row_texts:
          header_row = r
          break

      row_texts = [clean_text(x) for x in df.iloc[header_row].tolist()]
      col_gender = row_texts.index("性別") if "性別" in row_texts else 0
      col_region = row_texts.index("區域別") if "區域別" in row_texts else 2
      col_total = col_region + 1
      age_start_col = col_region + 2

      age_row = header_row + 1
      age_col_map: dict[int, str] = {}
      for c in range(age_start_col, df.shape[1]):
        val_age = df.iloc[age_row, c] if age_row < len(df) else None
        val_top = str(df.iloc[header_row, c]).strip()
        if pd.notna(val_age) and str(val_age).strip() != "":
          try:
            age_label = str(int(float(str(val_age).strip())))
            age_col_map[c] = age_label
          except ValueError:
            pass
        elif "100+" in val_top:
          age_col_map[c] = "100+"

      current_gender = None
      in_taipei = False

      for idx in range(age_row + 1, len(df)):
        g_text = clean_text(df.iloc[idx, col_gender])
        if g_text in ("男", "女"):
          current_gender = g_text
          in_taipei = False

        reg_name = clean_text(df.iloc[idx, col_region])
        if not reg_name:
          continue

        if reg_name in ("臺北市", "台北市"):
          in_taipei = True
          continue

        if in_taipei:
          if reg_name in districts:
            total_pop = int(
                pd.to_numeric(df.iloc[idx, col_total], errors="coerce") or 0
            )
            age_dict: dict[str, int] = {}
            for c, age_label in age_col_map.items():
              pop_val = int(
                  pd.to_numeric(df.iloc[idx, c], errors="coerce") or 0
              )
              age_dict[age_label] = pop_val
              # 同時存成扁平紀錄，方便轉 DataFrame 或匯出
              records.append({
                  "年度": sheet_name,
                  "行政區": reg_name,
                  "性別": current_gender or "未知",
                  "總人口數": total_pop,
                  "年齡": age_label,
                  "人口數": pop_val,
              })
          elif (
              reg_name.endswith(("市", "縣"))
              or "總計" in reg_name
              or "臺灣省" in reg_name
          ):
            in_taipei = False

  return records


# --- 之後有需要存成獨立檔案時再呼叫 ---
def save_list_to_json(data: list[dict], filename: str) -> Path:
  out_path = BASE_DIR / filename
  with open(out_path, "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=2)
  return out_path


def save_list_to_excel(
    data: list[dict], filename: str, sheet_name: str = "data"
) -> Path:
  out_path = BASE_DIR / filename
  df = pd.DataFrame(data)
  with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name=sheet_name, index=False)
  return out_path


if __name__ == "__main__":
  pop_115_list: list[dict] = get_115_population_list(
      FILE_115, TARGET_DISTRICTS
  )
  age_history_list: list[dict] = get_gender_age_list(
      FILE_AGE_HISTORY, TARGET_DISTRICTS
  )

  print(f"115年10月 list 筆數：{len(pop_115_list)}")
  print(pop_115_list)

  print(f"\n歷年性別年齡 list 筆數：{len(age_history_list)}")
  print(age_history_list[:5])

  # 之後若需要存檔，取消下方註解即可：
  # save_list_to_json(pop_115_list, "taipei_115_10_pop.json")
  # save_list_to_excel(age_history_list, "taipei_age_history.xlsx", sheet_name="age_data")