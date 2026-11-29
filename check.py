import pandas as pd

f = r"C:\Users\user\ris_population_data\raw\鄉鎮市區人口數按性別及年齡分_年\20261129_鄉鎮市區人口數按性別及年齡分(96).xls"
sheets = pd.read_excel(f, sheet_name=None, header=None, dtype=str)

print("工作表：", list(sheets.keys())[:20], "... 共", len(sheets), "個")
name, df = next(iter(sheets.items()))
print(f"\n=== 第一個工作表「{name}」前 12 列 ===")
print(df.head(12).to_string(max_colwidth=15))

print("\n=== 含「大安」的位置（最多 5 筆）===")
hits = 0
for name, df in sheets.items():
    for r, row in df.iterrows():
        for c, v in enumerate(row):
            if isinstance(v, str) and "大安" in v:
                print(f"工作表={name} 列={r} 欄={c} 內容={v!r}")
                print("  整列：", [x for x in row.tolist()[:8]])
                hits += 1
                break
        if hits >= 5: break
    if hits >= 5: break