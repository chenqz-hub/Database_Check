import pandas as pd
import re

src_file = r"data/CHD database till 202509/20250924  PCI组_sorted.xlsx"
all_groups = set()
excel_file = pd.ExcelFile(src_file)
for sheet_name in excel_file.sheet_names:
    df = pd.read_excel(src_file, sheet_name=sheet_name)
    # 查找groupname列
    groupname_columns = [col for col in df.columns if 'groupname' in str(col).lower() or 'group_name' in str(col).lower() or '分组' in str(col)]
    if groupname_columns:
        col = groupname_columns[0]
        unique_groups = df[col].dropna().unique()
        for g in unique_groups:
            all_groups.add(str(g).strip())

print("所有唯一的groupname分组:")
for g in sorted(all_groups):
    print(g)
