import pandas as pd

src_file = r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline_merged.xlsx"
dst_file = r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline_merged_selected.xlsx"

# 读取Excel文件
excel_file = pd.ExcelFile(src_file)
selected_cases = set()

print(f"开始处理文件: {src_file}")
print(f"总共有 {len(excel_file.sheet_names)} 个sheet")

# 先从第一个sheet中找到符合条件的病例ID
first_sheet = excel_file.sheet_names[0]
print(f"\n从第一个sheet获取筛选条件: {first_sheet}")

df_first = pd.read_excel(src_file, sheet_name=first_sheet)

# 查找条件列
age_col = None
sex_col = None
id_col = None

for col in df_first.columns:
    col_str = str(col).lower()
    if 'sys_currentage' in col_str or 'currentage' in col_str:
        age_col = col
    elif 'stsex' in col_str or 'sex' in col_str:
        sex_col = col
    elif 'patientingroupid' in col_str or ('patient' in col_str and 'id' in col_str):
        id_col = col

print(f"年龄列: {age_col}")
print(f"性别列: {sex_col}")
print(f"ID列: {id_col}")

if age_col and sex_col and id_col:
    # 筛选条件: sys_currentage < 55 且 stsex = 1 (男性<55岁)
    # 或者: sys_currentage < 65 且 stsex = 0 (女性<65岁)
    condition1 = (df_first[age_col] < 55) & (df_first[sex_col] == 1)
    condition2 = (df_first[age_col] < 65) & (df_first[sex_col] == 0)
    
    selected_df = df_first[condition1 | condition2]
    selected_ids = set(selected_df[id_col].dropna().astype(str))
    
    print(f"\n筛选结果:")
    print(f"  总患者数: {len(df_first)}")
    print(f"  条件1 (男性<55岁): {len(df_first[condition1])}")
    print(f"  条件2 (女性<65岁): {len(df_first[condition2])}")
    print(f"  符合条件的病例数: {len(selected_ids)}")
else:
    print("❌ 未找到必要的列，将提取所有数据")
    selected_ids = None

# 提取所有sheet中符合条件的数据
with pd.ExcelWriter(dst_file, engine='openpyxl') as writer:
    sheet_count = 0
    total_selected_rows = 0
    
    for sheet_name in excel_file.sheet_names:
        sheet_count += 1
        print(f"\n[{sheet_count}/{len(excel_file.sheet_names)}] 处理sheet: {sheet_name}")
        
        try:
            df = pd.read_excel(src_file, sheet_name=sheet_name)
            print(f"  原始数据: {len(df)} 行")
            
            if selected_ids is not None:
                # 查找ID列
                sheet_id_col = None
                for col in df.columns:
                    col_str = str(col).lower()
                    if 'patientingroupid' in col_str or ('patient' in col_str and 'id' in col_str):
                        sheet_id_col = col
                        break
                
                if sheet_id_col:
                    # 筛选符合条件的行
                    mask = df[sheet_id_col].astype(str).isin(selected_ids)
                    filtered_df = df[mask]
                    print(f"  筛选后数据: {len(filtered_df)} 行")
                    total_selected_rows += len(filtered_df)
                    
                    # 验证筛选结果
                    if len(filtered_df) == 0:
                        print(f"  ⚠️  该sheet没有找到符合条件的数据")
                    elif len(filtered_df) != len(selected_ids):
                        missing_count = len(selected_ids) - len(filtered_df)
                        print(f"  ⚠️  缺少 {missing_count} 个病例的数据")
                else:
                    print(f"  ⚠️  未找到ID列，保留所有数据")
                    filtered_df = df
                    total_selected_rows += len(filtered_df)
            else:
                filtered_df = df
                total_selected_rows += len(filtered_df)
            
            # 保存到新文件
            filtered_df.to_excel(writer, sheet_name=sheet_name, index=False)
            
        except Exception as e:
            print(f"  ❌ 处理sheet时出错: {str(e)}")
            continue

print(f"\n✅ 筛选完成!")
print(f"  输出文件: {dst_file}")
print(f"  总筛选行数: {total_selected_rows}")
if selected_ids:
    print(f"  每个sheet预期行数: {len(selected_ids)}")
    expected_total = len(selected_ids) * len(excel_file.sheet_names)
    print(f"  预期总行数: {expected_total}")
    if total_selected_rows != expected_total:
        print(f"  ⚠️  实际行数与预期不符，可能某些sheet缺少数据")