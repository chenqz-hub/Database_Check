import pandas as pd
import os

# 输入文件列表
input_files = [
    r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次DCB患者_baseline.xlsx",
    r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次PCI患者_baseline.xlsx", 
    r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次仅PTCA患者_baseline.xlsx"
]

# 输出文件
output_file = r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline_merged.xlsx"

print("开始合并文件...")

# 获取所有文件的sheet名称，确保一致性
all_sheets = set()
file_sheets = {}

for file_path in input_files:
    print(f"\n检查文件: {os.path.basename(file_path)}")
    excel_file = pd.ExcelFile(file_path)
    file_sheets[file_path] = excel_file.sheet_names
    all_sheets.update(excel_file.sheet_names)
    print(f"  包含sheet数: {len(excel_file.sheet_names)}")

print(f"\n总共唯一sheet数: {len(all_sheets)}")

# 按sheet合并数据
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    total_merged_rows = 0
    
    sheet_count = 0
    for sheet_name in sorted(all_sheets):
        sheet_count += 1
        print(f"\n[{sheet_count}/{len(all_sheets)}] 合并sheet: {sheet_name}")
        combined_df = None
        sheet_total_rows = 0
        
        try:
            for i, file_path in enumerate(input_files):
                if sheet_name in file_sheets[file_path]:
                    print(f"  读取文件 {i+1}/3: {os.path.basename(file_path)}", end=" ")
                    df = pd.read_excel(file_path, sheet_name=sheet_name)
                    print(f"({len(df)} 行)")
                    
                    if combined_df is None:
                        combined_df = df
                    else:
                        # 使用concat合并，保持所有数据
                        combined_df = pd.concat([combined_df, df], ignore_index=True)
                    
                    sheet_total_rows += len(df)
                else:
                    print(f"  {os.path.basename(file_path)}: 缺失此sheet")
            
            if combined_df is not None:
                print(f"  保存sheet到文件...", end=" ")
                # 保存合并后的sheet
                combined_df.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f"完成 (合并后总行数: {len(combined_df)})")
                total_merged_rows += len(combined_df)
        except Exception as e:
            print(f"  ❌ 处理sheet时出错: {str(e)}")
            continue
            
            # 检查是否有重复的patientID
            id_cols = [col for col in combined_df.columns if 'patientingroupid' in str(col).lower()]
            if id_cols:
                id_col = id_cols[0]
                unique_patients = combined_df[id_col].nunique()
                total_patients = len(combined_df)
                if unique_patients != total_patients:
                    print(f"  ⚠️  发现重复患者: 总行数 {total_patients}, 唯一患者 {unique_patients}")
        else:
            print(f"  ❌ 该sheet在所有文件中都不存在")

print(f"\n合并完成:")
print(f"  输出文件: {output_file}")
print(f"  总合并行数: {total_merged_rows}")

# 生成合并统计报告
summary_data = []
for file_path in input_files:
    file_name = os.path.basename(file_path)
    excel_file = pd.ExcelFile(file_path)
    
    # 计算第一个sheet的行数作为患者数参考
    first_sheet = excel_file.sheet_names[0]
    df_first = pd.read_excel(file_path, sheet_name=first_sheet)
    patient_count = len(df_first)
    
    summary_data.append({
        'File': file_name,
        'Sheets': len(excel_file.sheet_names),
        'Patients': patient_count
    })

summary_df = pd.DataFrame(summary_data)
print(f"\n文件统计:")
print(summary_df.to_string(index=False))

print("\n所有文件合并完成！")