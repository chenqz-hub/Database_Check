import pandas as pd
import numpy as np

src_file = r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline_merged_selected.xlsx"
dst_file = r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline/20250924 PCI组_本次DCB_PCI_PTCA患者_baseline_merged_selected_wide.xlsx"

# 读取Excel文件
excel_file = pd.ExcelFile(src_file)
print(f"总共有 {len(excel_file.sheet_names)} 个sheet")

# 存储所有数据框
dataframes = {}
patient_info = {}  # 存储患者基本信息用于验证

for sheet_name in excel_file.sheet_names:
    print(f"\n读取sheet: {sheet_name}")
    df = pd.read_excel(src_file, sheet_name=sheet_name)
    
    # 查找关键列
    id_col = None
    age_col = None
    
    for col in df.columns:
        col_str = str(col).lower()
        if 'patientingroupid' in col_str or ('patient' in col_str and 'id' in col_str):
            id_col = col
        elif 'sys_currentage' in col_str or 'currentage' in col_str:
            age_col = col
    
    print(f"  ID列: {id_col}, 年龄列: {age_col}")
    print(f"  数据行数: {len(df)}")
    
    if id_col:
        # 检查患者信息一致性
        for idx, row in df.iterrows():
            patient_id = str(row[id_col])
            if pd.notna(patient_id) and patient_id != 'nan':
                current_age = row[age_col] if age_col and pd.notna(row[age_col]) else None
                
                if patient_id in patient_info:
                    # 检查年龄是否一致
                    stored_age = patient_info[patient_id]['age']
                    if stored_age is not None and current_age is not None:
                        if abs(stored_age - current_age) > 1:  # 允许1岁误差
                            print(f"  ⚠️  患者 {patient_id} 年龄不一致: {stored_age} vs {current_age}")
                else:
                    patient_info[patient_id] = {
                        'age': current_age,
                        'first_sheet': sheet_name
                    }
        
        # 设置ID为索引，准备合并
        df_indexed = df.set_index(id_col)
        # 为列名添加sheet前缀（除了ID列）
        df_indexed.columns = [f"{sheet_name}_{col}" if col != id_col else col for col in df_indexed.columns]
        dataframes[sheet_name] = df_indexed
    else:
        print(f"  ⚠️  未找到ID列，跳过此sheet")

print(f"\n总共有效患者数: {len(patient_info)}")

# 开始合并数据框
if dataframes:
    print("\n开始合并数据...")
    
    # 使用外连接合并所有数据框
    merged_df = None
    for sheet_name, df in dataframes.items():
        if merged_df is None:
            merged_df = df
            print(f"  初始化: {sheet_name} ({len(df)} 行)")
        else:
            before_merge = len(merged_df)
            merged_df = merged_df.join(df, how='outer', rsuffix='_dup')
            after_merge = len(merged_df)
            print(f"  合并: {sheet_name} ({len(df)} 行) -> 总行数: {after_merge}")
            
            if after_merge > before_merge:
                print(f"    ⚠️  合并后行数增加了 {after_merge - before_merge} 行")
    
    # 检查重复列（可能由于列名冲突产生）
    duplicate_cols = [col for col in merged_df.columns if '_dup' in col]
    if duplicate_cols:
        print(f"\n⚠️  发现重复列: {duplicate_cols}")
        for dup_col in duplicate_cols:
            original_col = dup_col.replace('_dup', '')
            if original_col in merged_df.columns:
                # 比较两列的差异
                diff_mask = merged_df[original_col] != merged_df[dup_col]
                diff_count = diff_mask.sum()
                if diff_count > 0:
                    print(f"    {original_col} vs {dup_col}: {diff_count} 个不同值")
    
    # 重置索引，使patientID成为普通列
    merged_df.reset_index(inplace=True)
    
    print(f"\n合并完成:")
    print(f"  最终行数: {len(merged_df)}")
    print(f"  最终列数: {len(merged_df.columns)}")
    
    # 保存到新文件
    with pd.ExcelWriter(dst_file, engine='openpyxl') as writer:
        merged_df.to_excel(writer, sheet_name='merged_data', index=False)
        
        # 如果有问题患者，单独保存
        if duplicate_cols:
            problem_df = merged_df[['patientingroupid'] + [col for col in merged_df.columns if '_dup' in col or any(dup.replace('_dup', '') == col for dup in duplicate_cols)]]
            problem_df.to_excel(writer, sheet_name='potential_conflicts', index=False)
    
    print(f"\n文件已保存: {dst_file}")
    
    if duplicate_cols:
        print("\n⚠️  发现潜在冲突，请检查 'potential_conflicts' sheet")
else:
    print("\n❌ 没有有效的数据可以合并")