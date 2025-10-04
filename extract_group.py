import pandas as pd
import os
import re

def extract_group_data(src_path, dst_path, group_name):
    """根据groupname列提取指定分组的数据"""
    print(f"处理文件: {src_path}")
    print(f"提取分组: {group_name}")
    
    def safe_sheet_name(name):
        """清理sheet名称"""
        clean_name = re.sub(r'[\\/?*\[\]]', '_', name)
        return clean_name[:31]
    
    # 读取Excel文件
    excel_file = pd.ExcelFile(src_path)
    extracted_count = 0
    
    with pd.ExcelWriter(dst_path, engine='openpyxl') as writer:
        for sheet_name in excel_file.sheet_names:
            print(f"  处理sheet: {sheet_name}")
            
            try:
                # 读取数据
                df = pd.read_excel(src_path, sheet_name=sheet_name)
                
                # 查找groupname列（可能有不同的大小写或变体）
                groupname_columns = []
                for col in df.columns:
                    col_str = str(col).lower().strip()
                    if 'groupname' in col_str or 'group_name' in col_str or '分组' in col_str:
                        groupname_columns.append(col)
                
                if groupname_columns:
                    # 使用第一个找到的groupname列
                    groupname_col = groupname_columns[0]
                    print(f"    找到分组列: {groupname_col}")
                    
                    # 提取指定分组的数据
                    mask = df[groupname_col].astype(str).str.contains(group_name, case=False, na=False)
                    filtered_df = df[mask]
                    
                    if len(filtered_df) > 0:
                        print(f"    提取到 {len(filtered_df)} 条记录")
                        extracted_count += len(filtered_df)
                        
                        # 清理sheet名称
                        clean_sheet_name = safe_sheet_name(sheet_name)
                        if clean_sheet_name != sheet_name:
                            print(f"    Sheet名称已清理: {sheet_name} -> {clean_sheet_name}")
                        
                        # 保存到新文件
                        filtered_df.to_excel(writer, sheet_name=clean_sheet_name, index=False)
                    else:
                        print(f"    未找到匹配的记录")
                else:
                    print(f"    警告: 未找到groupname列，跳过此sheet")
                    # 如果没有groupname列，保存完整数据以确保完整性
                    clean_sheet_name = safe_sheet_name(sheet_name)
                    df.to_excel(writer, sheet_name=clean_sheet_name, index=False)
                    print(f"    保存完整数据 {len(df)} 条记录")
                
            except Exception as e:
                print(f"    错误处理sheet {sheet_name}: {str(e)}")
                # 发生错误时也尝试保存原始数据
                try:
                    df = pd.read_excel(src_path, sheet_name=sheet_name)
                    clean_sheet_name = safe_sheet_name(sheet_name)
                    df.to_excel(writer, sheet_name=clean_sheet_name, index=False)
                    print(f"    错误恢复：保存原始数据")
                except:
                    continue
    
    print(f"完成提取，总共提取 {extracted_count} 条记录")
    print(f"输出文件: {dst_path}")

if __name__ == "__main__":
    # 输入文件
    src_file = r"data/CHD database till 202509/20250924  PCI组_sorted.xlsx"

    # 先扫描所有sheet，收集所有唯一groupname
    all_groups = set()
    excel_file = pd.ExcelFile(src_file)
    for sheet_name in excel_file.sheet_names:
        df = pd.read_excel(src_file, sheet_name=sheet_name)
        groupname_columns = [col for col in df.columns if 'groupname' in str(col).lower() or 'group_name' in str(col).lower() or '分组' in str(col)]
        if groupname_columns:
            col = groupname_columns[0]
            unique_groups = df[col].dropna().unique()
            for g in unique_groups:
                all_groups.add(str(g).strip())

    # 批量提取每个分组
    for group_name in sorted(all_groups):
        dst_file = f"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_{group_name}.xlsx"
        print(f"\n==== 提取分组: {group_name} ====")
        extract_group_data(src_file, dst_file, group_name)
        print(f"分组 {group_name} 提取完成，输出文件: {dst_file}\n")

    print("\n所有分组数据提取完成！")