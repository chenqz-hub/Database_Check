import pandas as pd
import os
import re

def sort_excel_sheets_by_column(src_path, dst_path, sort_col):
    print(f"处理文件: {src_path}")
    xls = pd.ExcelFile(src_path)
    writer = pd.ExcelWriter(dst_path, engine='openpyxl')
    
    def safe_sheet_name(name):
        # Excel sheet名不能包含: \ / ? * [ ]，且长度不超过31字符
        clean_name = re.sub(r'[\\/?*\[\]]', '_', name)
        return clean_name[:31]
    
    for sheet in xls.sheet_names:
        print(f"  处理sheet: {sheet}")
        try:
            # 读取原始数据，第一行作为列名
            df = pd.read_excel(xls, sheet_name=sheet, header=0)
            
            # 删除第二行（中文表头）
            if len(df) > 0:
                df = df.drop(df.index[0]).reset_index(drop=True)
                print(f"    已删除第二行中文表头")
            
            # 查找包含"patientingroupid"的列（不区分大小写）
            id_columns = [col for col in df.columns if 'patientingroupid' in str(col).lower()]
            
            if id_columns:
                # 使用第一个找到的patientingroupid列进行排序
                id_col = id_columns[0]
                print(f"    找到patientingroupid列: {id_col}")
                df = df.sort_values(by=id_col, ascending=True, na_position='last')
            elif sort_col.lower() in [col.lower() for col in df.columns]:
                # 查找指定的排序列（不区分大小写）
                matching_col = next(col for col in df.columns if col.lower() == sort_col.lower())
                print(f"    使用指定列排序: {matching_col}")
                df = df.sort_values(by=matching_col, ascending=True, na_position='last')
            else:
                print(f"    警告: 未找到排序列，保持原顺序")
            
            safe_name = safe_sheet_name(sheet)
            if safe_name != sheet:
                print(f"    Sheet名称已清理: {sheet} -> {safe_name}")
            
            df.to_excel(writer, sheet_name=safe_name, index=False)
            
        except Exception as e:
            print(f"    错误处理sheet {sheet}: {str(e)}")
            continue
    
    writer.close()
    print(f"完成处理，输出文件: {dst_path}")

if __name__ == "__main__":
    file1 = r"data/CHD database till 202509/20250924  CAG 组.xlsx"
    file2 = r"data/CHD database till 202509/20250924  PCI组.xlsx"
    out1 = r"data/CHD database till 202509/20250924  CAG 组_sorted.xlsx"
    out2 = r"data/CHD database till 202509/20250924  PCI组_sorted.xlsx"
    sort_col = "patientingroupid"
    
    print("开始处理Excel文件，删除中文表头并按patientingroupid排序...")
    print("="*60)
    
    sort_excel_sheets_by_column(file1, out1, sort_col)
    print("\n" + "="*60 + "\n")
    sort_excel_sheets_by_column(file2, out2, sort_col)
    
    print("\n" + "="*60)
    print(f"所有文件处理完成！")
    print(f"生成的文件: {os.path.basename(out1)}, {os.path.basename(out2)}")