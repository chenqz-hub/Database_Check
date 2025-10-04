from database_check.compare import FileComparer

if __name__ == "__main__":
    file1 = r"data/CHD database till 202509/20250924  CAG 组.xlsx"
    file2 = r"data/CHD database till 202509/20250924  PCI组.xlsx"
    comparer = FileComparer()
    result = comparer.compare(file1, file2)
    import pandas as pd
    # 构建DataFrame
    max_len = max(len(result['file1_sheets']), len(result['file2_sheets']), len(result['only_in_file1']), len(result['only_in_file2']), len(result['common']))
    def pad(lst):
        return lst + [''] * (max_len - len(lst))
    df = pd.DataFrame({
        'file1_sheets': pad(result['file1_sheets']),
        'file2_sheets': pad(result['file2_sheets']),
        'only_in_file1': pad(result['only_in_file1']),
        'only_in_file2': pad(result['only_in_file2']),
        'common': pad(result['common'])
    })
    # 输出到Excel
    df.to_excel('sheet_compare_result.xlsx', index=False)
    print('sheet名称对比结果已保存为 sheet_compare_result.xlsx')
