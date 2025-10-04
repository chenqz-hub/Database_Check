"""
文件校对模块
"""

class FileComparer:
    def compare(self, file1, file2):
        """对比两个Excel文件的sheet名称，返回各自的sheet列表和差异。"""
        import pandas as pd
        # 获取sheet名称
        sheets1 = set(pd.ExcelFile(file1).sheet_names)
        sheets2 = set(pd.ExcelFile(file2).sheet_names)
        only_in_file1 = sheets1 - sheets2
        only_in_file2 = sheets2 - sheets1
        common = sheets1 & sheets2
        return {
            'file1_sheets': list(sheets1),
            'file2_sheets': list(sheets2),
            'only_in_file1': list(only_in_file1),
            'only_in_file2': list(only_in_file2),
            'common': list(common)
        }
