import pandas as pd

src_file = r"data/CHD database till 202509/20250924 CAG group Data/20250924  CAG 组_无明显狭窄组.xlsx"
dst_file = r"data/CHD database till 202509/20250924 CAG group Data/20250924  CAG 组_无明显狭窄组_filtered.xlsx"
keep_sheets = [
    "患者住院阶段_RYYBQK_577入院一般情况",
    "患者住院阶段_RYYBQK_577_rm入院一般情况血压",
    "患者住院阶段_XGWXYS_579相关危险因素",
    "患者住院阶段_ZYQJKXXBKSYWZL_582_rm住院期",
    "患者住院阶段_ZYQJQTXXGYWZL_586_rm住院期间",
    "患者住院阶段_XGNPD_600心功能评定",
    "患者住院阶段_JCBS_616基础病史",
    "患者住院阶段_SYSJC_617实验室检查",
    "患者住院阶段_GZDMZYBGD_618冠状动脉造影报告单",
    "患者住院阶段_SYSJC2实验室检查2"
]

excel_file = pd.ExcelFile(src_file)
with pd.ExcelWriter(dst_file, engine='openpyxl') as writer:
    for sheet in keep_sheets:
        if sheet in excel_file.sheet_names:
            df = pd.read_excel(src_file, sheet_name=sheet)
            df.to_excel(writer, sheet_name=sheet, index=False)
        else:
            print(f"警告: 未找到sheet: {sheet}")
print(f"已保存新文件: {dst_file}")
