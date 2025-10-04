import pandas as pd
import os

# 输入文件列表
input_files = [
    r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次DCB患者.xlsx",
    r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次PCI患者.xlsx",
    r"data/CHD database till 202509/20250924 PCI group Data/20250924 PCI组_本次仅PTCA患者.xlsx"
]

# 需要保留的sheet列表
keep_sheets = [
    "患者住院阶段_RYYBQK_588入院一般情况",
    "患者住院阶段_RYYBQK_588_rm入院一般情况血压",
    "患者住院阶段_XGWXYS_590相关危险因素", 
    "患者住院阶段_XGNPD_601心功能评定",
    "患者住院阶段_ZYQJKXXBKSYWZL_604_rm住院期",
    "患者住院阶段_ZYQJQTXXGYWZL_605_rm住院期间",
    "患者住院阶段_JCBS_611基础病史",
    "患者住院阶段_SYSJC_613实验室检查",
    "患者住院阶段_GZDMZYBGD_614冠状动脉造影报告单",
    "患者住院阶段_GXBJRZL_615冠心病介入治疗",
    "患者住院阶段_JZJRHZSHJC_621急诊介入患者术后检查",
    "患者住院阶段_HZZYQJDCBXQ_1044患者住院期间DC",
    "患者住院阶段_BSYSJC住院期间实验室检查2"
]

for input_file in input_files:
    print(f"\n处理文件: {input_file}")
    
    # 生成输出文件名 (在原文件名后添加_baseline)
    base_name = os.path.splitext(input_file)[0]
    output_file = f"{base_name}_baseline.xlsx"
    
    try:
        excel_file = pd.ExcelFile(input_file)
        print(f"  原始sheet数: {len(excel_file.sheet_names)}")
        
        kept_count = 0
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            for sheet in keep_sheets:
                if sheet in excel_file.sheet_names:
                    df = pd.read_excel(input_file, sheet_name=sheet)
                    df.to_excel(writer, sheet_name=sheet, index=False)
                    print(f"    保留sheet: {sheet} ({len(df)} 行)")
                    kept_count += 1
                else:
                    print(f"    ❌ 未找到sheet: {sheet}")
        
        print(f"  保留sheet数: {kept_count}/{len(keep_sheets)}")
        print(f"  输出文件: {output_file}")
        
    except Exception as e:
        print(f"  ❌ 处理失败: {str(e)}")

print("\n所有文件处理完成！")