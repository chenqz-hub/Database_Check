import pandas as pd
import os
import re

def translate_headers_to_english(src_path, dst_path):
    """将Excel文件中所有sheet的中文表头翻译为英语"""
    print(f"处理文件: {src_path}")
    
    # 中文到英文的映射字典
    header_translation = {
        # 基本信息相关
        '患者ID': 'patient_id',
        '入组ID': 'enrollment_id', 
        'patientingroupid': 'patient_in_group_id',
        '姓名': 'name',
        '性别': 'gender',
        '年龄': 'age',
        '出生日期': 'birth_date',
        '联系电话': 'phone',
        '家庭住址': 'address',
        '身份证号': 'id_number',
        '医保类型': 'insurance_type',
        
        # 医疗信息相关
        '入院日期': 'admission_date',
        '出院日期': 'discharge_date',
        '诊断': 'diagnosis',
        '主要诊断': 'primary_diagnosis',
        '次要诊断': 'secondary_diagnosis',
        '手术日期': 'surgery_date',
        '手术类型': 'surgery_type',
        '医生': 'doctor',
        '主治医师': 'attending_physician',
        
        # 检查结果相关
        '血压': 'blood_pressure',
        '心率': 'heart_rate',
        '体重': 'weight',
        '身高': 'height',
        'BMI': 'bmi',
        '血糖': 'blood_glucose',
        '胆固醇': 'cholesterol',
        '甘油三酯': 'triglyceride',
        
        # 随访相关
        '随访日期': 'followup_date',
        '随访时间': 'followup_time',
        '随访方式': 'followup_method',
        '随访结果': 'followup_result',
        '生存状态': 'survival_status',
        
        # 药物治疗相关
        '用药情况': 'medication_status',
        '药物名称': 'medication_name',
        '剂量': 'dosage',
        '频次': 'frequency',
        '开始时间': 'start_time',
        '结束时间': 'end_time',
        
        # 实验室检查相关
        '血红蛋白': 'hemoglobin',
        '白细胞': 'white_blood_cell',
        '红细胞': 'red_blood_cell',
        '血小板': 'platelet',
        '肌酐': 'creatinine',
        '尿素氮': 'urea_nitrogen',
        
        # 心功能相关
        '射血分数': 'ejection_fraction',
        '左室舒张末期内径': 'lvedd',
        '左室收缩末期内径': 'lvesd',
        '室壁厚度': 'wall_thickness',
        
        # 其他常见字段
        '备注': 'remarks',
        '注释': 'comments',
        '状态': 'status',
        '类型': 'type',
        '结果': 'result',
        '值': 'value',
        '时间': 'time',
        '日期': 'date'
    }
    
    def translate_column_name(col_name):
        """翻译列名"""
        if pd.isna(col_name) or col_name == '':
            return col_name
            
        col_str = str(col_name).strip()
        
        # 直接匹配
        if col_str in header_translation:
            return header_translation[col_str]
        
        # 部分匹配 - 查找包含关键词的列名
        for chinese, english in header_translation.items():
            if chinese in col_str:
                # 替换中文部分，保留其他字符
                translated = col_str.replace(chinese, english)
                # 清理特殊字符，用下划线替换
                translated = re.sub(r'[^\w\s]', '_', translated)
                translated = re.sub(r'\s+', '_', translated)
                return translated.lower()
        
        # 如果没有找到匹配，将中文字符替换为拼音或保持原样
        # 这里简单处理：移除特殊字符，用下划线替换空格
        cleaned = re.sub(r'[^\w\s]', '_', col_str)
        cleaned = re.sub(r'\s+', '_', cleaned)
        return cleaned.lower()
    
    def safe_sheet_name(name):
        """清理sheet名称"""
        clean_name = re.sub(r'[\\/?*\[\]]', '_', name)
        return clean_name[:31]
    
    # 读取Excel文件
    excel_file = pd.ExcelFile(src_path)
    
    with pd.ExcelWriter(dst_path, engine='openpyxl') as writer:
        for sheet_name in excel_file.sheet_names:
            print(f"  处理sheet: {sheet_name}")
            
            try:
                # 读取数据
                df = pd.read_excel(src_path, sheet_name=sheet_name)
                
                # 翻译列名
                new_columns = []
                for col in df.columns:
                    translated = translate_column_name(col)
                    new_columns.append(translated)
                    if str(col) != str(translated):
                        print(f"    {col} -> {translated}")
                
                df.columns = new_columns
                
                # 清理sheet名称
                clean_sheet_name = safe_sheet_name(sheet_name)
                if clean_sheet_name != sheet_name:
                    print(f"    Sheet名称已清理: {sheet_name} -> {clean_sheet_name}")
                
                # 保存到新文件
                df.to_excel(writer, sheet_name=clean_sheet_name, index=False)
                
            except Exception as e:
                print(f"    错误处理sheet {sheet_name}: {str(e)}")
                continue
    
    print(f"完成翻译，输出文件: {dst_path}")

if __name__ == "__main__":
    # 输入文件
    file1 = r"data/CHD database till 202509/20250924  PCI组_sorted.xlsx"
    file2 = r"data/CHD database till 202509/20250924  CAG 组_sorted.xlsx"
    
    # 输出文件
    output1 = r"data/CHD database till 202509/20250924  PCI组_sorted_english.xlsx"
    output2 = r"data/CHD database till 202509/20250924  CAG 组_sorted_english.xlsx"
    
    # 翻译两个文件
    translate_headers_to_english(file1, output1)
    print("\n" + "="*50 + "\n")
    translate_headers_to_english(file2, output2)
    
    print("\n所有文件的表头翻译完成！")