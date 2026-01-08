import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import warnings
warnings.filterwarnings('ignore')

def analyze_excel_structure(filename):
    """分析Excel文件结构"""
    print(f"\n=== 分析文件: {filename} ===")
    
    # 获取所有sheet名称
    xls = pd.ExcelFile(filename)
    print(f"Sheet列表: {xls.sheet_names}")
    
    # 分析每个sheet的结构
    sheet_info = {}
    for sheet_name in xls.sheet_names:
        df = pd.read_excel(filename, sheet_name=sheet_name)
        print(f"\nSheet: {sheet_name}")
        print(f"  - 形状: {df.shape}")
        print(f"  - 列名: {list(df.columns)}")
        
        # 显示前几行数据
        print("  - 前5行数据:")
        print(df.head().to_string())
        print("  - 后5行数据:")
        print(df.tail().to_string())
        
        sheet_info[sheet_name] = {
            'shape': df.shape,
            'columns': list(df.columns),
            'data': df
        }
    
    return sheet_info

def analyze_hospital_data(df, hospital_col=None, supplier_col=None):
    """分析医院和配送单位数据"""
    print(f"\n=== 分析医院数据 ===")
    
    if hospital_col is None:
        # 尝试识别医院列
        for col in df.columns:
            if '医院' in str(col) or '单位' in str(col):
                hospital_col = col
                break
    
    if supplier_col is None:
        # 尝试识别配送单位列
        for col in df.columns:
            if '配送' in str(col) or '供应' in str(col):
                supplier_col = col
                break
    
    print(f"医院列: {hospital_col}")
    print(f"配送单位列: {supplier_col}")
    
    if hospital_col and hospital_col in df.columns:
        hospitals = df[hospital_col].dropna().unique()
        print(f"医院数量: {len(hospitals)}")
        print(f"医院列表: {list(hospitals)[:10]}...")  # 只显示前10个
    
    if supplier_col and supplier_col in df.columns:
        suppliers = df[supplier_col].dropna().unique()
        print(f"配送单位数量: {len(suppliers)}")
        print(f"配送单位列表: {list(suppliers)[:10]}...")  # 只显示前10个
    
    return hospital_col, supplier_col

def match_data_between_files(summary_file, analysis_file):
    """匹配两个文件的数据"""
    print("\n=== 开始数据匹配 ===")
    
    # 分析流向汇总表（12个月数据）
    summary_sheets = analyze_excel_structure(summary_file)
    
    # 分析流向分析表
    analysis_sheets = analyze_excel_structure(analysis_file)
    
    return summary_sheets, analysis_sheets

def main():
    # 文件路径
    summary_file = "福建_2025年1-12月流向汇总表(26.1.4)(1)(1).xlsx"
    analysis_file = "福建基立福流向分析12.27月.xlsx"
    
    print("开始分析Excel文件...")
    
    try:
        # 匹配数据
        summary_sheets, analysis_sheets = match_data_between_files(summary_file, analysis_file)
        
        print("\n=== 分析完成 ===")
        print("请查看上述分析结果，确认数据结构后继续处理...")
        
    except Exception as e:
        print(f"处理过程中出现错误: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()