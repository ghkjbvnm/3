import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import warnings
warnings.filterwarnings('ignore')

def extract_12month_summary():
    """提取12个月流向汇总表的年度总计数据"""
    print("=== 提取12个月流向汇总表数据 ===")
    
    # 读取流向汇总表
    summary_file = "福建_2025年1-12月流向汇总表(26.1.4)(1)(1).xlsx"
    
    # 读取月流向sheet
    df_monthly = pd.read_excel(summary_file, sheet_name='月流向')
    print(f"月流向sheet形状: {df_monthly.shape}")
    
    # 读取年度汇总sheet
    df_yearly = pd.read_excel(summary_file, sheet_name='>>年度汇总 YTD')
    print(f"年度汇总sheet形状: {df_yearly.shape}")
    print(f"年度汇总列名: {list(df_yearly.columns)}")
    print("年度汇总前几行:")
    print(df_yearly.head(10))
    
    # 读取总计sheet
    df_total = pd.read_excel(summary_file, sheet_name='总计')
    print(f"总计sheet形状: {df_total.shape}")
    print(f"总计列名: {list(df_total.columns)}")
    print("总计前几行:")
    print(df_total.head(10))
    
    return df_monthly, df_yearly, df_total

def extract_analysis_data():
    """提取流向分析表的数据"""
    print("\n=== 提取流向分析表数据 ===")
    
    analysis_file = "福建基立福流向分析12.27月.xlsx"
    
    # 先获取所有sheet名称
    xls = pd.ExcelFile(analysis_file)
    print(f"流向分析表的所有sheet: {xls.sheet_names}")
    
    # 读取流向分析sheet - 尝试可能的名称
    analysis_sheet = None
    for possible_name in ['流向分析', '分析', 'Analysis']:
        if possible_name in xls.sheet_names:
            analysis_sheet = possible_name
            break
    
    if analysis_sheet is None:
        # 如果没找到，使用第一个非隐藏sheet
        analysis_sheet = xls.sheet_names[0]
        print(f"未找到'流向分析' sheet，使用第一个sheet: {analysis_sheet}")
    
    df_analysis = pd.read_excel(analysis_file, sheet_name=analysis_sheet)
    print(f"流向分析sheet名称: {analysis_sheet}")
    print(f"流向分析sheet形状: {df_analysis.shape}")
    print(f"流向分析列名: {list(df_analysis.columns)}")
    print("流向分析前几行:")
    print(df_analysis.head(10))
    print("流向分析后几行:")
    print(df_analysis.tail(10))
    
    # 读取24年12.5g蛋白sheet
    if '24年12.5g蛋白' in xls.sheet_names:
        df_protein = pd.read_excel(analysis_file, sheet_name='24年12.5g蛋白')
        print(f"\n24年12.5g蛋白sheet形状: {df_protein.shape}")
        print(f"24年12.5g蛋白列名: {list(df_protein.columns)}")
        print("24年12.5g蛋白前几行:")
        print(df_protein.head(10))
    else:
        df_protein = None
        print("未找到'24年12.5g蛋白' sheet")
    
    return df_analysis, df_protein, xls.sheet_names

def calculate_monthly_totals(df_monthly):
    """计算12个月流向汇总表中每个医院的年度总计"""
    print("\n=== 计算12个月数据总计 ===")
    
    # 找出所有月份列
    month_columns = [col for col in df_monthly.columns if any(f"_{month}_" in col for month in range(1,13))]
    print(f"月份列: {month_columns[:10]}...")  # 显示前10个
    
    # 按医院和配送商分组计算年度总计
    # 假设医院名称在'医院名称'列，配送商在'配送商'列
    hospital_totals = df_monthly.groupby(['医院名称', '配送商'])[month_columns].sum()
    
    # 计算每行的年度总计
    df_monthly['年度总计'] = df_monthly[month_columns].sum(axis=1)
    
    # 按医院分组汇总
    hospital_summary = df_monthly.groupby('医院名称')['年度总计'].sum().reset_index()
    hospital_summary.columns = ['医院名称', '2025年年度总计']
    
    print(f"医院年度总计前10行:")
    print(hospital_summary.head(10))
    print(f"医院数量: {len(hospital_summary)}")
    
    return hospital_summary, df_monthly

def match_hospitals(summary_hospitals, analysis_hospitals):
    """匹配医院名称，找出新增医院"""
    print("\n=== 匹配医院名称 ===")
    
    summary_list = set(summary_hospitals['医院名称'].dropna().unique())
    analysis_list = set(analysis_hospitals['医院名称'].dropna().unique())
    
    print(f"流向汇总表医院数量: {len(summary_list)}")
    print(f"流向分析表医院数量: {len(analysis_list)}")
    
    # 找出匹配的医院
    matched_hospitals = summary_list & analysis_list
    print(f"匹配的医院数量: {len(matched_hospitals)}")
    
    # 找出在汇总表中有但分析表中没有的医院（新增医院）
    new_hospitals = summary_list - analysis_list
    print(f"新增医院数量: {len(new_hospitals)}")
    if new_hospitals:
        print("新增医院列表:")
        for hospital in sorted(list(new_hospitals))[:20]:  # 显示前20个
            print(f"  - {hospital}")
        if len(new_hospitals) > 20:
            print(f"  ... 还有{len(new_hospitals)-20}个医院")
    
    # 找出在分析表中有但汇总表中没有的医院
    missing_hospitals = analysis_list - summary_list
    print(f"分析表独有医院数量: {len(missing_hospitals)}")
    
    return matched_hospitals, new_hospitals, missing_hospitals

def create_matched_output(hospital_summary, df_analysis, new_hospitals):
    """创建匹配后的输出文件"""
    print("\n=== 创建匹配输出文件 ===")
    
    # 创建输出数据框
    output_df = df_analysis.copy()
    
    # 添加2025年年度总计列
    output_df['2025年年度总计'] = 0.0
    
    # 为匹配的医院添加年度总计
    for idx, row in hospital_summary.iterrows():
        hospital = row['医院名称']
        total = row['2025年年度总计']
        
        # 在分析表中找到对应的医院
        mask = output_df['医院名称'] == hospital
        if mask.any():
            output_df.loc[mask, '2025年年度总计'] = total
        else:
            print(f"警告: 医院 '{hospital}' 在分析表中未找到")
    
    # 添加新增医院的行
    new_rows = []
    for hospital in new_hospitals:
        # 从汇总表中获取新增医院的详细信息
        hospital_data = hospital_summary[hospital_summary['医院名称'] == hospital]
        if not hospital_data.empty:
            new_row = {
                '医院名称': hospital,
                '大分类': '新增',
                '细分类': '新增',
                '1月': 0, '2月': 0, '3月': 0, '4月': 0, '5月': 0, '6月': 0,
                '7月': 0, '8月': 0, '9月': 0, '10月': 0, '11月': 0, '12月': 0,
                '合计': hospital_data.iloc[0]['2025年年度总计'],
                '2025年年度总计': hospital_data.iloc[0]['2025年年度总计']
            }
            new_rows.append(new_row)
    
    if new_rows:
        new_df = pd.DataFrame(new_rows)
        output_df = pd.concat([output_df, new_df], ignore_index=True)
        print(f"添加了{len(new_rows)}个新增医院")
    
    # 保存到新的Excel文件
    output_file = "福建基立福流向分析_匹配结果.xlsx"
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        output_df.to_excel(writer, sheet_name='流向分析_匹配结果', index=False)
        
        # 也保存一个包含原始数据的sheet
        hospital_summary.to_excel(writer, sheet_name='医院年度汇总', index=False)
    
    print(f"输出文件已保存: {output_file}")
    return output_df, output_file

def highlight_new_hospitals(output_file, new_hospitals):
    """为新增医院添加颜色标记"""
    print("\n=== 标记新增医院 ===")
    
    # 使用openpyxl加载文件
    wb = load_workbook(output_file)
    ws = wb['流向分析_匹配结果']
    
    # 定义黄色填充
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    
    # 找到医院名称列
    hospital_col = None
    for col in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=col).value == '医院名称':
            hospital_col = col
            break
    
    if hospital_col:
        # 遍历所有行，标记新增医院
        for row in range(2, ws.max_row + 1):  # 从第2行开始（跳过标题）
            hospital_name = ws.cell(row=row, column=hospital_col).value
            if hospital_name in new_hospitals:
                # 为整行添加黄色背景
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = yellow_fill
        
        wb.save(output_file)
        print(f"已为{len(new_hospitals)}个新增医院添加黄色标记")
    else:
        print("未找到医院名称列")

def main():
    print("开始详细数据匹配...")
    
    try:
        # 1. 提取12个月流向汇总表数据
        df_monthly, df_yearly, df_total = extract_12month_summary()
        
        # 2. 提取流向分析表数据
        df_analysis, df_protein, sheet_names = extract_analysis_data()
        
        # 3. 计算12个月数据总计
        hospital_summary, df_monthly_with_total = calculate_monthly_totals(df_monthly)
        
        # 4. 匹配医院名称
        matched, new_hospitals, missing = match_hospitals(hospital_summary, df_analysis)
        
        # 5. 创建匹配输出文件
        output_df, output_file = create_matched_output(hospital_summary, df_analysis, new_hospitals)
        
        # 6. 标记新增医院
        highlight_new_hospitals(output_file, new_hospitals)
        
        print("\n=== 数据匹配完成 ===")
        print(f"输出文件: {output_file}")
        print(f"匹配医院数: {len(matched)}")
        print(f"新增医院数: {len(new_hospitals)}")
        print(f"分析表独有医院数: {len(missing)}")
        
    except Exception as e:
        print(f"处理过程中出现错误: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()