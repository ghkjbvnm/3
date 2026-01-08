import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import warnings
warnings.filterwarnings('ignore')

def fix_data_matching():
    """修复数据匹配问题"""
    print("=== 修复数据匹配问题 ===")
    
    # 读取流向汇总表的月流向数据
    summary_file = "福建_2025年1-12月流向汇总表(26.1.4)(1)(1).xlsx"
    df_monthly = pd.read_excel(summary_file, sheet_name='月流向')
    
    print(f"月流向数据形状: {df_monthly.shape}")
    print("月流向数据列名:")
    print(df_monthly.columns.tolist())
    
    # 识别月份列
    month_columns = []
    for col in df_monthly.columns:
        if any(f"_{month}_" in str(col) for month in range(1,13)) or col == '合计':
            month_columns.append(col)
    
    print(f"\n识别到的月份列({len(month_columns)}个):")
    for i, col in enumerate(month_columns[:10]):  # 显示前10个
        print(f"  {i+1}. {col}")
    if len(month_columns) > 10:
        print(f"  ... 还有{len(month_columns)-10}个列")
    
    # 计算每行的年度总计
    # 先确保数值列能正确计算
    numeric_cols = []
    for col in month_columns:
        df_monthly[col] = pd.to_numeric(df_monthly[col], errors='coerce')
        if df_monthly[col].notna().sum() > 0:  # 至少有一些非空数值
            numeric_cols.append(col)
    
    print(f"\n可用于计算的数值列({len(numeric_cols)}个):")
    for i, col in enumerate(numeric_cols[:10]):
        print(f"  {i+1}. {col}")
    if len(numeric_cols) > 10:
        print(f"  ... 还有{len(numeric_cols)-10}个列")
    
    # 计算年度总计
    df_monthly['年度总计'] = df_monthly[numeric_cols].sum(axis=1)
    
    # 按医院分组汇总年度总计
    hospital_summary = df_monthly.groupby('医院名称')['年度总计'].sum().reset_index()
    hospital_summary.columns = ['医院名称', '2025年年度总计']
    
    # 按年度总计排序
    hospital_summary = hospital_summary.sort_values('2025年年度总计', ascending=False)
    
    print(f"\n医院年度总计统计:")
    print(f"  医院总数: {len(hospital_summary)}")
    print(f"  非零医院数: {(hospital_summary['2025年年度总计'] > 0).sum()}")
    print(f"  年度总计总和: {hospital_summary['2025年年度总计'].sum():,.0f}")
    
    print(f"\n年度总计TOP15医院:")
    for idx, row in hospital_summary.head(15).iterrows():
        if row['2025年年度总计'] > 0:
            print(f"  {row['医院名称']}: {row['2025年年度总计']:,.0f}")
    
    # 读取流向分析表
    analysis_file = "福建基立福流向分析12.27月.xlsx"
    df_analysis = pd.read_excel(analysis_file, sheet_name='销售明细')
    
    print(f"\n流向分析表数据形状: {df_analysis.shape}")
    print(f"流向分析表医院数量: {df_analysis['医院名称'].dropna().nunique()}")
    
    # 创建修复后的匹配结果
    output_df = df_analysis.copy()
    output_df['2025年年度总计'] = 0.0
    
    # 为匹配的医院添加年度总计
    matched_count = 0
    for idx, row in hospital_summary.iterrows():
        hospital = row['医院名称']
        total = row['2025年年度总计']
        
        # 在分析表中找到对应的医院
        mask = output_df['医院名称'] == hospital
        if mask.any():
            output_df.loc[mask, '2025年年度总计'] = total
            matched_count += 1
    
    print(f"\n成功匹配的医院数量: {matched_count}")
    
    # 识别新增医院（在汇总表中有但分析表中没有）
    summary_hospitals = set(hospital_summary['医院名称'])
    analysis_hospitals = set(df_analysis['医院名称'].dropna())
    
    new_hospitals = summary_hospitals - analysis_hospitals
    missing_hospitals = analysis_hospitals - summary_hospitals
    
    print(f"新增医院数量: {len(new_hospitals)}")
    print(f"分析表独有医院数量: {len(missing_hospitals)}")
    
    # 添加新增医院的行
    new_rows = []
    for hospital in new_hospitals:
        hospital_data = hospital_summary[hospital_summary['医院名称'] == hospital]
        if not hospital_data.empty and hospital_data.iloc[0]['2025年年度总计'] > 0:
            # 尝试从汇总表获取更多信息
            original_data = df_monthly[df_monthly['医院名称'] == hospital].iloc[0]
            
            new_row = {
                '省份': original_data.get('省份', '福建'),
                '地级市': '未知',
                '大分类': '新增',
                '细分类': '新增',
                '医院名称': hospital,
                '配送商业名称': original_data.get('配送商', '未知'),
                '2024年': 0,
                '2025年': 0,
                '2025年年度总计': hospital_data.iloc[0]['2025年年度总计'],
                '1月': 0, '2月': 0, '3月': 0, '4月': 0, '5月': 0, '6月': 0,
                '7月': 0, '8月': 0, '9月': 0, '10月': 0, '11月': 0, '12月': 0,
                '合计': hospital_data.iloc[0]['2025年年度总计']
            }
            new_rows.append(new_row)
    
    # 添加缺失的列（确保与output_df结构一致）
    for col in output_df.columns:
        if col not in new_rows[0] if new_rows else []:
            for row in new_rows:
                row[col] = 0
    
    if new_rows:
        new_df = pd.DataFrame(new_rows)
        # 确保列顺序一致
        new_df = new_df.reindex(columns=output_df.columns, fill_value=0)
        output_df = pd.concat([output_df, new_df], ignore_index=True)
        print(f"添加了{len(new_rows)}个新增医院（非零数据）")
    
    # 保存修复后的文件
    output_file = "福建基立福流向分析_匹配结果_修复版.xlsx"
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        output_df.to_excel(writer, sheet_name='流向分析_匹配结果', index=False)
        hospital_summary.to_excel(writer, sheet_name='医院年度汇总', index=False)
        
        # 创建数据统计sheet
        stats_data = {
            '统计项目': [
                '原始流向汇总表医院数量',
                '流向分析表医院数量', 
                '匹配结果医院数量',
                '成功匹配的医院数量',
                '新增医院数量',
                '分析表独有医院数量',
                '2025年年度总计总和',
                '非零数据医院数量'
            ],
            '数值': [
                len(summary_hospitals),
                len(analysis_hospitals),
                len(output_df['医院名称'].dropna().unique()),
                matched_count,
                len(new_hospitals),
                len(missing_hospitals),
                hospital_summary['2025年年度总计'].sum(),
                (hospital_summary['2025年年度总计'] > 0).sum()
            ]
        }
        df_stats = pd.DataFrame(stats_data)
        df_stats.to_excel(writer, sheet_name='数据统计', index=False)
    
    # 为新增医院添加颜色标记
    wb = load_workbook(output_file)
    ws = wb['流向分析_匹配结果']
    
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    
    # 找到医院名称列
    hospital_col = None
    for col in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=col).value == '医院名称':
            hospital_col = col
            break
    
    if hospital_col:
        for row in range(2, ws.max_row + 1):
            hospital_name = ws.cell(row=row, column=hospital_col).value
            if hospital_name in new_hospitals:
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = yellow_fill
        
        wb.save(output_file)
        print(f"已为新增医院添加黄色标记")
    
    print(f"\n修复后的输出文件: {output_file}")
    
    return output_df, hospital_summary, output_file

def main():
    print("开始修复数据匹配...")
    
    try:
        output_df, hospital_summary, output_file = fix_data_matching()
        
        print("\n=== 修复完成 ===")
        print(f"输出文件: {output_file}")
        print(f"医院年度总计总和: {hospital_summary['2025年年度总计'].sum():,.0f}")
        print(f"非零数据医院数量: {(hospital_summary['2025年年度总计'] > 0).sum()}")
        
        print("\n=== 年度总计TOP10医院 ===")
        top_hospitals = hospital_summary.nlargest(10, '2025年年度总计')
        for idx, row in top_hospitals.iterrows():
            if row['2025年年度总计'] > 0:
                print(f"  {row['医院名称']}: {row['2025年年度总计']:,.0f}")
        
    except Exception as e:
        print(f"修复过程中出现错误: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()