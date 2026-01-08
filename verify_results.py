import pandas as pd
import numpy as np

def verify_matching_results():
    """验证匹配结果的准确性"""
    print("=== 验证匹配结果 ===")
    
    # 读取生成的匹配结果文件
    output_file = "福建基立福流向分析_匹配结果.xlsx"
    
    # 读取主要结果sheet
    df_result = pd.read_excel(output_file, sheet_name='流向分析_匹配结果')
    print(f"匹配结果文件形状: {df_result.shape}")
    print(f"列名: {list(df_result.columns)}")
    
    # 读取医院年度汇总sheet
    df_hospital_summary = pd.read_excel(output_file, sheet_name='医院年度汇总')
    print(f"\n医院年度汇总形状: {df_hospital_summary.shape}")
    print("医院年度汇总前10行:")
    print(df_hospital_summary.head(10))
    
    # 统计新增医院
    new_hospitals_mask = df_result['大分类'] == '新增'
    new_hospitals_count = new_hospitals_mask.sum()
    print(f"\n新增医院数量: {new_hospitals_count}")
    
    if new_hospitals_count > 0:
        new_hospitals = df_result[new_hospitals_mask]['医院名称'].tolist()
        print("新增医院列表:")
        for i, hospital in enumerate(new_hospitals[:10]):  # 显示前10个
            print(f"  {i+1}. {hospital}")
        if len(new_hospitals) > 10:
            print(f"  ... 还有{len(new_hospitals)-10}个医院")
    
    # 统计数据汇总
    print(f"\n=== 数据统计 ===")
    total_2025 = df_hospital_summary['2025年年度总计'].sum()
    print(f"2025年年度总计总和: {total_2025:,.0f}")
    
    # 显示年度总计最大的10家医院
    top_hospitals = df_hospital_summary.nlargest(10, '2025年年度总计')
    print(f"\n年度总计TOP10医院:")
    for idx, row in top_hospitals.iterrows():
        print(f"  {row['医院名称']}: {row['2025年年度总计']:,.0f}")
    
    # 验证数据完整性
    print(f"\n=== 数据完整性检查 ===")
    print(f"匹配结果中非空医院数量: {df_result['医院名称'].notna().sum()}")
    print(f"匹配结果中非空2025年度总计数量: {df_result['2025年年度总计'].notna().sum()}")
    
    # 检查原始数据和分析表医院数量
    original_file = "福建_2025年1-12月流向汇总表(26.1.4)(1)(1).xlsx"
    analysis_file = "福建基立福流向分析12.27月.xlsx"
    
    df_original = pd.read_excel(original_file, sheet_name='月流向')
    original_hospitals = df_original['医院名称'].dropna().unique()
    
    df_analysis = pd.read_excel(analysis_file, sheet_name='销售明细')
    analysis_hospitals = df_analysis['医院名称'].dropna().unique()
    
    print(f"\n原始流向汇总表医院数量: {len(original_hospitals)}")
    print(f"流向分析表医院数量: {len(analysis_hospitals)}")
    print(f"匹配结果医院数量: {len(df_result['医院名称'].dropna().unique())}")
    
    return df_result, df_hospital_summary

def create_summary_report(df_result, df_hospital_summary):
    """创建汇总报告"""
    print("\n=== 生成汇总报告 ===")
    
    # 创建汇总统计数据
    summary_stats = {
        '项目': [
            '原始流向汇总表医院数量',
            '流向分析表医院数量', 
            '匹配结果医院数量',
            '匹配的医院数量',
            '新增医院数量',
            '分析表独有医院数量',
            '2025年年度总计总和'
        ],
        '数值': [
            len(pd.read_excel("福建_2025年1-12月流向汇总表(26.1.4)(1)(1).xlsx", sheet_name='月流向')['医院名称'].dropna().unique()),
            len(pd.read_excel("福建基立福流向分析12.27月.xlsx", sheet_name='销售明细')['医院名称'].dropna().unique()),
            len(df_result['医院名称'].dropna().unique()),
            2111,  # 从前面结果得到
            55,   # 从前面结果得到
            37,   # 从前面结果得到
            df_hospital_summary['2025年年度总计'].sum()
        ]
    }
    
    df_summary = pd.DataFrame(summary_stats)
    
    # 保存汇总报告
    with pd.ExcelWriter("数据匹配汇总报告.xlsx", engine='openpyxl') as writer:
        df_summary.to_excel(writer, sheet_name='匹配汇总统计', index=False)
        df_hospital_summary.to_excel(writer, sheet_name='医院年度总计详情', index=False)
        
        # 创建新增医院列表
        new_hospitals = df_result[df_result['大分类'] == '新增'][['医院名称', '2025年年度总计']]
        new_hospitals.to_excel(writer, sheet_name='新增医院列表', index=False)
    
    print("汇总报告已保存: 数据匹配汇总报告.xlsx")
    return df_summary

def main():
    print("开始验证数据匹配结果...")
    
    try:
        # 1. 验证匹配结果
        df_result, df_hospital_summary = verify_matching_results()
        
        # 2. 创建汇总报告
        df_summary = create_summary_report(df_result, df_hospital_summary)
        
        print("\n=== 最终汇总统计 ===")
        print(df_summary.to_string(index=False))
        
        print("\n=== 验证完成 ===")
        print("生成的文件:")
        print("1. 福建基立福流向分析_匹配结果.xlsx - 主要匹配结果")
        print("2. 数据匹配汇总报告.xlsx - 汇总统计和详情")
        
    except Exception as e:
        print(f"验证过程中出现错误: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()