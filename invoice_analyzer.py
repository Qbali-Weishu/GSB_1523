#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
发票台账分析工具
主程序入口
"""

import argparse
import sys
import os
from datetime import datetime
from typing import Optional

# 添加src目录到路径
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'src'))

from data_reader import InvoiceDataReader
from data_analyzer import InvoiceDataAnalyzer
from report_generator import ReportGenerator


def parse_date(date_str: str) -> Optional[datetime]:
    """
    解析日期字符串
    
    Args:
        date_str: 日期字符串，支持 YYYY-MM-DD 或 YYYY/MM/DD 格式
    
    Returns:
        datetime对象或None
    """
    if not date_str:
        return None
    
    formats = [
        '%Y-%m-%d',
        '%Y/%m/%d',
        '%Y%m%d',
        '%Y-%m',
        '%Y/%m',
    ]
    
    for fmt in formats:
        try:
            dt = datetime.strptime(date_str.strip(), fmt)
            return dt
        except ValueError:
            continue
    
    raise ValueError(f"无法解析日期格式: {date_str}，支持的格式: YYYY-MM-DD, YYYY/MM/DD, YYYYMM")


def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description='发票台账分析工具 - 读取发票台账Excel文件，生成月度统计报表',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
使用示例:
  python invoice_analyzer.py -d ./data
  python invoice_analyzer.py -d ./data -o ./output/report.xlsx
  python invoice_analyzer.py -d ./data -s 2026-01-01 -e 2026-03-31
  python invoice_analyzer.py -d ./data --start-date 2026-01 --end-date 2026-03
        '''
    )
    
    parser.add_argument(
        '-d', '--data-dir',
        required=True,
        help='发票台账Excel文件所在目录（必需）'
    )
    
    parser.add_argument(
        '-o', '--output',
        default=None,
        help='输出报表文件路径（可选，默认: ./output/发票统计报表_YYYYMMDD_HHMMSS.xlsx）'
    )
    
    parser.add_argument(
        '-s', '--start-date',
        default=None,
        help='统计开始日期（可选，格式: YYYY-MM-DD 或 YYYY-MM）'
    )
    
    parser.add_argument(
        '-e', '--end-date',
        default=None,
        help='统计结束日期（可选，格式: YYYY-MM-DD 或 YYYY-MM）'
    )
    
    parser.add_argument(
        '--include-raw-data',
        action='store_true',
        help='是否在报表中包含原始数据（可选）'
    )
    
    args = parser.parse_args()
    
    # 解析日期
    try:
        start_date = parse_date(args.start_date) if args.start_date else None
        end_date = parse_date(args.end_date) if args.end_date else None
    except ValueError as e:
        print(f"错误: {e}")
        sys.exit(1)
    
    # 生成默认输出路径
    if args.output is None:
        base_dir = os.path.dirname(os.path.abspath(__file__))
        output_dir = os.path.join(base_dir, 'output')
        os.makedirs(output_dir, exist_ok=True)
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        args.output = os.path.join(output_dir, f'发票统计报表_{timestamp}.xlsx')
    
    # 打印配置信息
    print('='*60)
    print('发票台账分析工具')
    print('='*60)
    print(f'数据目录: {args.data_dir}')
    print(f'输出文件: {args.output}')
    if start_date:
        print(f'开始日期: {start_date.strftime("%Y-%m-%d")}')
    if end_date:
        print(f'结束日期: {end_date.strftime("%Y-%m-%d")}')
    print(f'包含原始数据: {args.include_raw_data}')
    print('='*60)
    print()
    
    try:
        # 1. 读取数据
        print('【步骤 1/4】正在读取发票数据...')
        reader = InvoiceDataReader(args.data_dir)
        df = reader.read_all_files(start_date=start_date, end_date=end_date)
        
        if df.empty:
            print("错误: 没有有效数据")
            sys.exit(1)
        
        print(f"  ✓ 成功读取 {len(df)} 条记录")
        print()
        
        # 2. 数据分析
        print('【步骤 2/4】正在进行数据分析...')
        analyzer = InvoiceDataAnalyzer(df)
        
        # 获取所有分析结果
        analysis_results = analyzer.get_all_analysis_results()
        
        # 如果需要包含原始数据
        if args.include_raw_data:
            analysis_results['raw_data'] = df
        
        # 打印分析摘要
        total_summary = analysis_results['total_summary']
        print(f"  ✓ 总记录数: {total_summary['总记录数']:,}")
        print(f"  ✓ 总不含税金额: {total_summary['总不含税金额']:,.2f} 元")
        print(f"  ✓ 总税额: {total_summary['总税额']:,.2f} 元")
        print(f"  ✓ 购买方数量: {total_summary['购买方数量']} 个")
        print()
        
        # 3. 生成报表
        print('【步骤 3/4】正在生成Excel报表...')
        generator = ReportGenerator(args.output)
        generator.generate_report(analysis_results)
        print(f"  ✓ 报表已生成: {args.output}")
        print()
        
        # 4. 完成
        print('【步骤 4/4】分析完成！')
        print('='*60)
        print('报表内容:')
        print('  - 报表概览: 总体统计和导航')
        print('  - 月度汇总: 按月统计（含柱状图+折线图）')
        print('  - 购买方TOP10: 金额排名（含柱状图）')
        print('  - 发票类型: 金额占比（含饼图）')
        if args.include_raw_data:
            print('  - 原始数据: 所有发票明细')
        print('='*60)
        
        return 0
        
    except Exception as e:
        print(f"\n错误: {e}")
        import traceback
        traceback.print_exc()
        return 1


if __name__ == '__main__':
    sys.exit(main())
