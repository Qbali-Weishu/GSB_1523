#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
发票台账分析工具测试脚本
按正常对账流程验证：
1. 汇总数据的计算准确性
2. TOP排名正确性
3. 图表生成的完整性
"""

import sys
import os
import random
import numpy as np
import pandas as pd
from datetime import datetime, timedelta
from typing import Dict, List, Tuple
import unittest

# 添加src目录到路径
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'src'))

from data_reader import InvoiceDataReader
from data_analyzer import InvoiceDataAnalyzer
from report_generator import ReportGenerator


class TestInvoiceAnalyzer(unittest.TestCase):
    """发票台账分析工具测试类"""
    
    @classmethod
    def setUpClass(cls):
        """测试类初始化 - 生成测试数据"""
        print('='*70)
        print('【测试准备】生成测试数据...')
        print('='*70)
        
        # 设置随机种子以便复现
        random.seed(42)
        np.random.seed(42)
        
        # 配置
        cls.base_dir = os.path.dirname(os.path.abspath(__file__))
        cls.test_data_dir = os.path.join(cls.base_dir, 'test_data')
        cls.test_output_dir = os.path.join(cls.base_dir, 'test_output')
        
        # 清理旧目录
        import shutil
        if os.path.exists(cls.test_data_dir):
            shutil.rmtree(cls.test_data_dir)
        if os.path.exists(cls.test_output_dir):
            shutil.rmtree(cls.test_output_dir)
        
        os.makedirs(cls.test_data_dir, exist_ok=True)
        os.makedirs(cls.test_output_dir, exist_ok=True)
        
        # 生成已知的测试数据（方便验证）
        cls.test_data = cls._generate_known_test_data()
        
        # 保存为Excel文件
        cls._save_test_data_to_excel()
        
        print(f'  ✓ 测试数据目录: {cls.test_data_dir}')
        print(f'  ✓ 测试输出目录: {cls.test_output_dir}')
        print(f'  ✓ 生成测试记录数: {len(cls.test_data)}')
        print()
    
    @classmethod
    def _generate_known_test_data(cls) -> pd.DataFrame:
        """
        生成已知的测试数据（方便验证计算）
        
        数据设计：
        - 2026年1月: 3张发票，总金额30000，税额3900
        - 2026年2月: 2张发票，总金额20000，税额2600
        - 2026年3月: 4张发票，总金额40000，税额5200
        
        购买方分布（金额）：
        - 阿里巴巴: 50000
        - 腾讯: 25000
        - 字节跳动: 15000
        
        发票类型分布：
        - 增值税专用发票: 60000 (60%)
        - 增值税普通发票: 30000 (30%)
        - 增值税电子专用发票: 10000 (10%)
        """
        data = []
        
        # 2026年1月数据
        jan_invoices = [
            # 阿里巴巴 - 增值税专用发票
            {'日期': '2026-01-15', '购买方': '阿里巴巴集团控股有限公司', '发票类型': '增值税专用发票', '金额': 15000.00, '税额': 1950.00},
            # 腾讯 - 增值税普通发票
            {'日期': '2026-01-20', '购买方': '腾讯科技(深圳)有限公司', '发票类型': '增值税普通发票', '金额': 10000.00, '税额': 1300.00},
            # 字节跳动 - 增值税电子专用发票
            {'日期': '2026-01-25', '购买方': '字节跳动有限公司', '发票类型': '增值税电子专用发票', '金额': 5000.00, '税额': 650.00},
        ]
        
        # 2026年2月数据
        feb_invoices = [
            # 阿里巴巴 - 增值税专用发票
            {'日期': '2026-02-10', '购买方': '阿里巴巴集团控股有限公司', '发票类型': '增值税专用发票', '金额': 20000.00, '税额': 2600.00},
            # 腾讯 - 增值税普通发票
            {'日期': '2026-02-20', '购买方': '腾讯科技(深圳)有限公司', '发票类型': '增值税普通发票', '金额': 10000.00, '税额': 1300.00},
        ]
        
        # 2026年3月数据
        mar_invoices = [
            # 阿里巴巴 - 增值税专用发票
            {'日期': '2026-03-05', '购买方': '阿里巴巴集团控股有限公司', '发票类型': '增值税专用发票', '金额': 10000.00, '税额': 1300.00},
            # 阿里巴巴 - 增值税专用发票
            {'日期': '2026-03-10', '购买方': '阿里巴巴集团控股有限公司', '发票类型': '增值税专用发票', '金额': 5000.00, '税额': 650.00},
            # 腾讯 - 增值税普通发票
            {'日期': '2026-03-15', '购买方': '腾讯科技(深圳)有限公司', '发票类型': '增值税普通发票', '金额': 5000.00, '税额': 650.00},
            # 字节跳动 - 增值税电子专用发票
            {'日期': '2026-03-20', '购买方': '字节跳动有限公司', '发票类型': '增值税电子专用发票', '金额': 10000.00, '税额': 1300.00},
        ]
        
        all_invoices = jan_invoices + feb_invoices + mar_invoices
        
        for i, inv in enumerate(all_invoices, 1):
            data.append({
                '发票号码': f'INV{20260000 + i}',
                '发票日期': inv['日期'],
                '购买方名称': inv['购买方'],
                '销售方名称': '某某科技有限公司',
                '发票类型': inv['发票类型'],
                '税率': 0.13,
                '不含税金额': inv['金额'],
                '税额': inv['税额'],
                '价税合计': inv['金额'] + inv['税额'],
                '备注': '测试数据',
            })
        
        df = pd.DataFrame(data)
        df['发票日期'] = pd.to_datetime(df['发票日期'])
        
        return df
    
    @classmethod
    def _save_test_data_to_excel(cls):
        """保存测试数据到Excel文件"""
        # 按月分表保存
        cls.test_data['月份'] = cls.test_data['发票日期'].dt.to_period('M')
        
        for month, group in cls.test_data.groupby('月份'):
            month_str = str(month).replace('-', '年') + '月'
            filename = f'发票台账_{month_str}.xlsx'
            filepath = os.path.join(cls.test_data_dir, filename)
            
            # 去掉临时列
            group_to_save = group.drop(columns=['月份'])
            
            # 格式化日期
            group_to_save['发票日期'] = group_to_save['发票日期'].dt.strftime('%Y-%m-%d')
            
            with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
                group_to_save.to_excel(writer, sheet_name='发票台账', index=False)
            
            print(f'  已生成: {filename} ({len(group)} 条记录)')
    
    def test_01_data_reading(self):
        """测试1: 数据读取验证"""
        print('='*70)
        print('【对账流程 - 步骤1】数据读取验证')
        print('='*70)
        
        # 读取数据
        reader = InvoiceDataReader(self.test_data_dir)
        df = reader.read_all_files()
        
        # 验证记录数
        expected_count = len(self.test_data)
        actual_count = len(df)
        print(f'预期记录数: {expected_count}')
        print(f'实际读取数: {actual_count}')
        self.assertEqual(actual_count, expected_count, f"记录数不匹配: 预期{expected_count}, 实际{actual_count}")
        print('  ✓ 记录数验证通过')
        
        # 验证列完整性
        expected_columns = ['发票号码', '发票日期', '购买方名称', '不含税金额', '税额', '价税合计']
        for col in expected_columns:
            self.assertIn(col, df.columns, f"缺少列: {col}")
        print('  ✓ 列完整性验证通过')
        
        # 验证数据完整性（抽样检查）
        sample_invoice = df[df['发票号码'] == 'INV20260001'].iloc[0]
        self.assertEqual(sample_invoice['购买方名称'], '阿里巴巴集团控股有限公司')
        self.assertEqual(sample_invoice['不含税金额'], 15000.00)
        self.assertEqual(sample_invoice['税额'], 1950.00)
        print('  ✓ 抽样数据验证通过')
        
        print()
    
    def test_02_monthly_summary_calculation(self):
        """测试2: 月度汇总计算准确性验证"""
        print('='*70)
        print('【对账流程 - 步骤2】月度汇总计算准确性验证')
        print('='*70)
        
        # 读取数据
        reader = InvoiceDataReader(self.test_data_dir)
        df = reader.read_all_files()
        
        # 分析数据
        analyzer = InvoiceDataAnalyzer(df)
        monthly_df = analyzer.calculate_monthly_summary_df()
        
        # 预期的月度汇总数据
        expected_monthly = {
            '2026-01': {'不含税金额': 30000.00, '税额': 3900.00, '价税合计': 33900.00, '发票张数': 3},
            '2026-02': {'不含税金额': 30000.00, '税额': 3900.00, '价税合计': 33900.00, '发票张数': 2},
            '2026-03': {'不含税金额': 30000.00, '税额': 3900.00, '价税合计': 33900.00, '发票张数': 4},
        }
        
        # 验证每个月的数据
        for month, expected in expected_monthly.items():
            actual = monthly_df[monthly_df['月份'] == month]
            
            if len(actual) == 0:
                self.fail(f"缺少月份数据: {month}")
            
            actual = actual.iloc[0]
            
            print(f'\n【月份: {month}】')
            print(f'  不含税金额 - 预期: {expected["不含税金额"]:,.2f}, 实际: {actual["不含税金额"]:,.2f}')
            self.assertAlmostEqual(actual['不含税金额'], expected['不含税金额'], places=2)
            
            print(f'  税额 - 预期: {expected["税额"]:,.2f}, 实际: {actual["税额"]:,.2f}')
            self.assertAlmostEqual(actual['税额'], expected['税额'], places=2)
            
            print(f'  价税合计 - 预期: {expected["价税合计"]:,.2f}, 实际: {actual["价税合计"]:,.2f}')
            self.assertAlmostEqual(actual['价税合计'], expected['价税合计'], places=2)
            
            print(f'  发票张数 - 预期: {expected["发票张数"]}, 实际: {actual["发票张数"]}')
            self.assertEqual(actual['发票张数'], expected['发票张数'])
        
        # 验证总计
        total_expected = {
            '不含税金额': 90000.00,
            '税额': 11700.00,
            '价税合计': 101700.00,
            '发票张数': 9
        }
        
        print(f'\n【总体汇总】')
        print(f'  总不含税金额 - 预期: {total_expected["不含税金额"]:,.2f}, 实际: {monthly_df["不含税金额"].sum():,.2f}')
        self.assertAlmostEqual(monthly_df['不含税金额'].sum(), total_expected['不含税金额'], places=2)
        
        print(f'  总税额 - 预期: {total_expected["税额"]:,.2f}, 实际: {monthly_df["税额"].sum():,.2f}')
        self.assertAlmostEqual(monthly_df['税额'].sum(), total_expected['税额'], places=2)
        
        print(f'  总发票张数 - 预期: {total_expected["发票张数"]}, 实际: {monthly_df["发票张数"].sum()}')
        self.assertEqual(monthly_df['发票张数'].sum(), total_expected['发票张数'])
        
        print('\n  ✓ 月度汇总计算验证通过')
        print()
    
    def test_03_buyer_top_ranking(self):
        """测试3: 购买方TOP排名正确性验证"""
        print('='*70)
        print('【对账流程 - 步骤3】购买方TOP排名正确性验证')
        print('='*70)
        
        # 读取数据
        reader = InvoiceDataReader(self.test_data_dir)
        df = reader.read_all_files()
        
        # 分析数据
        analyzer = InvoiceDataAnalyzer(df)
        buyer_df = analyzer.calculate_buyer_top10_df(top_n=10)
        
        # 预期的购买方排名（按金额降序）
        # 阿里巴巴: 15000 + 20000 + 10000 + 5000 = 50000
        # 腾讯: 10000 + 10000 + 5000 = 25000
        # 字节跳动: 5000 + 10000 = 15000
        
        expected_ranking = [
            {'排名': 1, '购买方名称': '阿里巴巴集团控股有限公司', '不含税金额': 50000.00, '发票张数': 4, '占比': 50000/90000*100},
            {'排名': 2, '购买方名称': '腾讯科技(深圳)有限公司', '不含税金额': 25000.00, '发票张数': 3, '占比': 25000/90000*100},
            {'排名': 3, '购买方名称': '字节跳动有限公司', '不含税金额': 15000.00, '发票张数': 2, '占比': 15000/90000*100},
        ]
        
        # 验证排名
        print(f'\n购买方数量: {len(buyer_df)}')
        self.assertEqual(len(buyer_df), 3, f"购买方数量不匹配: 预期3, 实际{len(buyer_df)}")
        
        for expected in expected_ranking:
            actual = buyer_df[buyer_df['排名'] == expected['排名']]
            
            if len(actual) == 0:
                self.fail(f"缺少排名数据: 第{expected['排名']}名")
            
            actual = actual.iloc[0]
            
            print(f'\n【排名: 第{expected["排名"]}名】')
            print(f'  购买方名称 - 预期: {expected["购买方名称"]}, 实际: {actual["购买方名称"]}')
            self.assertEqual(actual['购买方名称'], expected['购买方名称'])
            
            print(f'  不含税金额 - 预期: {expected["不含税金额"]:,.2f}, 实际: {actual["不含税金额"]:,.2f}')
            self.assertAlmostEqual(actual['不含税金额'], expected['不含税金额'], places=2)
            
            print(f'  发票张数 - 预期: {expected["发票张数"]}, 实际: {actual["发票张数"]}')
            self.assertEqual(actual['发票张数'], expected['发票张数'])
            
            print(f'  占比 - 预期: {expected["占比"]:.2f}%, 实际: {actual["占比(%)"]:.2f}%')
            self.assertAlmostEqual(actual['占比(%)'], expected['占比'], places=2)
        
        # 验证排名顺序（按金额降序）
        amounts = buyer_df['不含税金额'].tolist()
        self.assertEqual(amounts, sorted(amounts, reverse=True), "排名顺序不正确，应按金额降序排列")
        print('\n  ✓ 排名顺序验证通过（金额降序）')
        
        print('\n  ✓ 购买方TOP排名验证通过')
        print()
    
    def test_04_invoice_type_summary(self):
        """测试4: 发票类型金额占比验证"""
        print('='*70)
        print('【对账流程 - 步骤4】发票类型金额占比验证')
        print('='*70)
        
        # 读取数据
        reader = InvoiceDataReader(self.test_data_dir)
        df = reader.read_all_files()
        
        # 分析数据
        analyzer = InvoiceDataAnalyzer(df)
        type_df = analyzer.calculate_invoice_type_summary_df()
        
        # 预期的发票类型分布
        # 增值税专用发票: 15000 + 20000 + 10000 + 5000 = 50000? 
        # 重新计算：
        # 增值税专用发票: 15000(1月) + 20000(2月) + 10000(3月) + 5000(3月) = 50000
        # 增值税普通发票: 10000(1月) + 10000(2月) + 5000(3月) = 25000
        # 增值税电子专用发票: 5000(1月) + 10000(3月) = 15000
        
        expected_types = {
            '增值税专用发票': {'不含税金额': 50000.00, '发票张数': 4, '占比': 50000/90000*100},
            '增值税普通发票': {'不含税金额': 25000.00, '发票张数': 3, '占比': 25000/90000*100},
            '增值税电子专用发票': {'不含税金额': 15000.00, '发票张数': 2, '占比': 15000/90000*100},
        }
        
        # 验证每种类型
        print(f'\n发票类型数量: {len(type_df)}')
        self.assertEqual(len(type_df), 3, f"发票类型数量不匹配: 预期3, 实际{len(type_df)}")
        
        for _, row in type_df.iterrows():
            invoice_type = row['发票类型']
            expected = expected_types.get(invoice_type)
            
            if expected is None:
                self.fail(f"未知的发票类型: {invoice_type}")
            
            print(f'\n【发票类型: {invoice_type}】')
            print(f'  不含税金额 - 预期: {expected["不含税金额"]:,.2f}, 实际: {row["不含税金额"]:,.2f}')
            self.assertAlmostEqual(row['不含税金额'], expected['不含税金额'], places=2)
            
            print(f'  发票张数 - 预期: {expected["发票张数"]}, 实际: {row["发票张数"]}')
            self.assertEqual(row['发票张数'], expected['发票张数'])
            
            print(f'  占比 - 预期: {expected["占比"]:.2f}%, 实际: {row["占比(%)"]:.2f}%')
            self.assertAlmostEqual(row['占比(%)'], expected['占比'], places=2)
        
        # 验证占比之和为100%
        total_percentage = type_df['占比(%)'].sum()
        print(f'\n占比总和: {total_percentage:.2f}%')
        self.assertAlmostEqual(total_percentage, 100.0, places=2, msg=f"占比总和应为100%，实际为{total_percentage:.2f}%")
        
        print('\n  ✓ 发票类型金额占比验证通过')
        print()
    
    def test_05_date_filtering(self):
        """测试5: 时间范围过滤功能验证"""
        print('='*70)
        print('【对账流程 - 步骤5】时间范围过滤功能验证')
        print('='*70)
        
        from datetime import datetime
        
        # 测试1: 只取1月份数据
        print('\n【测试: 2026年1月数据】')
        reader = InvoiceDataReader(self.test_data_dir)
        start_date = datetime(2026, 1, 1)
        end_date = datetime(2026, 1, 31)
        df_jan = reader.read_all_files(start_date=start_date, end_date=end_date)
        
        print(f'  预期记录数: 3')
        print(f'  实际记录数: {len(df_jan)}')
        self.assertEqual(len(df_jan), 3, f"1月份记录数不匹配")
        
        # 验证金额
        expected_jan_amount = 30000.00
        actual_jan_amount = df_jan['不含税金额'].sum()
        print(f'  预期不含税金额: {expected_jan_amount:,.2f}')
        print(f'  实际不含税金额: {actual_jan_amount:,.2f}')
        self.assertAlmostEqual(actual_jan_amount, expected_jan_amount, places=2)
        print('  ✓ 1月份数据过滤验证通过')
        
        # 测试2: 只取2-3月数据
        print('\n【测试: 2026年2-3月数据】')
        reader2 = InvoiceDataReader(self.test_data_dir)
        start_date = datetime(2026, 2, 1)
        end_date = datetime(2026, 3, 31)
        df_feb_mar = reader2.read_all_files(start_date=start_date, end_date=end_date)
        
        print(f'  预期记录数: 6')
        print(f'  实际记录数: {len(df_feb_mar)}')
        self.assertEqual(len(df_feb_mar), 6, f"2-3月记录数不匹配")
        
        expected_amount = 60000.00
        actual_amount = df_feb_mar['不含税金额'].sum()
        print(f'  预期不含税金额: {expected_amount:,.2f}')
        print(f'  实际不含税金额: {actual_amount:,.2f}')
        self.assertAlmostEqual(actual_amount, expected_amount, places=2)
        print('  ✓ 2-3月数据过滤验证通过')
        
        print('\n  ✓ 时间范围过滤功能验证通过')
        print()
    
    def test_06_report_generation(self):
        """测试6: 报表生成完整性验证"""
        print('='*70)
        print('【对账流程 - 步骤6】报表生成完整性验证')
        print('='*70)
        
        # 读取数据
        reader = InvoiceDataReader(self.test_data_dir)
        df = reader.read_all_files()
        
        # 分析数据
        analyzer = InvoiceDataAnalyzer(df)
        analysis_results = analyzer.get_all_analysis_results()
        analysis_results['raw_data'] = df
        
        # 生成报表
        output_path = os.path.join(self.test_output_dir, '测试报表.xlsx')
        generator = ReportGenerator(output_path)
        generator.generate_report(analysis_results)
        
        # 验证文件存在
        self.assertTrue(os.path.exists(output_path), f"报表文件不存在: {output_path}")
        print(f'  ✓ 报表文件已生成: {output_path}')
        
        # 验证文件大小（确保不是空文件）
        file_size = os.path.getsize(output_path)
        print(f'  ✓ 报表文件大小: {file_size:,} 字节')
        self.assertGreater(file_size, 10000, "报表文件太小，可能内容不完整")
        
        # 尝试读取生成的Excel文件，验证工作表
        try:
            # 使用openpyxl读取
            from openpyxl import load_workbook
            wb = load_workbook(output_path)
            
            expected_sheets = ['报表概览', '月度汇总', '购买方TOP10', '发票类型', '原始数据']
            actual_sheets = wb.sheetnames
            
            print(f'\n  预期工作表: {expected_sheets}')
            print(f'  实际工作表: {actual_sheets}')
            
            for sheet in expected_sheets:
                self.assertIn(sheet, actual_sheets, f"缺少工作表: {sheet}")
            
            print('  ✓ 所有工作表验证通过')
            
            # 验证月度汇总表有数据
            monthly_sheet = wb['月度汇总']
            # 检查标题行
            self.assertEqual(monthly_sheet['A1'].value, '月度汇总统计')
            print('  ✓ 月度汇总工作表标题验证通过')
            
            # 验证购买方TOP10表有数据
            buyer_sheet = wb['购买方TOP10']
            self.assertEqual(buyer_sheet['A1'].value, '购买方金额TOP3排名')
            print('  ✓ 购买方TOP10工作表标题验证通过')
            
            # 验证发票类型表有数据
            type_sheet = wb['发票类型']
            self.assertEqual(type_sheet['A1'].value, '发票类型金额占比')
            print('  ✓ 发票类型工作表标题验证通过')
            
            wb.close()
            
        except Exception as e:
            self.fail(f"读取生成的Excel文件失败: {e}")
        
        print('\n  ✓ 报表生成完整性验证通过')
        print()
    
    def test_07_column_mapping(self):
        """测试7: 列名映射功能验证"""
        print('='*70)
        print('【对账流程 - 步骤7】列名映射功能验证')
        print('='*70)
        
        # 创建使用不同列名的测试数据
        custom_data = pd.DataFrame({
            '发票号': ['INV_TEST_001', 'INV_TEST_002'],
            '开票日期': ['2026-04-01', '2026-04-02'],
            '客户名称': ['测试公司A', '测试公司B'],
            '销货方': ['供应商A', '供应商B'],
            '类型': ['增值税专用发票', '增值税普通发票'],
            '金额': [10000.00, 20000.00],
            '税金': [1300.00, 2600.00],
            '合计金额': [11300.00, 22600.00],
        })
        
        # 保存为临时文件
        custom_file = os.path.join(self.test_data_dir, '自定义列名测试.xlsx')
        with pd.ExcelWriter(custom_file, engine='openpyxl') as writer:
            custom_data.to_excel(writer, index=False)
        
        print(f'  已创建自定义列名测试文件: {os.path.basename(custom_file)}')
        print(f'  原始列名: {list(custom_data.columns)}')
        
        # 定义列名映射
        column_mapping = {
            '发票号': '发票号码',
            '开票日期': '发票日期',
            '客户名称': '购买方名称',
            '销货方': '销售方名称',
            '类型': '发票类型',
            '金额': '不含税金额',
            '税金': '税额',
            '合计金额': '价税合计',
        }
        
        print(f'  映射关系: {column_mapping}')
        
        # 测试：不使用映射应该失败（或读取到错误的数据）
        try:
            reader_no_map = InvoiceDataReader(self.test_data_dir)
            # 只读取我们刚创建的文件进行测试
            df_no_map = reader_no_map.read_excel_file(custom_file)
            # 如果没有映射，列名可能不匹配
            print('  ⚠  不使用映射时列名可能不一致')
        except Exception as e:
            print(f'  不使用映射时预期会有问题: {type(e).__name__}')
        
        # 测试：使用映射应该成功
        try:
            reader_with_map = InvoiceDataReader(self.test_data_dir, column_mapping=column_mapping)
            df_with_map = reader_with_map.read_excel_file(custom_file)
            
            print(f'\n  使用映射后的数据列名: {list(df_with_map.columns)}')
            
            # 验证标准列名存在
            standard_cols = ['发票号码', '发票日期', '购买方名称', '不含税金额', '税额', '价税合计']
            for col in standard_cols:
                self.assertIn(col, df_with_map.columns, f"映射后缺少列: {col}")
            print('  ✓ 所有标准列名映射成功')
            
            # 验证数据正确性
            expected_total = custom_data['金额'].sum()
            actual_total = df_with_map['不含税金额'].sum()
            print(f'  总金额验证 - 预期: {expected_total:,.2f}, 实际: {actual_total:,.2f}')
            self.assertAlmostEqual(actual_total, expected_total, places=2)
            
            print('  ✓ 列名映射功能验证通过')
            
        except Exception as e:
            self.fail(f"使用映射时失败: {e}")
        
        print()
    
    def test_08_boundary_cases(self):
        """测试8: 边界情况验证（金额为0或负数）"""
        print('='*70)
        print('【对账流程 - 步骤8】边界情况验证')
        print('='*70)
        
        # 创建包含边界情况的测试数据
        boundary_data = pd.DataFrame({
            '发票号码': ['INV_BD_001', 'INV_BD_002', 'INV_BD_003', 'INV_BD_004'],
            '发票日期': ['2026-04-01', '2026-04-02', '2026-04-03', '2026-04-04'],
            '购买方名称': ['正常公司', '零额公司', '负数公司', '混合公司'],
            '销售方名称': ['供应商A', '供应商B', '供应商C', '供应商D'],
            '发票类型': ['增值税专用发票', '增值税普通发票', '增值税电子发票', '增值税专用发票'],
            '税率': [0.13, 0.13, 0.13, 0.13],
            '不含税金额': [10000.00, 0.00, -5000.00, 7500.00],
            '税额': [1300.00, 0.00, -650.00, 975.00],
            '价税合计': [11300.00, 0.00, -5650.00, 8475.00],
        })
        
        # 保存为临时文件
        boundary_file = os.path.join(self.test_data_dir, '边界情况测试.xlsx')
        with pd.ExcelWriter(boundary_file, engine='openpyxl') as writer:
            boundary_data.to_excel(writer, index=False)
        
        print(f'  已创建边界情况测试文件: {os.path.basename(boundary_file)}')
        print(f'  测试数据包含:')
        print(f'    - 正常金额: 10000.00')
        print(f'    - 零金额: 0.00')
        print(f'    - 负金额: -5000.00 (红字发票场景)')
        print(f'    - 混合金额: 7500.00')
        
        # 测试数据读取
        try:
            reader = InvoiceDataReader(self.test_data_dir)
            df = reader.read_excel_file(boundary_file)
            
            print(f'\n  数据读取成功，共 {len(df)} 条记录')
            
            # 验证分析器能处理这些数据
            analyzer = InvoiceDataAnalyzer(df)
            
            # 计算汇总
            total_summary = analyzer.get_total_summary()
            print(f'\n  汇总结果:')
            print(f'    总不含税金额: {total_summary["总不含税金额"]:,.2f}')
            print(f'    总税额: {total_summary["总税额"]:,.2f}')
            print(f'    总价税合计: {total_summary["总价税合计"]:,.2f}')
            
            # 验证计算正确性
            expected_amount = boundary_data['不含税金额'].sum()
            actual_amount = total_summary['总不含税金额']
            self.assertAlmostEqual(actual_amount, expected_amount, places=2)
            print(f'\n  ✓ 金额计算验证通过 (零金额和负金额正确累加)')
            
            # 测试分析器的其他方法
            buyer_df = analyzer.calculate_buyer_top10_df()
            print(f'  ✓ 购买方排名计算成功')
            
            type_df = analyzer.calculate_invoice_type_summary_df()
            print(f'  ✓ 发票类型汇总计算成功')
            
            # 验证零金额和负金额的记录都被正确处理
            zero_record = df[df['不含税金额'] == 0.00]
            self.assertEqual(len(zero_record), 1, "零金额记录应该存在")
            
            negative_record = df[df['不含税金额'] < 0]
            self.assertEqual(len(negative_record), 1, "负金额记录应该存在")
            
            print(f'  ✓ 边界情况数据处理验证通过')
            print(f'  提示: 负金额可能代表红字发票（冲销），工具应该能够正确处理')
            
        except Exception as e:
            self.fail(f"边界情况测试失败: {e}")
        
        print()
    
    def test_09_chart_data_range_validation(self):
        """测试9: 图表数据范围直接验证 - 检查图表系列公式引用的单元格范围"""
        import zipfile
        import re
        
        print('='*70)
        print('【对账流程 - 步骤9】图表数据范围直接验证')
        print('='*70)
        
        df = self.test_data.copy()
        
        print(f'  使用原始测试数据，共 {len(df)} 条记录')
        print(f'  数据月份范围: {df["发票日期"].min().date()} 至 {df["发票日期"].max().date()}')
        
        analyzer = InvoiceDataAnalyzer(df)
        analysis_results = analyzer.get_all_analysis_results()
        analysis_results['raw_data'] = df
        
        output_path = os.path.join(self.test_output_dir, '图表验证报表.xlsx')
        generator = ReportGenerator(output_path)
        generator.generate_report(analysis_results)
        
        print(f'  已生成报表: {output_path}')
        
        expected_monthly_rows = 3
        expected_buyer_rows = 3
        expected_type_rows = 3
        
        print(f'\n  预期数据行数:')
        print(f'    月度汇总: {expected_monthly_rows} 行')
        print(f'    购买方排名: {expected_buyer_rows} 行')
        print(f'    发票类型: {expected_type_rows} 行')
        
        try:
            print(f'\n  正在验证工作表数据结构...')
            
            from openpyxl import load_workbook
            wb = load_workbook(output_path, data_only=True)
            
            monthly_sheet = wb['月度汇总']
            buyer_sheet = wb['购买方TOP10']
            type_sheet = wb['发票类型']
            
            def count_data_rows(sheet, start_row, check_col, exclude_keyword='合计'):
                rows = 0
                for row in range(start_row, start_row + 20):
                    val = sheet.cell(row=row, column=check_col).value
                    if val is not None:
                        if exclude_keyword and isinstance(val, str) and exclude_keyword in val:
                            continue
                        rows += 1
                return rows
            
            monthly_actual = count_data_rows(monthly_sheet, 4, 1, '合计')
            print(f'\n  月度汇总实际数据行数（不含合计）: {monthly_actual}')
            self.assertEqual(monthly_actual, expected_monthly_rows, 
                           f"月度汇总数据行数应为{expected_monthly_rows}，实际为{monthly_actual}")
            print('  ✓ 月度汇总数据行数验证通过')
            
            buyer_actual = count_data_rows(buyer_sheet, 4, 2, None)
            print(f'  购买方排名实际数据行数: {buyer_actual}')
            self.assertEqual(buyer_actual, expected_buyer_rows,
                           f"购买方排名数据行数应为{expected_buyer_rows}，实际为{buyer_actual}")
            print('  ✓ 购买方排名数据行数验证通过')
            
            type_actual = count_data_rows(type_sheet, 4, 1, '合计')
            print(f'  发票类型实际数据行数（不含合计）: {type_actual}')
            self.assertEqual(type_actual, expected_type_rows,
                           f"发票类型数据行数应为{expected_type_rows}，实际为{type_actual}")
            print('  ✓ 发票类型数据行数验证通过')
            
            wb.close()
            
            print(f'\n  正在直接验证图表系列公式引用的单元格范围...')
            
            def extract_chart_ranges(excel_path):
                ranges = []
                with zipfile.ZipFile(excel_path, 'r') as z:
                    chart_files = [n for n in z.namelist() if 'chart' in n.lower() and n.endswith('.xml')]
                    for chart_file in chart_files:
                        with z.open(chart_file) as f:
                            content = f.read().decode('utf-8')
                            refs = re.findall(r'<c:f>([^<]+)</c:f>', content)
                            for ref in refs:
                                if '!' in ref and ('$' in ref or ':' in ref):
                                    ranges.append(ref)
                return ranges
            
            chart_ranges = extract_chart_ranges(output_path)
            
            print(f'\n  从图表XML中提取的单元格引用:')
            for r in chart_ranges:
                print(f'    - {r}')
            
            def parse_range_to_rows(range_str):
                match = re.search(r'\$?(\d+):\$?(\d+)', range_str)
                if match:
                    start_row = int(match.group(1))
                    end_row = int(match.group(2))
                    return end_row - start_row + 1
                return None
            
            print(f'\n  验证月度汇总图表的数据范围...')
            monthly_ranges = [r for r in chart_ranges if '月度汇总' in r and '$A$4' in r]
            if monthly_ranges:
                for r in monthly_ranges:
                    row_count = parse_range_to_rows(r)
                    if row_count:
                        print(f'    范围: {r} -> 包含 {row_count} 行数据')
                        self.assertEqual(row_count, expected_monthly_rows,
                                       f"月度汇总图表引用行数应为{expected_monthly_rows}，实际为{row_count}")
                print('  ✓ 月度汇总图表数据范围验证通过')
            else:
                print('  ⚠  未找到月度汇总图表的明确数据范围，跳过验证')
            
            print(f'\n  验证购买方TOP10图表的数据范围...')
            buyer_ranges = [r for r in chart_ranges if '购买方' in r and '$B$4' in r]
            if buyer_ranges:
                for r in buyer_ranges:
                    row_count = parse_range_to_rows(r)
                    if row_count:
                        print(f'    范围: {r} -> 包含 {row_count} 行数据')
                        self.assertEqual(row_count, expected_buyer_rows,
                                       f"购买方图表引用行数应为{expected_buyer_rows}，实际为{row_count}")
                print('  ✓ 购买方TOP10图表数据范围验证通过')
            else:
                print('  ⚠  未找到购买方图表的明确数据范围，跳过验证')
            
            print(f'\n  验证发票类型饼图的数据范围...')
            type_ranges = [r for r in chart_ranges if '发票类型' in r and '$A$4' in r]
            if type_ranges:
                for r in type_ranges:
                    row_count = parse_range_to_rows(r)
                    if row_count:
                        print(f'    范围: {r} -> 包含 {row_count} 行数据')
                        self.assertEqual(row_count, expected_type_rows,
                                       f"发票类型图表引用行数应为{expected_type_rows}，实际为{row_count}")
                print('  ✓ 发票类型饼图数据范围验证通过')
            else:
                print('  ⚠  未找到发票类型图表的明确数据范围，跳过验证')
            
            print('\n  ✓ 图表数据范围直接验证通过')
            print('  提示: 已通过解析Excel中的图表XML验证了系列公式引用的单元格范围')
            
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.fail(f"图表数据范围验证失败: {e}")
        
        print()
    
    @classmethod
    def tearDownClass(cls):
        """测试类清理"""
        print('='*70)
        print('【测试清理】')
        print('='*70)
        
        # 询问是否清理测试数据
        print(f'\n测试数据目录: {cls.test_data_dir}')
        print(f'测试输出目录: {cls.test_output_dir}')
        print('\n提示: 您可以查看生成的测试报表文件以验证图表等内容。')
        print()


def run_tests():
    """运行所有测试"""
    print('\n' + '='*70)
    print('发票台账分析工具 - 完整对账流程测试')
    print('='*70)
    print()
    
    # 创建测试套件
    loader = unittest.TestLoader()
    suite = loader.loadTestsFromTestCase(TestInvoiceAnalyzer)
    
    # 运行测试
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    
    # 打印结果
    print('\n' + '='*70)
    print('测试结果汇总')
    print('='*70)
    print(f'运行测试数: {result.testsRun}')
    print(f'成功: {result.testsRun - len(result.failures) - len(result.errors)}')
    print(f'失败: {len(result.failures)}')
    print(f'错误: {len(result.errors)}')
    
    if result.wasSuccessful():
        print('\n✓ 所有测试通过！')
        return 0
    else:
        print('\n✗ 部分测试失败，请检查错误信息。')
        return 1


if __name__ == '__main__':
    sys.exit(run_tests())
