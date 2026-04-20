#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试数据生成脚本
生成3个月的模拟发票台账数据
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import os
import random

# 配置
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')

# 发票类型配置
INVOICE_TYPES = [
    {'name': '增值税专用发票', 'tax_rate': 0.13, 'weight': 0.4},
    {'name': '增值税普通发票', 'tax_rate': 0.13, 'weight': 0.3},
    {'name': '增值税电子专用发票', 'tax_rate': 0.13, 'weight': 0.15},
    {'name': '增值税电子普通发票', 'tax_rate': 0.13, 'weight': 0.15},
]

# 购买方配置
BUYERS = [
    {'name': '阿里巴巴集团控股有限公司', 'weight': 0.25},
    {'name': '腾讯科技(深圳)有限公司', 'weight': 0.2},
    {'name': '字节跳动有限公司', 'weight': 0.15},
    {'name': '京东集团股份有限公司', 'weight': 0.12},
    {'name': '美团点评信息技术有限公司', 'weight': 0.1},
    {'name': '百度在线网络技术(北京)有限公司', 'weight': 0.08},
    {'name': '小米科技有限责任公司', 'weight': 0.06},
    {'name': '华为技术有限公司', 'weight': 0.04},
]

# 销售方配置
SELLERS = [
    '某某科技有限公司',
    '某某贸易有限公司',
    '某某服务有限公司',
]


def generate_invoice_number(prefix='INV', length=8):
    """生成发票号码"""
    numbers = ''.join([str(random.randint(0, 9)) for _ in range(length)])
    return f'{prefix}{numbers}'


def select_by_weight(items, key='weight'):
    """按权重选择"""
    total = sum(item[key] for item in items)
    r = random.uniform(0, total)
    current = 0
    for item in items:
        current += item[key]
        if current >= r:
            return item
    return items[-1]


def generate_month_data(year, month, num_invoices=None):
    """
    生成指定月份的发票数据
    
    Args:
        year: 年份
        month: 月份
        num_invoices: 发票数量，默认随机生成 80-120 张
    
    Returns:
        DataFrame: 发票数据
    """
    if num_invoices is None:
        num_invoices = random.randint(80, 120)
    
    # 计算当月的日期范围
    if month == 12:
        next_month = 1
        next_year = year + 1
    else:
        next_month = month + 1
        next_year = year
    
    month_start = datetime(year, month, 1)
    month_end = datetime(next_year, next_month, 1) - timedelta(days=1)
    days_in_month = (month_end - month_start).days + 1
    
    # 生成数据
    data = []
    for _ in range(num_invoices):
        # 随机日期
        day_offset = random.randint(0, days_in_month - 1)
        invoice_date = month_start + timedelta(days=day_offset)
        
        # 选择购买方
        buyer = select_by_weight(BUYERS)
        
        # 选择发票类型
        invoice_type = select_by_weight(INVOICE_TYPES)
        
        # 随机金额 (1000 - 100000 元)
        # 大客户金额更大
        amount_base = 5000 if buyer['weight'] > 0.1 else 2000
        amount = round(random.uniform(amount_base, amount_base * 10), 2)
        
        # 计算税额
        tax_rate = invoice_type['tax_rate']
        tax_amount = round(amount * tax_rate, 2)
        total_amount = round(amount + tax_amount, 2)
        
        # 选择销售方
        seller = random.choice(SELLERS)
        
        # 生成发票号码
        invoice_number = generate_invoice_number()
        
        data.append({
            '发票号码': invoice_number,
            '发票日期': invoice_date.strftime('%Y-%m-%d'),
            '购买方名称': buyer['name'],
            '销售方名称': seller,
            '发票类型': invoice_type['name'],
            '税率': tax_rate,
            '不含税金额': amount,
            '税额': tax_amount,
            '价税合计': total_amount,
            '备注': '模拟数据',
        })
    
    df = pd.DataFrame(data)
    return df


def generate_all_test_data(start_year=2026, start_month=1, num_months=3):
    """
    生成多个月的测试数据
    
    Args:
        start_year: 开始年份
        start_month: 开始月份
        num_months: 生成多少个月的数据
    """
    # 创建数据目录
    os.makedirs(DATA_DIR, exist_ok=True)
    
    print(f'开始生成 {num_months} 个月的测试数据...')
    print(f'数据目录: {DATA_DIR}')
    
    all_data = []
    
    for i in range(num_months):
        # 计算当前年月
        month = (start_month + i - 1) % 12 + 1
        year = start_year + (start_month + i - 1) // 12
        
        # 生成数据
        df = generate_month_data(year, month)
        
        # 保存为单独的Excel文件（按月分表）
        filename = f'发票台账_{year}年{month:02d}月.xlsx'
        filepath = os.path.join(DATA_DIR, filename)
        
        # 使用openpyxl引擎保存Excel
        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='发票台账', index=False)
        
        all_data.append(df)
        print(f'已生成: {filename} ({len(df)} 条记录)')
    
    # 合并所有数据保存为一个文件（用于测试多文件读取）
    all_df = pd.concat(all_data, ignore_index=True)
    combined_filepath = os.path.join(DATA_DIR, '发票台账_汇总.xlsx')
    with pd.ExcelWriter(combined_filepath, engine='openpyxl') as writer:
        all_df.to_excel(writer, sheet_name='发票台账', index=False)
    print(f'已生成汇总文件: 发票台账_汇总.xlsx ({len(all_df)} 条记录)')
    
    # 打印统计信息
    print('\n' + '='*50)
    print('数据统计:')
    print('='*50)
    print(f'总记录数: {len(all_df)}')
    print(f'总不含税金额: {all_df["不含税金额"].sum():,.2f} 元')
    print(f'总税额: {all_df["税额"].sum():,.2f} 元')
    print(f'总价税合计: {all_df["价税合计"].sum():,.2f} 元')
    print('\n按月统计:')
    all_df['发票日期'] = pd.to_datetime(all_df['发票日期'])
    monthly = all_df.groupby(all_df['发票日期'].dt.to_period('M')).agg({
        '不含税金额': 'sum',
        '税额': 'sum',
        '价税合计': 'sum',
        '发票号码': 'count'
    }).rename(columns={'发票号码': '发票张数'})
    print(monthly.to_string())
    
    print('\n按购买方统计 (TOP5):')
    buyer_stats = all_df.groupby('购买方名称').agg({
        '不含税金额': 'sum',
        '发票号码': 'count'
    }).rename(columns={'发票号码': '发票张数'}).sort_values('不含税金额', ascending=False)
    print(buyer_stats.head().to_string())
    
    print('\n按发票类型统计:')
    type_stats = all_df.groupby('发票类型').agg({
        '不含税金额': 'sum',
        '发票号码': 'count'
    }).rename(columns={'发票号码': '发票张数'})
    print(type_stats.to_string())
    
    print('\n' + '='*50)
    print('测试数据生成完成!')
    print('='*50)
    
    return all_df


if __name__ == '__main__':
    # 设置随机种子以便复现
    random.seed(42)
    np.random.seed(42)
    
    # 生成2026年1-3月的数据
    generate_all_test_data(start_year=2026, start_month=1, num_months=3)
