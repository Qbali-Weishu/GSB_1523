#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import sys
import os

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'src'))

import pandas as pd
from data_reader import InvoiceDataReader

# 直接读取测试数据
test_file = '/Volumes/Data/PROJECT/GSB/26_4_20/1523/test_data/发票台账_2026年01月.xlsx'
print(f"读取文件: {test_file}")

# 直接用pandas读取
df = pd.read_excel(test_file, engine='openpyxl')
print(f"原始列名: {df.columns.tolist()}")

# 测试 data_reader 的 read_excel_file 方法
reader = InvoiceDataReader('/Volumes/Data/PROJECT/GSB/26_4_20/1523/test_data')
try:
    df_read = reader.read_excel_file(test_file)
    print(f"读取成功，列名: {df_read.columns.tolist()}")
    print(f"数据:\n{df_read}")
except Exception as e:
    print(f"读取失败: {e}")
    import traceback
    traceback.print_exc()
