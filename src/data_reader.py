#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
数据读取模块
读取指定目录下的发票台账Excel文件
"""

import pandas as pd
import os
from datetime import datetime
from typing import List, Optional, Dict


class InvoiceDataReader:
    """
    发票数据读取器
    支持读取多个Excel文件并合并
    """
    
    # 标准列名定义
    STANDARD_COLUMNS = [
        '发票号码', '发票日期', '购买方名称', '销售方名称',
        '发票类型', '税率', '不含税金额', '税额', '价税合计'
    ]
    
    # 必需的列（缺少会报错）
    REQUIRED_COLUMNS = ['发票号码', '发票日期', '不含税金额', '税额', '价税合计']
    
    # 默认列名映射（标准列名 -> 可能的别名列表）
    DEFAULT_COLUMN_MAPPING = {
        '发票号码': ['发票号码', '发票号', '发票编号'],
        '发票日期': ['发票日期', '开票日期', '日期'],
        '购买方名称': ['购买方名称', '购买方', '客户名称', '客户'],
        '销售方名称': ['销售方名称', '销售方', '销货方'],
        '发票类型': ['发票类型', '类型', '票种'],
        '税率': ['税率', '征收率'],
        '不含税金额': ['不含税金额', '金额', '不含税价', '价款'],
        '税额': ['税额', '税金', '增值税额'],
        '价税合计': ['价税合计', '合计金额', '总金额', '含税金额', '金额合计'],
    }
    
    def __init__(self, data_dir: str, column_mapping: Optional[Dict[str, str]] = None):
        """
        初始化数据读取器
        
        Args:
            data_dir: 数据目录路径
            column_mapping: 自定义列名映射，格式: {'实际列名': '标准列名'}
                           例如: {'客户': '购买方名称', '开票日期': '发票日期'}
        """
        self.data_dir = data_dir
        self.all_data: Optional[pd.DataFrame] = None
        
        # 用户自定义映射（实际列名 -> 标准列名）
        self.custom_column_mapping = column_mapping or {}
        
        # 构建反向映射（别名 -> 标准列名），用于自动匹配
        self.alias_to_standard = {}
        for standard_name, aliases in self.DEFAULT_COLUMN_MAPPING.items():
            for alias in aliases:
                self.alias_to_standard[alias] = standard_name
    
    def find_excel_files(self) -> List[str]:
        """
        查找数据目录下的所有Excel文件
        
        Returns:
            Excel文件路径列表
        """
        excel_files = []
        if not os.path.exists(self.data_dir):
            return excel_files
        
        for filename in os.listdir(self.data_dir):
            if filename.startswith('~$'):  # 跳过临时文件
                continue
            if filename.endswith(('.xlsx', '.xls')):
                excel_files.append(os.path.join(self.data_dir, filename))
        
        return sorted(excel_files)
    
    def read_excel_file(self, filepath: str) -> pd.DataFrame:
        """
        读取单个Excel文件
        
        Args:
            filepath: Excel文件路径
        
        Returns:
            标准化后的DataFrame
        
        Raises:
            ImportError: 如果缺少必要的Excel读取引擎
            ValueError: 如果文件格式不支持
        """
        # 根据文件扩展名选择引擎
        if filepath.endswith('.xls'):
            # 对于 .xls 文件，需要 xlrd 引擎
            try:
                import xlrd
                df = pd.read_excel(filepath, engine='xlrd')
            except ImportError:
                raise ImportError(
                    f"读取 .xls 文件需要安装 xlrd 库。请运行: pip install xlrd>=2.0.0"
                )
        elif filepath.endswith('.xlsx'):
            # 对于 .xlsx 文件，需要 openpyxl 引擎
            try:
                import openpyxl
                df = pd.read_excel(filepath, engine='openpyxl')
            except ImportError:
                raise ImportError(
                    f"读取 .xlsx 文件需要安装 openpyxl 库。请运行: pip install openpyxl>=3.1.0"
                )
        else:
            raise ValueError(
                f"不支持的文件格式: {os.path.basename(filepath)}。仅支持 .xls 和 .xlsx 格式。"
            )
        
        # 标准化列名
        df = self._standardize_columns(df)
        
        # 数据类型转换
        df = self._convert_data_types(df)
        
        # 添加来源文件信息
        df['来源文件'] = os.path.basename(filepath)
        
        return df
    
    def _standardize_columns(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        标准化列名和数据格式
        
        匹配优先级：
        1. 用户自定义映射（最高优先级）
        2. 列名已经是标准列名
        3. 列名是已知的别名（精确匹配）
        
        Args:
            df: 原始DataFrame
        
        Returns:
            标准化后的DataFrame
        """
        # 创建列名映射
        column_mapping = {}
        used_columns = set()
        
        # 1. 优先应用用户自定义映射
        for actual_name, standard_name in self.custom_column_mapping.items():
            # 检查实际列名是否存在于数据中
            for col in df.columns:
                col_clean = str(col).strip()
                if col_clean == actual_name and col not in used_columns:
                    column_mapping[col] = standard_name
                    used_columns.add(col)
                    break
        
        # 2. 对剩余列进行自动匹配
        for col in df.columns:
            if col in used_columns:
                continue
            
            col_clean = str(col).strip()
            
            # 2.1 检查是否已经是标准列名
            if col_clean in self.STANDARD_COLUMNS:
                column_mapping[col] = col_clean
                used_columns.add(col)
                continue
            
            # 2.2 检查是否是已知的别名（精确匹配）
            if col_clean in self.alias_to_standard:
                standard_name = self.alias_to_standard[col_clean]
                # 确保这个标准列名还没有被其他列占用
                if standard_name not in column_mapping.values():
                    column_mapping[col] = standard_name
                    used_columns.add(col)
                    continue
        
        # 重命名列
        df = df.rename(columns=column_mapping)
        
        # 检查必需的列是否存在
        missing_cols = []
        for col in self.REQUIRED_COLUMNS:
            if col not in df.columns:
                missing_cols.append(col)
        
        if missing_cols:
            raise ValueError(f"缺少必需的列: {', '.join(missing_cols)}")
        
        # 填充可选列的默认值
        optional_cols = ['购买方名称', '销售方名称', '发票类型']
        for col in optional_cols:
            if col not in df.columns:
                df[col] = '未知'
            else:
                df[col] = df[col].fillna('未知')
        
        return df
    
    def _convert_data_types(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        转换数据类型
        
        Args:
            df: DataFrame
        
        Returns:
            类型转换后的DataFrame
        """
        # 转换日期类型
        if '发票日期' in df.columns:
            df['发票日期'] = pd.to_datetime(df['发票日期'], errors='coerce')
        
        # 转换数值类型 - 先尝试直接转换，失败再清洗逗号
        numeric_cols = ['不含税金额', '税额', '价税合计', '税率']
        for col in numeric_cols:
            if col in df.columns:
                # 先尝试直接转换
                converted = pd.to_numeric(df[col], errors='coerce')
                # 检查是否有转换失败的值
                if converted.isna().any():
                    # 有失败的，尝试清洗逗号后再转
                    df[col] = pd.to_numeric(df[col].astype(str).str.replace(',', ''), errors='coerce')
                else:
                    df[col] = converted
        
        # 从税额和不含税金额计算税率（更可靠，尤其是红字发票）
        # 税率 = 税额绝对值 / 不含税金额绝对值 * 符号
        # 符号：与不含税金额一致
        mask = df['不含税金额'].abs() > 0
        abs_amount = df.loc[mask, '不含税金额'].abs()
        sign = (df.loc[mask, '不含税金额'] / abs_amount)
        df.loc[mask, '税率'] = (df.loc[mask, '税额'].abs() / abs_amount) * sign
        
        # 无法计算的填充默认13%
        df['税率'] = df['税率'].fillna(0.13)
        
        return df
    
    def read_all_files(self, 
                       start_date: Optional[datetime] = None,
                       end_date: Optional[datetime] = None) -> pd.DataFrame:
        """
        读取所有Excel文件并合并
        
        Args:
            start_date: 开始日期（可选）
            end_date: 结束日期（可选）
        
        Returns:
            合并后的DataFrame
        """
        excel_files = self.find_excel_files()
        
        if not excel_files:
            raise ValueError(f"在目录 {self.data_dir} 中未找到Excel文件")
        
        all_dfs = []
        for filepath in excel_files:
            try:
                df = self.read_excel_file(filepath)
                all_dfs.append(df)
                print(f"已读取: {os.path.basename(filepath)} ({len(df)} 条记录)")
            except Exception as e:
                print(f"读取文件 {filepath} 时出错: {e}")
        
        if not all_dfs:
            raise ValueError("没有成功读取任何文件")
        
        # 合并所有数据
        self.all_data = pd.concat(all_dfs, ignore_index=True)
        
        # 按日期过滤
        if start_date or end_date:
            self.all_data = self._filter_by_date(self.all_data, start_date, end_date)
        
        # 删除重复数据（按发票号码）
        if '发票号码' in self.all_data.columns:
            initial_count = len(self.all_data)
            self.all_data = self.all_data.drop_duplicates(subset=['发票号码'], keep='first')
            if len(self.all_data) < initial_count:
                print(f"已删除 {initial_count - len(self.all_data)} 条重复记录")
        
        print(f"\n总计读取 {len(self.all_data)} 条有效记录")
        
        return self.all_data
    
    def _filter_by_date(self, df: pd.DataFrame,
                        start_date: Optional[datetime] = None,
                        end_date: Optional[datetime] = None) -> pd.DataFrame:
        """
        按日期过滤数据
        
        Args:
            df: DataFrame
            start_date: 开始日期
            end_date: 结束日期
        
        Returns:
            过滤后的DataFrame
        """
        if '发票日期' not in df.columns:
            return df
        
        mask = pd.Series(True, index=df.index)
        
        if start_date:
            mask = mask & (df['发票日期'] >= pd.Timestamp(start_date))
        
        if end_date:
            mask = mask & (df['发票日期'] <= pd.Timestamp(end_date))
        
        filtered = df[mask]
        
        if start_date or end_date:
            print(f"按日期过滤后剩余 {len(filtered)} 条记录")
        
        return filtered
    
    def get_data(self) -> Optional[pd.DataFrame]:
        """
        获取已读取的数据
        
        Returns:
            DataFrame或None
        """
        return self.all_data
