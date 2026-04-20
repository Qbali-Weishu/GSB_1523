#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
数据读取模块
读取指定目录下的发票台账Excel文件
"""

import pandas as pd
import os
from datetime import datetime
from typing import List, Optional


class InvoiceDataReader:
    """
    发票数据读取器
    支持读取多个Excel文件并合并
    """
    
    # 必需的列名映射（支持不同的列名格式）
    REQUIRED_COLUMNS = {
        '发票号码': ['发票号码', '发票号', '发票编号'],
        '发票日期': ['发票日期', '开票日期', '日期'],
        '购买方名称': ['购买方名称', '购买方', '客户名称', '客户'],
        '销售方名称': ['销售方名称', '销售方', '销货方'],
        '发票类型': ['发票类型', '类型', '票种'],
        '不含税金额': ['不含税金额', '金额', '不含税价', '价款'],
        '税额': ['税额', '税金', '增值税额'],
        '价税合计': ['价税合计', '合计金额', '总金额', '含税金额'],
    }
    
    def __init__(self, data_dir: str):
        """
        初始化数据读取器
        
        Args:
            data_dir: 数据目录路径
        """
        self.data_dir = data_dir
        self.all_data: Optional[pd.DataFrame] = None
    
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
        """
        # 读取Excel文件
        df = pd.read_excel(filepath, engine='openpyxl')
        
        # 标准化列名
        df = self._standardize_columns(df)
        
        # 数据类型转换
        df = self._convert_data_types(df)
        
        # 添加来源文件信息
        df['来源文件'] = os.path.basename(filepath)
        
        return df
    
    def _safe_column_match(self, col_clean: str, standard_name: str, alternatives: List[str]) -> bool:
        """
        安全的列名模糊匹配
        避免 '税额' 匹配到 '不含税金额' 这样的情况
        
        Args:
            col_clean: 清理后的列名
            standard_name: 标准列名
            alternatives: 备选列名列表
        
        Returns:
            是否匹配
        """
        import re
        
        # 检查所有备选名（包括标准名）
        all_names = [standard_name] + alternatives
        
        for name in all_names:
            # 跳过太短的名称，避免误匹配
            if len(name) < 2:
                continue
            
            # 检查列名是否包含该名称
            if name in col_clean:
                # 找到名称在列名中的位置
                idx = col_clean.find(name)
                
                # 检查前缀：名称前的字符应该是非汉字或边界
                # 这样 '税额' 就不会匹配到 '不含税金额' 中的 '税额'
                prefix_ok = False
                if idx == 0:
                    prefix_ok = True
                else:
                    # 检查前一个字符
                    prev_char = col_clean[idx - 1]
                    # 非汉字字符（如括号、下划线、空格等）
                    if not ('\u4e00' <= prev_char <= '\u9fff'):
                        prefix_ok = True
                
                # 检查后缀：名称后的字符应该是非汉字或边界
                suffix_ok = False
                if idx + len(name) >= len(col_clean):
                    suffix_ok = True
                else:
                    next_char = col_clean[idx + len(name)]
                    if not ('\u4e00' <= next_char <= '\u9fff'):
                        suffix_ok = True
                
                if prefix_ok and suffix_ok:
                    return True
        
        return False
    
    def _standardize_columns(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        标准化列名和数据格式
        
        Args:
            df: 原始DataFrame
        
        Returns:
            标准化后的DataFrame
        """
        # 创建列名映射
        column_mapping = {}
        used_columns = set()
        
        for standard_name, alternatives in self.REQUIRED_COLUMNS.items():
            for col in df.columns:
                if col in used_columns:
                    continue
                
                col_clean = str(col).strip()
                
                # 1. 优先精确匹配标准名
                if col_clean == standard_name:
                    column_mapping[col] = standard_name
                    used_columns.add(col)
                    break
                
                # 2. 精确匹配备选名
                if col_clean in alternatives:
                    column_mapping[col] = standard_name
                    used_columns.add(col)
                    break
                
                # 3. 模糊匹配（列名包含标准名，且标准名前后是非汉字或边界）
                # 避免 '税额' 匹配到 '不含税金额' 这样的情况
                if self._safe_column_match(col_clean, standard_name, alternatives):
                    column_mapping[col] = standard_name
                    used_columns.add(col)
                    break
        
        # 重命名列
        df = df.rename(columns=column_mapping)
        
        # 检查必需的列是否存在
        missing_cols = []
        for col in ['发票号码', '发票日期', '不含税金额', '税额', '价税合计']:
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
        
        # 转换数值类型
        numeric_cols = ['不含税金额', '税额', '价税合计', '税率']
        for col in numeric_cols:
            if col in df.columns:
                # 尝试转换为数值，处理可能的字符串格式（如带逗号的数字）
                df[col] = pd.to_numeric(df[col].astype(str).str.replace(',', ''), errors='coerce')
        
        # 确保税率存在（如果没有则从金额计算）
        if '税率' not in df.columns or df['税率'].isna().all():
            # 从税额和不含税金额计算税率
            mask = df['不含税金额'] > 0
            df.loc[mask, '税率'] = df.loc[mask, '税额'] / df.loc[mask, '不含税金额']
            df['税率'] = df['税率'].fillna(0.13)  # 默认13%
        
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
