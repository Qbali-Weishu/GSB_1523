#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
数据分析模块
汇总计算月度统计报表
"""

import pandas as pd
from datetime import datetime
from typing import Dict, Optional, List
from dataclasses import dataclass


@dataclass
class MonthlySummary:
    """月度汇总数据"""
    month: str
    total_amount: float
    total_tax: float
    total_count: int
    total_total: float


@dataclass
class BuyerRanking:
    """购买方排名数据"""
    rank: int
    buyer_name: str
    total_amount: float
    invoice_count: int
    percentage: float


@dataclass
class InvoiceTypeSummary:
    """发票类型汇总数据"""
    invoice_type: str
    total_amount: float
    invoice_count: int
    percentage: float


class InvoiceDataAnalyzer:
    """
    发票数据分析器
    计算各类汇总统计
    """
    
    def __init__(self, df: pd.DataFrame):
        """
        初始化分析器
        
        Args:
            df: 发票数据DataFrame
        """
        # 创建深拷贝，避免修改原始数据
        self.df = df.copy(deep=True)
        self._validate_data()
        self._preprocess_data()
    
    def _validate_data(self):
        """验证数据完整性"""
        required_cols = ['发票日期', '不含税金额', '税额', '价税合计', '购买方名称', '发票类型']
        missing_cols = [col for col in required_cols if col not in self.df.columns]
        
        if missing_cols:
            raise ValueError(f"数据缺少必需的列: {', '.join(missing_cols)}")
        
        if self.df.empty:
            raise ValueError("数据为空")
    
    def _preprocess_data(self):
        """数据预处理 - 在初始化时完成，避免在方法中修改self.df"""
        # 确保发票日期是datetime类型
        if not pd.api.types.is_datetime64_any_dtype(self.df['发票日期']):
            self.df['发票日期'] = pd.to_datetime(self.df['发票日期'], errors='coerce')
        
        # 确保数值列是数值类型
        numeric_cols = ['不含税金额', '税额', '价税合计', '税率']
        for col in numeric_cols:
            if col in self.df.columns:
                self.df[col] = pd.to_numeric(self.df[col], errors='coerce').fillna(0)
    
    def calculate_monthly_summary(self) -> List[MonthlySummary]:
        """
        计算月度汇总
        
        Returns:
            月度汇总列表
        """
        # 使用临时的月份列进行分组，不修改self.df
        monthly = self.df.groupby(self.df['发票日期'].dt.to_period('M')).agg({
            '不含税金额': 'sum',
            '税额': 'sum',
            '价税合计': 'sum',
            '发票号码': 'count'
        }).rename(columns={'发票号码': '发票张数'})
        
        # 转换为MonthlySummary列表
        summaries = []
        for month_period, row in monthly.sort_index().iterrows():
            summary = MonthlySummary(
                month=str(month_period),
                total_amount=float(row['不含税金额']),
                total_tax=float(row['税额']),
                total_count=int(row['发票张数']),
                total_total=float(row['价税合计'])
            )
            summaries.append(summary)
        
        return summaries
    
    def calculate_monthly_summary_df(self) -> pd.DataFrame:
        """
        计算月度汇总（DataFrame格式）
        
        Returns:
            月度汇总DataFrame
        """
        summaries = self.calculate_monthly_summary()
        
        data = []
        for s in summaries:
            data.append({
                '月份': s.month,
                '不含税金额': s.total_amount,
                '税额': s.total_tax,
                '价税合计': s.total_total,
                '发票张数': s.total_count
            })
        
        return pd.DataFrame(data)
    
    def calculate_buyer_top10(self, top_n: int = 10) -> List[BuyerRanking]:
        """
        计算购买方金额TOP排名
        
        Args:
            top_n: 排名数量，默认10
        
        Returns:
            购买方排名列表
        """
        # 过滤掉金额为负的记录（红字发票不参与排名和占比计算）
        positive_df = self.df[self.df['不含税金额'] > 0]
        
        if positive_df.empty:
            return []
        
        # 按购买方分组
        buyer_stats = positive_df.groupby('购买方名称').agg({
            '不含税金额': 'sum',
            '发票号码': 'count'
        }).rename(columns={'发票号码': '发票张数'})
        
        # 计算总金额
        total_amount = buyer_stats['不含税金额'].sum()
        
        # 排序并取前N名
        buyer_stats = buyer_stats.sort_values('不含税金额', ascending=False).head(top_n)
        
        # 转换为BuyerRanking列表
        rankings = []
        for rank, (buyer_name, row) in enumerate(buyer_stats.iterrows(), start=1):
            ranking = BuyerRanking(
                rank=rank,
                buyer_name=buyer_name,
                total_amount=float(row['不含税金额']),
                invoice_count=int(row['发票张数']),
                percentage=float(row['不含税金额'] / total_amount * 100) if total_amount > 0 else 0
            )
            rankings.append(ranking)
        
        return rankings
    
    def calculate_buyer_top10_df(self, top_n: int = 10) -> pd.DataFrame:
        """
        计算购买方金额TOP排名（DataFrame格式）
        
        Args:
            top_n: 排名数量，默认10
        
        Returns:
            购买方排名DataFrame
        """
        rankings = self.calculate_buyer_top10(top_n)
        
        data = []
        for r in rankings:
            data.append({
                '排名': r.rank,
                '购买方名称': r.buyer_name,
                '不含税金额': r.total_amount,
                '发票张数': r.invoice_count,
                '占比(%)': r.percentage
            })
        
        return pd.DataFrame(data)
    
    def calculate_invoice_type_summary(self) -> List[InvoiceTypeSummary]:
        """
        计算发票类型金额占比
        
        Returns:
            发票类型汇总列表
        """
        # 过滤掉金额为负的记录（红字发票不参与占比计算）
        positive_df = self.df[self.df['不含税金额'] > 0]
        
        if positive_df.empty:
            return []
        
        # 按发票类型分组
        type_stats = positive_df.groupby('发票类型').agg({
            '不含税金额': 'sum',
            '发票号码': 'count'
        }).rename(columns={'发票号码': '发票张数'})
        
        # 计算总金额
        total_amount = type_stats['不含税金额'].sum()
        
        # 转换为InvoiceTypeSummary列表
        summaries = []
        for invoice_type, row in type_stats.sort_values('不含税金额', ascending=False).iterrows():
            summary = InvoiceTypeSummary(
                invoice_type=invoice_type,
                total_amount=float(row['不含税金额']),
                invoice_count=int(row['发票张数']),
                percentage=float(row['不含税金额'] / total_amount * 100) if total_amount > 0 else 0
            )
            summaries.append(summary)
        
        return summaries
    
    def calculate_invoice_type_summary_df(self) -> pd.DataFrame:
        """
        计算发票类型金额占比（DataFrame格式）
        
        Returns:
            发票类型汇总DataFrame
        """
        summaries = self.calculate_invoice_type_summary()
        
        data = []
        for s in summaries:
            data.append({
                '发票类型': s.invoice_type,
                '不含税金额': s.total_amount,
                '发票张数': s.invoice_count,
                '占比(%)': s.percentage
            })
        
        return pd.DataFrame(data)
    
    def get_total_summary(self) -> Dict:
        """
        获取总体汇总数据
        
        Returns:
            总体汇字典
        """
        return {
            '总记录数': len(self.df),
            '总不含税金额': float(self.df['不含税金额'].sum()),
            '总税额': float(self.df['税额'].sum()),
            '总价税合计': float(self.df['价税合计'].sum()),
            '购买方数量': self.df['购买方名称'].nunique(),
            '发票类型数量': self.df['发票类型'].nunique(),
            '日期范围': {
                '开始': str(self.df['发票日期'].min().date()) if not self.df.empty else None,
                '结束': str(self.df['发票日期'].max().date()) if not self.df.empty else None
            }
        }
    
    def get_all_analysis_results(self) -> Dict:
        """
        获取所有分析结果
        
        Returns:
            包含所有分析结果的字典
        """
        return {
            'total_summary': self.get_total_summary(),
            'monthly_summary': self.calculate_monthly_summary_df(),
            'buyer_top10': self.calculate_buyer_top10_df(),
            'invoice_type_summary': self.calculate_invoice_type_summary_df()
        }
