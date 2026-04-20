#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
报表生成模块
生成格式规范的Excel报表，包含数据和可视化图表
"""

import pandas as pd
import xlsxwriter
from datetime import datetime
from typing import Dict, Optional
import os


class ModernStyleConfig:
    """现代扁平风格配置"""
    
    # 主题颜色（现代扁平风格）
    COLORS = {
        'primary': '#4472C4',        # 主色调 - 蓝色
        'secondary': '#70AD47',      # 次要色 - 绿色
        'accent1': '#ED7D31',        # 强调色1 - 橙色
        'accent2': '#7030A0',        # 强调色2 - 紫色
        'accent3': '#00B0F0',        # 强调色3 - 亮蓝
        'accent4': '#FFC000',        # 强调色4 - 金色
        'dark': '#44546A',           # 深色
        'light': '#EAECEF',          # 浅色
        'white': '#FFFFFF',          # 白色
        'text': '#333333',           # 文字颜色
    }
    
    # 图表颜色序列
    CHART_COLORS = [
        '#4472C4', '#ED7D31', '#70AD47', '#7030A0',
        '#00B0F0', '#FFC000', '#5B9BD5', '#9E480E',
        '#548235', '#5B2C6F',
    ]
    
    # 字体大小配置
    FONT_SIZES = {
        'chart_title': 14,
        'chart_axis': 10,
    }


class ReportGenerator:
    """
    报表生成器
    生成包含数据和图表的Excel报表
    """
    
    def __init__(self, output_path: str):
        """
        初始化报表生成器
        
        Args:
            output_path: 输出文件路径
        """
        self.output_path = output_path
        self.workbook: Optional[xlsxwriter.Workbook] = None
        self.formats: Dict = {}
        
    def _create_formats(self):
        """创建单元格格式"""
        # 标题格式
        self.formats['title'] = self.workbook.add_format({
            'font_size': 18,
            'bold': True,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['primary'],
            'font_color': ModernStyleConfig.COLORS['white'],
            'border': 0,
        })
        
        # 副标题格式
        self.formats['subtitle'] = self.workbook.add_format({
            'font_size': 12,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['light'],
            'font_color': ModernStyleConfig.COLORS['text'],
            'border': 0,
        })
        
        # 表头格式
        self.formats['header'] = self.workbook.add_format({
            'font_size': 11,
            'bold': True,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['primary'],
            'font_color': ModernStyleConfig.COLORS['white'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['white'],
            'text_wrap': True,
        })
        
        # 数据行格式（交替行色）
        self.formats['data_row_even'] = self.workbook.add_format({
            'font_size': 10,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['white'],
            'font_color': ModernStyleConfig.COLORS['text'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['light'],
        })
        
        self.formats['data_row_odd'] = self.workbook.add_format({
            'font_size': 10,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': '#F5F7FA',
            'font_color': ModernStyleConfig.COLORS['text'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['light'],
        })
        
        # 金额格式
        self.formats['amount'] = self.workbook.add_format({
            'font_size': 10,
            'align': 'right',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['white'],
            'font_color': ModernStyleConfig.COLORS['text'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['light'],
            'num_format': '#,##0.00',
        })
        
        self.formats['amount_odd'] = self.workbook.add_format({
            'font_size': 10,
            'align': 'right',
            'valign': 'vcenter',
            'bg_color': '#F5F7FA',
            'font_color': ModernStyleConfig.COLORS['text'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['light'],
            'num_format': '#,##0.00',
        })
        
        # 百分比格式
        self.formats['percent'] = self.workbook.add_format({
            'font_size': 10,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['white'],
            'font_color': ModernStyleConfig.COLORS['text'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['light'],
            'num_format': '0.00%',
        })
        
        # 排名格式
        self.formats['rank'] = self.workbook.add_format({
            'font_size': 10,
            'bold': True,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['primary'],
            'font_color': ModernStyleConfig.COLORS['white'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['white'],
        })
        
        # 汇总行格式
        self.formats['total'] = self.workbook.add_format({
            'font_size': 11,
            'bold': True,
            'align': 'right',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['secondary'],
            'font_color': ModernStyleConfig.COLORS['white'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['white'],
            'num_format': '#,##0.00',
        })
        
        # 左对齐文本格式
        self.formats['text_left'] = self.workbook.add_format({
            'font_size': 10,
            'align': 'left',
            'valign': 'vcenter',
            'bg_color': ModernStyleConfig.COLORS['white'],
            'font_color': ModernStyleConfig.COLORS['text'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['light'],
        })
        
        self.formats['text_left_odd'] = self.workbook.add_format({
            'font_size': 10,
            'align': 'left',
            'valign': 'vcenter',
            'bg_color': '#F5F7FA',
            'font_color': ModernStyleConfig.COLORS['text'],
            'border': 1,
            'border_color': ModernStyleConfig.COLORS['light'],
        })
    
    def _write_dataframe(self, worksheet, df: pd.DataFrame, start_row: int = 0, 
                         start_col: int = 0, has_total: bool = False):
        """
        写入DataFrame到工作表
        
        Args:
            worksheet: 工作表对象
            df: DataFrame
            start_row: 起始行
            start_col: 起始列
            has_total: 是否有汇总行
        """
        # 写入表头
        for col_idx, col_name in enumerate(df.columns):
            worksheet.write(start_row, start_col + col_idx, col_name, self.formats['header'])
        
        # 写入数据行
        for row_idx, (_, row) in enumerate(df.iterrows()):
            is_odd = (row_idx % 2 == 1)
            for col_idx, value in enumerate(row):
                col_name = df.columns[col_idx]
                
                # 根据列名选择格式
                if '排名' in col_name:
                    fmt = self.formats['rank']
                elif '占比' in col_name:
                    # 百分比格式
                    if is_odd:
                        fmt = self.formats['percent']
                    else:
                        fmt = self.formats['percent']
                    value = value / 100 if isinstance(value, (int, float)) else value
                elif any(keyword in col_name for keyword in ['金额', '税额', '合计']):
                    fmt = self.formats['amount_odd'] if is_odd else self.formats['amount']
                elif '名称' in col_name or '类型' in col_name:
                    fmt = self.formats['text_left_odd'] if is_odd else self.formats['text_left']
                else:
                    fmt = self.formats['data_row_odd'] if is_odd else self.formats['data_row_even']
                
                worksheet.write(start_row + 1 + row_idx, start_col + col_idx, value, fmt)
        
        # 写入汇总行
        if has_total and len(df) > 0:
            total_row = start_row + 1 + len(df)
            # 第一列写"合计"
            worksheet.write(total_row, start_col, '合计', self.formats['total'])
            
            # 对数值列求和
            for col_idx in range(1, len(df.columns)):
                col_name = df.columns[col_idx]
                if any(keyword in col_name for keyword in ['金额', '税额', '合计', '张数']):
                    total_value = df[col_name].sum()
                    worksheet.write(total_row, start_col + col_idx, total_value, self.formats['total'])
                else:
                    worksheet.write(total_row, start_col + col_idx, '', self.formats['total'])
        
        # 设置列宽
        for col_idx, col_name in enumerate(df.columns):
            # 根据列名和内容设置合适的宽度
            if '名称' in col_name:
                width = max(len(col_name) * 2 + 2, 20)
            elif '类型' in col_name:
                width = max(len(col_name) * 2 + 2, 18)
            elif any(keyword in col_name for keyword in ['金额', '税额', '合计']):
                width = 14
            elif '占比' in col_name:
                width = 10
            else:
                width = max(len(col_name) * 2 + 2, 12)
            worksheet.set_column(start_col + col_idx, start_col + col_idx, width)
    
    def _create_monthly_chart(self, workbook, worksheet, data_range: str, chart_row: int):
        """
        创建月度汇总图表（柱状图 + 折线图组合）
        
        Args:
            workbook: 工作簿对象
            worksheet: 工作表对象
            data_range: 数据范围
            chart_row: 图表起始行
        """
        # 柱状图 - 金额和税额
        column_chart = workbook.add_chart({'type': 'column'})
        column_chart.set_title({
            'name': '月度金额统计',
            'name_font': {
                'size': ModernStyleConfig.FONT_SIZES['chart_title'],
                'bold': True,
            },
        })
        column_chart.set_x_axis({
            'name': '月份',
            'name_font': {
                'size': ModernStyleConfig.FONT_SIZES['chart_axis'],
            },
        })
        column_chart.set_y_axis({
            'name': '金额（元）',
            'num_format': '#,##0',
            'name_font': {
                'size': ModernStyleConfig.FONT_SIZES['chart_axis'],
            },
        })
        column_chart.set_legend({
            'position': 'bottom',
        })
        column_chart.set_style(10)  # 现代风格
        
        # 添加数据系列
        column_chart.add_series({
            'name': '=月度汇总!$B$3',
            'categories': f'={data_range.split("!")[0]}!$A$4:$A${chart_row}',
            'values': f'={data_range.split("!")[0]}!$B$4:$B${chart_row}',
            'fill': {'color': ModernStyleConfig.COLORS['primary']},
            'border': {'none': True},
        })
        column_chart.add_series({
            'name': '=月度汇总!$C$3',
            'categories': f'={data_range.split("!")[0]}!$A$4:$A${chart_row}',
            'values': f'={data_range.split("!")[0]}!$C$4:$C${chart_row}',
            'fill': {'color': ModernStyleConfig.COLORS['accent1']},
            'border': {'none': True},
        })
        
        # 折线图 - 发票张数
        line_chart = workbook.add_chart({'type': 'line'})
        line_chart.add_series({
            'name': '=月度汇总!$E$3',
            'categories': f'={data_range.split("!")[0]}!$A$4:$A${chart_row}',
            'values': f'={data_range.split("!")[0]}!$E$4:$E${chart_row}',
            'y2_axis': True,
            'line': {'color': ModernStyleConfig.COLORS['secondary'], 'width': 3},
            'marker': {'type': 'circle', 'size': 8, 'fill': {'color': ModernStyleConfig.COLORS['secondary']}},
        })
        
        # 设置次坐标轴
        line_chart.set_y2_axis({
            'name': '发票张数',
            'major_gridlines': {'visible': False},
        })
        
        # 组合图表
        column_chart.combine(line_chart)
        
        # 设置图表大小
        column_chart.set_size({'width': 800, 'height': 400})
        
        return column_chart
    
    def _create_buyer_chart(self, workbook, worksheet, data_range: str, top_n: int = 10, actual_count: int = 10):
        """
        创建购买方TOP10图表（柱状图）
        
        Args:
            workbook: 工作簿对象
            worksheet: 工作表对象
            data_range: 数据范围
            top_n: TOP数量
            actual_count: 实际数据条数
        """
        chart = workbook.add_chart({'type': 'bar'})
        chart.set_title({
            'name': f'购买方金额TOP{actual_count}排名',
            'name_font': {
                'size': ModernStyleConfig.FONT_SIZES['chart_title'],
                'bold': True,
            },
        })
        chart.set_x_axis({
            'name': '不含税金额（元）',
            'num_format': '#,##0',
            'name_font': {
                'size': ModernStyleConfig.FONT_SIZES['chart_axis'],
            },
        })
        chart.set_y_axis({
            'name': '购买方',
            'reverse': True,
            'name_font': {
                'size': ModernStyleConfig.FONT_SIZES['chart_axis'],
            },
        })
        chart.set_legend({'none': True})
        chart.set_style(10)
        
        # 添加数据系列
        categories_start = 4
        categories_end = 3 + actual_count
        
        # 准备点颜色
        points = []
        for i in range(actual_count):
            color_idx = i % len(ModernStyleConfig.CHART_COLORS)
            points.append({
                'fill': {'color': ModernStyleConfig.CHART_COLORS[color_idx]},
            })
        
        chart.add_series({
            'name': '不含税金额',
            'categories': f'={data_range.split("!")[0]}!$B${categories_start}:$B${categories_end}',
            'values': f'={data_range.split("!")[0]}!$C${categories_start}:$C${categories_end}',
            'data_labels': {
                'value': True,
                'num_format': '#,##0',
            },
            'points': points,
        })
        
        # 设置图表大小
        chart_height = max(300, 50 + actual_count * 45)
        chart.set_size({'width': 800, 'height': chart_height})
        
        return chart
    
    def _create_invoice_type_chart(self, workbook, worksheet, data_range: str, actual_count: int = 0):
        """
        创建发票类型占比图表（饼图）
        
        Args:
            workbook: 工作簿对象
            worksheet: 工作表对象
            data_range: 数据范围
            actual_count: 实际数据条数
        """
        chart = workbook.add_chart({'type': 'pie'})
        chart.set_title({
            'name': '发票类型金额占比',
            'name_font': {
                'size': ModernStyleConfig.FONT_SIZES['chart_title'],
                'bold': True,
            },
        })
        chart.set_legend({
            'position': 'bottom',
        })
        chart.set_style(10)
        
        # 计算实际的数据范围
        sheet_name = data_range.split('!')[0]
        categories_end = 3 + actual_count
        
        # 准备颜色点（只设置实际数据条数的颜色）
        points = []
        for i in range(actual_count):
            color_idx = i % len(ModernStyleConfig.CHART_COLORS)
            points.append({
                'fill': {'color': ModernStyleConfig.CHART_COLORS[color_idx]}
            })
        
        # 添加数据系列
        chart.add_series({
            'name': '发票类型',
            'categories': f'={sheet_name}!$A$4:$A${categories_end}',
            'values': f'={sheet_name}!$B$4:$B${categories_end}',
            'data_labels': {
                'percentage': True,
                'category': True,
                'leader_lines': True,
                'position': 'outside_end',
                'separator': '\n',
            },
            'points': points,
        })
        
        # 设置图表大小（更宽的宽度，让饼图更明显）
        chart_height = max(400, 300 + actual_count * 30)
        chart.set_size({'width': 750, 'height': chart_height})
        
        return chart
    
    def generate_report(self, analysis_results: Dict):
        """
        生成完整的报表
        
        Args:
            analysis_results: 分析结果字典
        """
        # 确保输出目录存在
        output_dir = os.path.dirname(self.output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        # 创建工作簿
        self.workbook = xlsxwriter.Workbook(self.output_path)
        
        # 创建格式
        self._create_formats()
        
        # 1. 创建封面工作表
        self._create_cover_sheet(analysis_results['total_summary'])
        
        # 2. 创建月度汇总工作表
        monthly_df = analysis_results['monthly_summary']
        self._create_monthly_sheet(monthly_df)
        
        # 3. 创建购买方TOP10工作表
        buyer_df = analysis_results['buyer_top10']
        self._create_buyer_sheet(buyer_df)
        
        # 4. 创建发票类型汇总工作表
        type_df = analysis_results['invoice_type_summary']
        self._create_invoice_type_sheet(type_df)
        
        # 5. 创建原始数据工作表
        self._create_raw_data_sheet(analysis_results.get('raw_data'))
        
        # 关闭工作簿
        self.workbook.close()
        print(f"报表已生成: {self.output_path}")
    
    def _create_cover_sheet(self, total_summary: Dict):
        """创建封面工作表"""
        worksheet = self.workbook.add_worksheet('报表概览')
        
        # 设置列宽
        worksheet.set_column('A:A', 5)
        worksheet.set_column('B:B', 60)
        worksheet.set_column('C:C', 25)
        
        # 标题
        worksheet.merge_range('B2:C2', '发票台账统计分析报告', self.formats['title'])
        worksheet.set_row(1, 40)
        
        # 副标题（生成时间）
        generate_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        worksheet.merge_range('B3:C3', f'生成时间: {generate_time}', self.formats['subtitle'])
        worksheet.set_row(2, 25)
        
        # 空行
        worksheet.set_row(3, 15)
        
        # 统计信息标题
        worksheet.write('B5', '一、总体统计', self.workbook.add_format({
            'font_size': 14,
            'bold': True,
            'font_color': ModernStyleConfig.COLORS['primary'],
        }))
        
        # 统计信息
        info_items = [
            ('总记录数', f"{total_summary['总记录数']:,} 条"),
            ('总不含税金额', f"{total_summary['总不含税金额']:,.2f} 元"),
            ('总税额', f"{total_summary['总税额']:,.2f} 元"),
            ('总价税合计', f"{total_summary['总价税合计']:,.2f} 元"),
            ('购买方数量', f"{total_summary['购买方数量']} 个"),
            ('发票类型数量', f"{total_summary['发票类型数量']} 种"),
        ]
        
        if total_summary['日期范围']['开始']:
            info_items.append(('统计日期范围', f"{total_summary['日期范围']['开始']} 至 {total_summary['日期范围']['结束']}"))
        
        for i, (label, value) in enumerate(info_items):
            row = 6 + i
            worksheet.write(f'B{row}', label, self.formats['text_left'])
            worksheet.write(f'C{row}', value, self.formats['amount'])
        
        # 空行
        worksheet.set_row(6 + len(info_items), 15)
        
        # 报表导航
        nav_row = 8 + len(info_items)
        worksheet.write(f'B{nav_row}', '二、报表导航', self.workbook.add_format({
            'font_size': 14,
            'bold': True,
            'font_color': ModernStyleConfig.COLORS['primary'],
        }))
        
        nav_items = [
            ('月度汇总', '按月汇总的发票总金额、总税额、发票张数'),
            ('购买方TOP10', '按购买方分组的金额TOP10排名'),
            ('发票类型', '按发票类型分类的金额占比'),
            ('原始数据', '所有发票原始数据（可选）'),
        ]
        
        for i, (sheet_name, description) in enumerate(nav_items):
            row = nav_row + 1 + i
            # 创建超链接
            worksheet.write_url(
                f'B{row}', f"internal:'{sheet_name}'!A1",
                string=sheet_name,
                cell_format=self.workbook.add_format({
                    'font_size': 11,
                    'bold': True,
                    'font_color': ModernStyleConfig.COLORS['primary'],
                    'underline': 1,
                })
            )
            worksheet.write(f'C{row}', description, self.formats['text_left'])
    
    def _create_monthly_sheet(self, df: pd.DataFrame):
        """创建月度汇总工作表"""
        if df.empty:
            worksheet = self.workbook.add_worksheet('月度汇总')
            worksheet.write('A1', '暂无数据', self.formats['text_left'])
            return
        
        worksheet = self.workbook.add_worksheet('月度汇总')
        
        # 标题
        worksheet.merge_range('A1:E1', '月度汇总统计', self.formats['title'])
        worksheet.set_row(0, 35)
        
        # 写入数据
        self._write_dataframe(worksheet, df, start_row=2, has_total=True)
        
        # 创建图表（有合计行，所以位置需要调整）
        chart_row = 6 + len(df)
        chart = self._create_monthly_chart(
            self.workbook, worksheet, 
            f'月度汇总!A4:E{3 + len(df)}',
            3 + len(df)
        )
        
        # 插入图表
        worksheet.insert_chart(f'A{chart_row}', chart, {'x_offset': 10, 'y_offset': 10})
    
    def _create_buyer_sheet(self, df: pd.DataFrame):
        """创建购买方TOP10工作表"""
        if df.empty:
            worksheet = self.workbook.add_worksheet('购买方TOP10')
            worksheet.write('A1', '暂无数据', self.formats['text_left'])
            return
        
        worksheet = self.workbook.add_worksheet('购买方TOP10')
        
        # 标题
        worksheet.merge_range('A1:E1', f'购买方金额TOP{len(df)}排名', self.formats['title'])
        worksheet.set_row(0, 35)
        
        # 写入数据
        self._write_dataframe(worksheet, df, start_row=2, has_total=False)
        
        # 创建图表
        actual_count = len(df)
        chart_row = 4 + actual_count
        chart = self._create_buyer_chart(
            self.workbook, worksheet,
            f'购买方TOP10!A4:E{3 + actual_count}',
            actual_count,
            actual_count
        )
        
        # 插入图表
        worksheet.insert_chart(f'A{chart_row}', chart, {'x_offset': 10, 'y_offset': 10})
    
    def _create_invoice_type_sheet(self, df: pd.DataFrame):
        """创建发票类型汇总工作表"""
        if df.empty:
            worksheet = self.workbook.add_worksheet('发票类型')
            worksheet.write('A1', '暂无数据', self.formats['text_left'])
            return
        
        worksheet = self.workbook.add_worksheet('发票类型')
        
        # 标题
        worksheet.merge_range('A1:D1', '发票类型金额占比', self.formats['title'])
        worksheet.set_row(0, 35)
        
        # 写入数据
        self._write_dataframe(worksheet, df, start_row=2, has_total=True)
        
        # 创建图表（有合计行，所以位置需要调整）
        actual_count = len(df)
        chart_row = 6 + actual_count
        chart = self._create_invoice_type_chart(
            self.workbook, worksheet,
            f'发票类型!A4:D{3 + actual_count}',
            actual_count
        )
        
        # 插入图表
        worksheet.insert_chart(f'A{chart_row}', chart, {'x_offset': 10, 'y_offset': 10})
    
    def _create_raw_data_sheet(self, raw_data: pd.DataFrame = None):
        """创建原始数据工作表"""
        if raw_data is None or raw_data.empty:
            return
        
        worksheet = self.workbook.add_worksheet('原始数据')
        
        # 标题
        worksheet.merge_range('A1:J1', '原始发票数据', self.formats['title'])
        worksheet.set_row(0, 35)
        
        # 选择要显示的列
        display_cols = ['发票号码', '发票日期', '购买方名称', '销售方名称', 
                        '发票类型', '不含税金额', '税额', '价税合计']
        available_cols = [col for col in display_cols if col in raw_data.columns]
        
        if not available_cols:
            worksheet.write('A3', '原始数据格式不支持', self.formats['text_left'])
            return
        
        df = raw_data[available_cols].copy()
        
        # 格式化日期
        if '发票日期' in df.columns:
            df['发票日期'] = df['发票日期'].dt.strftime('%Y-%m-%d')
        
        # 写入数据
        self._write_dataframe(worksheet, df, start_row=2, has_total=True)
        
        # 冻结窗格
        worksheet.freeze_panes(3, 0)
