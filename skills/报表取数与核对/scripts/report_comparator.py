# -*- coding: utf-8 -*-
"""
报表核对模块
将报表数据与科目余额表进行对比
"""
import pandas as pd
from pathlib import Path
from typing import Tuple, Optional
from dataclasses import dataclass


@dataclass
class ComparisonResult:
    """对比结果"""
    report_amount: float
    balance_amount: float
    difference: float
    status: str  # '一致', '有差异'


class ReportComparator:
    """报表与科目余额表对比器"""
    
    def __init__(self, tolerance: float = 0.01):
        """
        Args:
            tolerance: 金额容差，小于此值视为一致
        """
        self.tolerance = tolerance
    
    def group_balance_by_subject(self, balance_df: pd.DataFrame) -> pd.DataFrame:
        """
        按报表科目名称分组汇总科目余额表
        
        Args:
            balance_df: 清洗后的科目余额表，应包含 '匹配报表科目名称' 列
        
        Returns:
            分组汇总后的DataFrame
        """
        # 查找金额列
        amount_cols = []
        for col in balance_df.columns:
            col_str = str(col).lower()
            if any(keyword in col_str for keyword in ['金额', '余额', '本期', '发生', '借方', '贷方']):
                amount_cols.append(col)
        
        if not amount_cols:
            # 默认使用后4列
            amount_cols = list(balance_df.columns[-4:])
        
        # 确保金额列为数值类型
        for col in amount_cols:
            balance_df[col] = pd.to_numeric(balance_df[col], errors='coerce').fillna(0)
        
        # 按匹配报表科目名称分组汇总
        if '匹配报表科目名称' not in balance_df.columns:
            # 尝试其他可能的列名
            subject_col = None
            for col in balance_df.columns:
                if '科目' in str(col) and '名称' in str(col):
                    subject_col = col
                    break
            if subject_col is None:
                raise ValueError("未找到科目名称列")
            balance_df = balance_df.rename(columns={subject_col: '匹配报表科目名称'})
        
        # 分组汇总
        grouped = balance_df.groupby('匹配报表科目名称')[amount_cols].sum().reset_index()
        
        # 计算期末余额（如果没有的话）
        if '期末余额' not in grouped.columns:
            # 尝试从其他列计算
            if '期初余额' in grouped.columns and '借方金额' in grouped.columns and '贷方金额' in grouped.columns:
                grouped['期末余额'] = grouped['期初余额'] + grouped['借方金额'] - grouped['贷方金额']
        
        return grouped
    
    def compare_company(self, report_df: pd.DataFrame, 
                       balance_df: pd.DataFrame,
                       company_name: str) -> pd.DataFrame:
        """
        对比单个公司的报表与余额表
        
        Args:
            report_df: 报表数据（已汇总所有公司）
            balance_df: 科目余额表（已分组汇总）
            company_name: 公司名称
        
        Returns:
            对比结果DataFrame
        """
        # 筛选该公司报表数据
        company_report = report_df[report_df['公司名称'] == company_name].copy()
        
        if company_report.empty:
            return pd.DataFrame()
        
        # 重命名报表列
        company_report = company_report.rename(columns={'金额': '报表金额'})
        
        # 合并对比
        merged = pd.merge(
            company_report[['报表科目名称', '报表金额']],
            balance_df[['匹配报表科目名称', '期末余额']],
            left_on='报表科目名称',
            right_on='匹配报表科目名称',
            how='outer'
        )
        
        # 填充缺失值
        merged['报表金额'] = merged['报表金额'].fillna(0)
        merged['期末余额'] = merged['期末余额'].fillna(0)
        
        # 计算差异
        merged['差异'] = merged['报表金额'] - merged['期末余额']
        
        # 判断状态
        merged['核对状态'] = merged['差异'].apply(
            lambda x: '一致' if abs(x) <= self.tolerance else '有差异'
        )
        
        # 添加公司名称
        merged['公司名称'] = company_name
        
        # 选择输出列
        result = merged[[
            '公司名称',
            '报表科目名称',
            '报表金额',
            '期末余额',
            '差异',
            '核对状态'
        ]].copy()
        
        return result
    
    def compare_all(self, report_df: pd.DataFrame, 
                   balance_df: pd.DataFrame,
                   company_list: list) -> pd.DataFrame:
        """
        对比所有公司
        
        Args:
            report_df: 报表数据
            balance_df: 科目余额表（原始）
            company_list: 公司名称列表
        
        Returns:
            所有公司的对比结果
        """
        # 先汇总余额表
        balance_grouped = self.group_balance_by_subject(balance_df)
        
        all_results = []
        for company in company_list:
            print(f"  核对: {company}")
            result = self.compare_company(report_df, balance_grouped, company)
            if not result.empty:
                all_results.append(result)
        
        if not all_results:
            return pd.DataFrame()
        
        return pd.concat(all_results, ignore_index=True)
    
    def generate_summary(self, comparison_df: pd.DataFrame) -> dict:
        """生成对比汇总统计"""
        total = len(comparison_df)
        consistent = len(comparison_df[comparison_df['核对状态'] == '一致'])
        different = total - consistent
        
        # 按公司统计
        company_stats = {}
        for company in comparison_df['公司名称'].unique():
            company_df = comparison_df[comparison_df['公司名称'] == company]
            company_total = len(company_df)
            company_consistent = len(company_df[company_df['核对状态'] == '一致'])
            company_stats[company] = {
                'total': company_total,
                'consistent': company_consistent,
                'different': company_total - company_consistent
            }
        
        return {
            'total_items': total,
            'consistent': consistent,
            'different': different,
            'consistency_rate': consistent / total * 100 if total > 0 else 0,
            'company_stats': company_stats
        }
    
    def highlight_differences(self, comparison_df: pd.DataFrame) -> pd.DataFrame:
        """
        标记差异行（用于Excel输出时的高亮）
        返回带标记的DataFrame
        """
        df = comparison_df.copy()
        df['需关注'] = df['核对状态'].apply(lambda x: '是' if x == '有差异' else '')
        return df
