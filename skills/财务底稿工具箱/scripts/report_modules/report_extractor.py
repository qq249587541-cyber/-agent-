# -*- coding: utf-8 -*-
"""
报表取数模块
从各公司财务报表中提取数据并标准化
"""
import re
import pandas as pd
from pathlib import Path
from typing import List, Dict, Tuple, Optional
from dataclasses import dataclass


@dataclass
class ReportConfig:
    """报表配置"""
    company_name: str
    report_folder: Path
    report_name: str
    sheet_name: str
    start_row: int  # 数据起始行（1-based）
    start_col: int  # 数据起始列（1-based）


class ReportExtractor:
    """报表取数器"""
    
    # 序号模式：一、二、三、（一）（二）（三）、1. 2. 3. 等
    SERIAL_NUMBER_PATTERN = re.compile(r'^[一二三四五六七八九十零〇\(\)（）\d]+[、.．]')
    
    # 括号模式：(xxx) 或 （xxx）
    PARENTHESIS_PATTERN = re.compile(r'[（\(].*?[）\)]')
    
    # 需要移除的前缀
    PREFIXES_TO_REMOVE = ['+', '-', '加', '减']
    
    def __init__(self):
        self.report_data_list: List[pd.DataFrame] = []
        self.success_companies: List[str] = []
        self.failed_companies: List[Dict] = []
    
    def read_base_config(self, config_file: Path) -> List[ReportConfig]:
        """
        读取基础工作表配置
        
        预期Excel格式：
        列A: 公司名称
        列B: 报表路径（文件夹）
        列C: 报表文件名
        列D: 工作表名称
        列E: 数据起始行
        列F: 数据起始列
        """
        df = pd.read_excel(config_file, header=0)
        
        configs = []
        for _, row in df.iterrows():
            try:
                config = ReportConfig(
                    company_name=str(row.iloc[0]).strip(),
                    report_folder=Path(str(row.iloc[1]).strip()),
                    report_name=str(row.iloc[2]).strip(),
                    sheet_name=str(row.iloc[3]).strip() if pd.notna(row.iloc[3]) else 'Sheet1',
                    start_row=int(row.iloc[4]) if pd.notna(row.iloc[4]) else 1,
                    start_col=int(row.iloc[5]) if pd.notna(row.iloc[5]) else 1
                )
                configs.append(config)
            except Exception as e:
                print(f"  警告: 配置行解析失败 - {e}")
        
        return configs
    
    def extract_report_data(self, config: ReportConfig) -> Optional[pd.DataFrame]:
        """
        提取单个报表数据
        
        Returns:
            DataFrame with columns: [公司名称, 报表科目名称, 金额]
        """
        file_path = config.report_folder / config.report_name
        
        if not file_path.exists():
            self.failed_companies.append({
                'name': config.company_name,
                'reason': f'文件不存在: {file_path}'
            })
            return None
        
        try:
            # 读取指定工作表
            df = pd.read_excel(file_path, sheet_name=config.sheet_name, header=None)
            
            # 提取数据（从指定行开始）
            data_start_idx = config.start_row - 1  # 转换为0-based
            
            # 假设第一列是科目名称，第二列是金额
            subject_col_idx = config.start_col - 1
            amount_col_idx = config.start_col
            
            # 提取有效数据行
            data = []
            for idx in range(data_start_idx, len(df)):
                row = df.iloc[idx]
                
                # 获取科目名称
                subject = row.iloc[subject_col_idx] if subject_col_idx < len(row) else None
                if pd.isna(subject):
                    continue
                subject = str(subject).strip()
                if not subject or subject in ['科目', '项目名称', '合计', '小计']:
                    continue
                
                # 获取金额
                amount = row.iloc[amount_col_idx] if amount_col_idx < len(row) else 0
                try:
                    amount = float(amount) if pd.notna(amount) else 0
                except:
                    amount = 0
                
                data.append({
                    '公司名称': config.company_name,
                    '报表科目名称': subject,
                    '金额': amount
                })
            
            result_df = pd.DataFrame(data)
            
            # 清洗数据
            result_df = self._clean_report_data(result_df)
            
            self.success_companies.append(config.company_name)
            return result_df
            
        except Exception as e:
            self.failed_companies.append({
                'name': config.company_name,
                'reason': f'读取失败: {str(e)}'
            })
            return None
    
    def _clean_report_data(self, df: pd.DataFrame) -> pd.DataFrame:
        """清洗报表数据"""
        df = df.copy()
        
        # 清洗科目名称
        df['报表科目名称'] = df['报表科目名称'].apply(self._clean_subject_name)
        
        # 删除清洗后为空的行
        df = df[df['报表科目名称'].str.strip() != '']
        
        return df.reset_index(drop=True)
    
    def _clean_subject_name(self, subject: str) -> str:
        """清洗单个科目名称"""
        if pd.isna(subject) or not isinstance(subject, str):
            return ""
        
        subject = subject.strip()
        
        # 1. 删除序号前缀
        subject = self.SERIAL_NUMBER_PATTERN.sub('', subject)
        
        # 2. 删除括号及内容
        subject = self.PARENTHESIS_PATTERN.sub('', subject)
        
        # 3. 删除加减前缀
        for prefix in self.PREFIXES_TO_REMOVE:
            if subject.startswith(prefix):
                subject = subject[len(prefix):]
                break
        
        # 4. 去除首尾空格
        subject = subject.strip()
        
        return subject
    
    def consolidate_reports(self) -> pd.DataFrame:
        """汇总所有公司报表数据"""
        if not self.report_data_list:
            return pd.DataFrame()
        
        consolidated = pd.concat(self.report_data_list, ignore_index=True)
        return consolidated
    
    def extract_all(self, config_file: Path) -> Tuple[pd.DataFrame, dict]:
        """
        批量提取所有公司报表
        
        Returns:
            (汇总DataFrame, 统计信息dict)
        """
        # 读取配置
        configs = self.read_base_config(config_file)
        
        # 逐个提取
        for config in configs:
            print(f"  处理: {config.company_name}")
            df = self.extract_report_data(config)
            if df is not None:
                self.report_data_list.append(df)
        
        # 汇总
        consolidated = self.consolidate_reports()
        
        # 统计信息
        stats = {
            'total_companies': len(configs),
            'success': len(self.success_companies),
            'failed': len(self.failed_companies),
            'success_list': self.success_companies,
            'failed_list': self.failed_companies
        }
        
        return consolidated, stats
