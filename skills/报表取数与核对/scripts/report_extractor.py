# -*- coding: utf-8 -*-
"""
报表取数模块
从各公司财务报表中提取数据并标准化

配置表格式（严格遵循excel_handler.py）：
| 路径信息 | 报表名称 | 报表工作表名称 | 公司全称 | 报表科目开始位置 | 报表科目结束位置 | 报表科目金额开始位置 | 报表科目金额结束位置 |
|---------|---------|---------------|---------|-----------------|-----------------|---------------------|---------------------|
| D:\\数据\\腾益 | 资产负债表.xlsx | Sheet1 | 北京腾益 | A4 | A50 | B4 | D50 |
"""
import re
import pandas as pd
from pathlib import Path
from typing import List, Dict, Optional, Any
from dataclasses import dataclass
import openpyxl
from openpyxl.utils import column_index_from_string


# 配置表列名（与config.py保持一致）
COL_PATH_INFO = "路径信息"
COL_REPORT_NAME = "报表名称"
COL_REPORT_SHEET_NAME = "报表工作表名称"
COL_COMPANY_FULL_NAME = "公司全称"
COL_START_ROW = "报表科目开始位置"
COL_END_ROW = "报表科目结束位置"
COL_START_COL = "报表科目金额开始位置"
COL_END_COL = "报表科目金额结束位置"
BASE_CONFIG_SHEET = "基础取数原则表"


def parse_cell_reference(cell_ref: str) -> Dict[str, int]:
    """
    解析单元格引用（如 'A4', 'B141', 'AA10'）为行号和列号
    
    Args:
        cell_ref: 单元格引用字符串，如 'A4', 'B141'
    
    Returns:
        {'row': 行号, 'col': 列号}
    """
    if pd.isna(cell_ref) or not isinstance(cell_ref, str):
        raise ValueError(f"无效的单元格引用: {cell_ref}")
    
    cell_ref = cell_ref.strip().upper()
    
    # 匹配列字母和行数字
    match = re.match(r'^([A-Z]+)(\d+)$', cell_ref)
    if not match:
        # 尝试直接解析为整数（兼容纯数字格式）
        try:
            return {'row': int(cell_ref), 'col': 1}
        except ValueError:
            raise ValueError(f"无效的单元格引用格式: {cell_ref}，应为如 'A4', 'B141' 的格式")
    
    col_letters, row_number = match.groups()
    
    try:
        col_number = column_index_from_string(col_letters)
        row_number = int(row_number)
    except Exception as e:
        raise ValueError(f"解析单元格引用失败: {cell_ref}, 错误: {e}")
    
    return {'row': row_number, 'col': col_number}


@dataclass
class ReportConfig:
    """报表配置"""
    company_name: str
    report_folder: Path
    report_name: str
    sheet_name: str
    start_row: int  # 报表科目开始行
    end_row: int    # 报表科目结束行
    subject_col: int  # 报表科目所在列
    start_col: int  # 金额开始列
    end_col: int    # 金额结束列


class ReportExtractor:
    """报表取数器"""
    
    # 序号模式：一、二、三、（一）（二）（三）、1. 2. 3. 等
    SERIAL_NUMBER_PATTERN = re.compile(r'^[一二三四五六七八九十零〇\(\)（）\d]+[、.．]')
    
    # 括号模式：(xxx) 或 （xxx）
    PARENTHESIS_PATTERN = re.compile(r'[（\(].*?[）\)]')
    
    # 需要移除的前缀
    PREFIXES_TO_REMOVE = ['+', '-', '加', '减']
    
    # 所有标点符号（包括中文和英文标点）
    PUNCTUATION_PATTERN = re.compile(r'[^\w\u4e00-\u9fff]')  # 只保留字母、数字、中文
    
    def __init__(self):
        self.report_data_list: List[pd.DataFrame] = []
        self.success_companies: List[str] = []
        self.failed_companies: List[Dict] = []
    
    def read_base_config(self, config_file: Path) -> List[ReportConfig]:
        """
        读取基础取数原则表配置（与excel_handler.py保持一致）
        
        Args:
            config_file: 基础取数原则表文件路径
            
        Returns:
            ReportConfig列表
        """
        try:
            # 读取指定工作表
            df = pd.read_excel(config_file, sheet_name=BASE_CONFIG_SHEET, header=0, index_col=None)
        except Exception as e:
            raise ValueError(f"读取《{BASE_CONFIG_SHEET}》失败: {e}")
        
        # 调试输出
        print(f"读取到的列名: {df.columns.tolist()}")
        print(f"数据形状: {df.shape}")
        
        # 检查必要列
        required_cols = [COL_PATH_INFO, COL_REPORT_NAME]
        missing_cols = [col for col in required_cols if col not in df.columns]
        if missing_cols:
            raise ValueError(f"基础取数原则表缺少必要列: {missing_cols}")
        
        configs = []
        
        for idx, row in df.iterrows():
            # 跳过空行
            if pd.isna(row[COL_PATH_INFO]) or pd.notna(row[COL_REPORT_NAME]) == False:
                continue
            
            try:
                # 基础信息
                report_folder = str(row[COL_PATH_INFO]).strip()
                report_name = str(row[COL_REPORT_NAME]).strip()
                
                # 报表工作表名称
                if COL_REPORT_SHEET_NAME in df.columns and pd.notna(row[COL_REPORT_SHEET_NAME]):
                    sheet_name = str(row[COL_REPORT_SHEET_NAME]).strip()
                else:
                    sheet_name = None
                
                # 公司全称
                if COL_COMPANY_FULL_NAME in df.columns and pd.notna(row[COL_COMPANY_FULL_NAME]):
                    company_name = str(row[COL_COMPANY_FULL_NAME]).strip()
                else:
                    company_name = report_name
                
                # 定位参数（支持单元格格式如 A4、B141）
                # 报表科目开始位置
                if COL_START_ROW in df.columns and pd.notna(row[COL_START_ROW]):
                    start_cell = str(row[COL_START_ROW]).strip()
                    start_parsed = parse_cell_reference(start_cell)
                    start_row = start_parsed['row']
                    subject_col = start_parsed['col']
                else:
                    start_row = 1
                    subject_col = 1
                
                # 报表科目结束位置
                if COL_END_ROW in df.columns and pd.notna(row[COL_END_ROW]):
                    end_cell = str(row[COL_END_ROW]).strip()
                    end_parsed = parse_cell_reference(end_cell)
                    end_row = end_parsed['row']
                else:
                    end_row = 100
                
                # 报表科目金额开始位置
                if COL_START_COL in df.columns and pd.notna(row[COL_START_COL]):
                    start_amount_cell = str(row[COL_START_COL]).strip()
                    start_amount_parsed = parse_cell_reference(start_amount_cell)
                    start_col = start_amount_parsed['col']
                else:
                    start_col = subject_col + 1
                
                # 报表科目金额结束位置
                if COL_END_COL in df.columns and pd.notna(row[COL_END_COL]):
                    end_amount_cell = str(row[COL_END_COL]).strip()
                    end_amount_parsed = parse_cell_reference(end_amount_cell)
                    end_col = end_amount_parsed['col']
                else:
                    end_col = start_col
                
                config = ReportConfig(
                    company_name=company_name,
                    report_folder=Path(report_folder),
                    report_name=report_name,
                    sheet_name=sheet_name if sheet_name else 'Sheet1',
                    start_row=start_row,
                    end_row=end_row,
                    subject_col=subject_col,
                    start_col=start_col,
                    end_col=end_col
                )
                configs.append(config)
                
            except (ValueError, IndexError) as e:
                print(f"第 {idx+1} 行定位参数格式错误: {e}，跳过该行")
                continue
        
        if not configs:
            raise ValueError("未找到有效的配置行")
        
        print(f"成功读取 {len(configs)} 条配置")
        return configs
    
    def extract_report_data(self, config: ReportConfig) -> Optional[pd.DataFrame]:
        """
        提取单个报表数据（与excel_handler.py保持一致）
        
        Args:
            config: 报表配置
            
        Returns:
            DataFrame with columns: [公司名称, 报表科目, 金额]
        """
        file_path = config.report_folder / config.report_name
        
        if not file_path.exists():
            self.failed_companies.append({
                'name': config.company_name,
                'reason': f'文件不存在: {file_path}'
            })
            return None
        
        try:
            # 使用openpyxl读取
            wb = openpyxl.load_workbook(file_path, data_only=True)
            
            # 选择工作表
            if config.sheet_name and config.sheet_name in wb.sheetnames:
                ws = wb[config.sheet_name]
            else:
                if config.sheet_name and config.sheet_name not in wb.sheetnames:
                    print(f"工作表 '{config.sheet_name}' 不存在，使用活动工作表")
                ws = wb.active
            
            # 提取数据
            data = []
            for row_idx in range(config.start_row, config.end_row + 1):
                row_data = []
                for col_idx in range(config.subject_col, config.end_col + 1):
                    cell_value = ws.cell(row=row_idx, column=col_idx).value
                    row_data.append(cell_value)
                data.append(row_data)
            
            wb.close()
            
            # 转换为DataFrame
            # 第一列为科目名称，后续列为金额
            columns = ['报表科目'] + [f'金额_{i}' for i in range(1, config.end_col - config.subject_col + 1)]
            df = pd.DataFrame(data, columns=columns)
            
            # 清洗数据
            df = self._clean_report_data(df, config.company_name)
            
            return df
            
        except Exception as e:
            self.failed_companies.append({
                'name': config.company_name,
                'reason': f'提取失败: {e}'
            })
            return None
    
    def _clean_report_data(self, df: pd.DataFrame, company_name: str) -> pd.DataFrame:
        """
        清洗报表数据
        
        Args:
            df: 原始报表DataFrame
            company_name: 公司名称
            
        Returns:
            清洗后的DataFrame，列: [公司名称, 报表科目, 金额]
        """
        if df.empty:
            return df
        
        # 复制数据
        df = df.copy()
        
        # 假设第一列是科目名称，后续列是金额
        subject_col = df.columns[0]
        amount_cols = df.columns[1:]
        
        # 删除科目名称为空的行
        df = df[df[subject_col].notna()]
        df = df[df[subject_col].astype(str).str.strip() != '']
        
        # 清洗科目名称
        df[subject_col] = df[subject_col].apply(self._clean_subject_name)
        
        # 再次删除清洗后科目名称为空的行
        df = df[df[subject_col] != '']
        
        # 金额列求和
        if len(amount_cols) > 0:
            # 将所有金额列转换为数值
            for col in amount_cols:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
            df['金额'] = df[amount_cols].sum(axis=1)
        else:
            df['金额'] = 0
        
        # 删除金额为0的行（绝对值小于0.01视为0）
        df = df[abs(df['金额']) >= 0.01]
        
        # 只保留需要的列
        df = df[[subject_col, '金额']].copy()
        df.columns = ['报表科目', '金额']
        
        # 添加公司名称列
        df.insert(0, '公司名称', company_name)
        
        return df
    
    def _clean_subject_name(self, name: str) -> str:
        """清洗单个科目名称"""
        if pd.isna(name):
            return ''
        
        name = str(name).strip()
        
        # 1. 去除序号前缀：一、二、三、1. 2. 3. 等
        name = self.SERIAL_NUMBER_PATTERN.sub('', name)
        
        # 2. 去除括号内容：(xxx)、（xxx）
        name = self.PARENTHESIS_PATTERN.sub('', name)
        
        # 3. 去除加减前缀：+、-、加、减
        for prefix in self.PREFIXES_TO_REMOVE:
            if name.startswith(prefix):
                name = name[len(prefix):].strip()
                break
        
        # 4. 去除所有标点符号（包括：、，。；：！？"'（）【】《》等）
        name = self.PUNCTUATION_PATTERN.sub('', name)
        
        return name.strip()
    
    def extract_all(self, config_file: Path) -> tuple:
        """
        批量提取所有公司报表数据
        
        Args:
            config_file: 基础取数原则表文件路径
            
        Returns:
            (report_df, stats)
            - report_df: 整合后的报表数据
            - stats: 统计信息字典
        """
        # 1. 读取配置
        configs = self.read_base_config(config_file)
        
        # 2. 逐个提取
        all_data = []
        for config in configs:
            df = self.extract_report_data(config)
            if df is not None and not df.empty:
                all_data.append(df)
                self.success_companies.append(config.company_name)
        
        # 3. 整合数据
        if all_data:
            report_df = pd.concat(all_data, ignore_index=True)
        else:
            report_df = pd.DataFrame()
        
        # 4. 统计
        stats = {
            'total_companies': len(configs),
            'success': len(self.success_companies),
            'failed': len(self.failed_companies),
            'success_list': self.success_companies,
            'failed_list': self.failed_companies
        }
        
        return report_df, stats
