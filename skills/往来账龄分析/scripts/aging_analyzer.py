"""
往来科目账龄分析模块 - FIFO账龄自动计算（整合版）
支持单文件多工作表模式 + 智能字段识别 + 6档/4档账龄

特性：
- 资产类科目：6档账龄（1年以内、1-2年、2-3年、3-4年、4-5年、5年以上）
- 负债类科目：4档账龄（1年以内、1-2年、2-3年、3年以上）
- 自动表头识别
- GUI图形界面
- 文件夹批量处理
"""
import pandas as pd
from typing import List, Dict, NamedTuple, Optional, Tuple, Set
import logging
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from enum import Enum

logger = logging.getLogger(__name__)

# ============ 配置常量 ============

class SubjectCategory(Enum):
    """科目分类"""
    ASSET = "asset"
    LIABILITY = "liability"


# 往来科目词典配置
INTERCOURSE_SUBJECTS = {
    # 资产类往来科目（借方增加，贷方减少）
    '应收账款': {'category': SubjectCategory.ASSET, 'keywords': ['应收', '应收账款'], 'aging_4grade': False},
    '其他应收款': {'category': SubjectCategory.ASSET, 'keywords': ['其他应收', '其他应收款'], 'aging_4grade': False},
    '预付账款': {'category': SubjectCategory.ASSET, 'keywords': ['预付', '预付账款', '预付款'], 'aging_4grade': True},  # 预付账款用4档
    # 负债类往来科目（贷方增加，借方减少）
    '应付账款': {'category': SubjectCategory.LIABILITY, 'keywords': ['应付', '应付账款', '应付款'], 'aging_4grade': True},
    '预收账款': {'category': SubjectCategory.LIABILITY, 'keywords': ['预收', '预收账款'], 'aging_4grade': True},
    '合同负债': {'category': SubjectCategory.LIABILITY, 'keywords': ['合同负债'], 'aging_4grade': True},
    '其他应付款': {'category': SubjectCategory.LIABILITY, 'keywords': ['其他应付', '其他应付款'], 'aging_4grade': True},
}

# 表头识别必需的字段及其变体（支持模糊匹配）
REQUIRED_HEADER_FIELDS = {
    '账户名称': ['账户名称', '客户名称', '供应商名称', '单位名称', '往来单位', '名称'],
    '期初余额': ['期初余额', '期初数', '年初余额', '期初'],
    '借方发生额': ['借方发生额', '借方金额', '借方', '本期借方'],
    '贷方发生额': ['贷方发生额', '贷方金额', '贷方', '本期贷方'],
    '期末余额': ['期末余额', '期末数', '年末余额', '期末', '余额'],
}

# 上年工作簿账龄字段及其变体（支持6档和4档）
LAST_YEAR_AGE_FIELDS = {
    'age_1y': ['审定1年以内', '1年以内', '1年内', '一年以内', '一年内'],
    'age_1_2y': ['审定1-2年', '1-2年', '1年至2年', '一年至两年'],
    'age_2_3y': ['审定2-3年', '2-3年', '2年至3年', '两年至三年'],
    'age_3_4y': ['审定3-4年', '3-4年', '3年至4年'],
    'age_4_5y': ['审定4-5年', '4-5年', '4年至5年'],
    'age_5y_plus': ['审定5年以上', '5年以上', '五年以上'],
    'age_3y_plus': ['审定3年以上', '3年以上', '三年以上'],
}

# 本年工作簿输出账龄字段 - 资产类6档
ASSET_AGE_FIELDS = {
    'age_1y': '1年以内',
    'age_1_2y': '1-2年',
    'age_2_3y': '2-3年',
    'age_3_4y': '3-4年',
    'age_4_5y': '4-5年',
    'age_5y_plus': '5年以上',
}

# 本年工作簿输出账龄字段 - 负债类4档
LIABILITY_AGE_FIELDS = {
    'age_1y': '1年以内',
    'age_1_2y': '1-2年',
    'age_2_3y': '2-3年',
    'age_3y_plus': '3年以上',
}

# 账龄字段列表
ASSET_AGING_FIELDS = ['age_1y', 'age_1_2y', 'age_2_3y', 'age_3_4y', 'age_4_5y', 'age_5y_plus']
LIABILITY_AGING_FIELDS = ['age_1y', 'age_1_2y', 'age_2_3y', 'age_3y_plus']


# ============ 数据类 ============

class AgingResult(NamedTuple):
    """账龄计算结果 - 支持6档（资产类使用全部，负债类使用后4项）"""
    account_name: str
    account_code2: Optional[str]
    age_1y: float
    age_1_2y: float
    age_2_3y: float
    age_3_4y: float      # 资产类使用
    age_4_5y: float      # 资产类使用
    age_5y_plus: float   # 资产类使用
    age_3y_plus: float   # 负债类使用
    category: str        # 'asset' 或 'liability'


class SubjectDataSource:
    """往来科目数据源（支持单文件多工作表或双文件模式）"""
    def __init__(self, subject_name: str, category: str, aging_4grade: bool = True):
        self.subject_name = subject_name
        self.category = category
        self.aging_4grade = aging_4grade  # 是否使用4档账龄（True=4档，False=6档）
        self.company_name: Optional[str] = None  # 公司名称
        self.file_path: Optional[Path] = None
        self.current_year_sheet: Optional[str] = None
        self.last_year_sheet: Optional[str] = None
        self.current_year_file: Optional[Path] = None
        self.last_year_file: Optional[Path] = None
    
    def is_complete(self) -> bool:
        """检查数据是否完整"""
        if self.file_path and self.current_year_sheet and self.last_year_sheet:
            return True
        if self.current_year_file and self.last_year_file:
            return True
        return False
    
    def get_current_source(self) -> Tuple[Path, Optional[str]]:
        """获取本年数据源"""
        if self.current_year_file:
            return self.current_year_file, None
        return self.file_path, self.current_year_sheet
    
    def get_last_source(self) -> Tuple[Path, Optional[str]]:
        """获取上年数据源"""
        if self.last_year_file:
            return self.last_year_file, None
        return self.file_path, self.last_year_sheet


# ============ 核心分析引擎 ============

class AgingAnalyzerEngine:
    """账龄分析引擎 - 支持6档/4档账龄"""
    
    def __init__(self, log_callback=None):
        self.log_callback = log_callback
        self.errors: List[str] = []
        self.header_field_map: Dict[str, str] = {}
    
    def log(self, message: str, level: str = "INFO"):
        """记录日志"""
        if level == "ERROR":
            logger.error(message)
            self.errors.append(message)
        else:
            logger.info(message)
        if self.log_callback:
            self.log_callback(message, level)
    
    def recognize_subject(self, filename: str) -> Optional[Tuple[str, str, bool]]:
        """识别文件名中的往来科目，返回 (科目名, 分类, 是否4档账龄)"""
        for subject_name, config in INTERCOURSE_SUBJECTS.items():
            for keyword in config['keywords']:
                if keyword in filename:
                    aging_4grade = config.get('aging_4grade', True)
                    return (subject_name, config['category'].value, aging_4grade)
        return None
    
    def is_current_year_sheet(self, sheet_name: str) -> bool:
        """判断工作表名是否为"本年" """
        current_indicators = ['本年', '当年', '本期', '期末']
        sheet_lower = sheet_name.lower()
        for indicator in current_indicators:
            if indicator in sheet_lower:
                return True
        return False
    
    def is_last_year_sheet(self, sheet_name: str) -> bool:
        """判断工作表名是否为"上年" """
        last_indicators = ['上年', '去年', '上期', '期初']
        sheet_lower = sheet_name.lower()
        for indicator in last_indicators:
            if indicator in sheet_lower:
                return True
        return False
    
    def find_header_row_and_map(self, file_path: Path, sheet_name: str, is_last_year: bool = False) -> Tuple[int, Dict[str, str]]:
        """
        逐行扫描工作表，找到包含必需字段的表头行，并返回字段映射
        
        Args:
            file_path: Excel文件路径
            sheet_name: 工作表名
            is_last_year: 是否为上年工作表（字段要求不同）
        
        Returns:
            (表头行号, 字段映射字典) 或 (-1, {})
        """
        try:
            wb = load_workbook(file_path, data_only=True, read_only=True)
            ws = wb[sheet_name]
            
            max_scan_rows = min(50, ws.max_row)
            
            for row_idx in range(1, max_scan_rows + 1):
                row_values = []
                col_map = {}
                
                for col_idx in range(1, min(ws.max_column + 1, 30)):
                    cell_value = ws.cell(row=row_idx, column=col_idx).value
                    if cell_value:
                        str_value = str(cell_value).strip()
                        row_values.append(str_value)
                        col_map[col_idx] = str_value
                
                field_mapping = {}
                found_count = 0
                
                if is_last_year:
                    # 上年表需要：账户名称 + 账龄字段
                    required_fields = {'账户名称': REQUIRED_HEADER_FIELDS['账户名称']}
                    # 添加所有可能的账龄字段
                    for key, variants in LAST_YEAR_AGE_FIELDS.items():
                        required_fields[key] = variants
                else:
                    required_fields = REQUIRED_HEADER_FIELDS
                
                for standard_name, variants in required_fields.items():
                    for col_idx, cell_value in col_map.items():
                        cell_lower = cell_value.lower().replace(' ', '').replace('\n', '')
                        for variant in variants:
                            if variant.lower().replace(' ', '') in cell_lower:
                                field_mapping[standard_name] = cell_value
                                found_count += 1
                                break
                        if standard_name in field_mapping:
                            break
                
                # 检查是否找到关键字段
                has_account = '账户名称' in field_mapping
                has_aging = any(k in field_mapping for k in LAST_YEAR_AGE_FIELDS.keys())
                
                if is_last_year:
                    # 上年表：需要账户名称 + 至少一个账龄字段
                    if has_account and has_aging:
                        self.log(f"表头行定位成功: 第{row_idx}行, 字段映射: {field_mapping}")
                        wb.close()
                        return row_idx - 1, field_mapping
                else:
                    # 本年表：需要基本字段
                    required_count = len(REQUIRED_HEADER_FIELDS)
                    if found_count >= required_count:
                        self.log(f"表头行定位成功: 第{row_idx}行, 字段映射: {field_mapping}")
                        wb.close()
                        return row_idx - 1, field_mapping
            
            wb.close()
            self.log(f"未找到完整表头行，已扫描{max_scan_rows}行", "WARNING")
            return -1, {}
            
        except Exception as e:
            self.log(f"查找表头行失败: {e}", "ERROR")
            return -1, {}
    
    def scan_and_pair_files(self, folder_path: Path) -> Dict[str, SubjectDataSource]:
        """扫描文件夹并配对文件（递归扫描子文件夹）"""
        self.log(f"开始扫描文件夹: {folder_path}")
        
        excel_files = []
        for ext in ['*.xlsx', '*.xls', '*.xlsm']:
            # 使用 rglob 递归扫描所有子文件夹
            excel_files.extend(folder_path.rglob(ext))
        
        excel_files = [f for f in excel_files 
                      if not f.name.startswith('~$') 
                      and not f.name.startswith('.')]
        
        self.log(f"找到 {len(excel_files)} 个Excel文件")
        
        single_file_sources: Dict[str, SubjectDataSource] = {}
        
        for file_path in excel_files:
            filename = file_path.name
            subject_info = self.recognize_subject(filename)
            
            if not subject_info:
                self.log(f"跳过（未识别科目）: {filename}")
                continue
            
            subject_name, category, aging_4grade = subject_info
            
            try:
                xl_file = pd.ExcelFile(file_path)
                sheet_names = xl_file.sheet_names
                
                current_sheet = None
                last_sheet = None
                
                for sheet_name in sheet_names:
                    if self.is_current_year_sheet(sheet_name):
                        current_sheet = sheet_name
                    elif self.is_last_year_sheet(sheet_name):
                        last_sheet = sheet_name
                
                if current_sheet and last_sheet:
                    # 使用 公司名+科目名 作为唯一标识，支持多公司
                    company_name = file_path.parent.name  # 文件夹名作为公司名
                    unique_key = f"{company_name}_{subject_name}"
                    
                    if unique_key not in single_file_sources:
                        source = SubjectDataSource(subject_name, category, aging_4grade)
                        source.file_path = file_path
                        source.current_year_sheet = current_sheet
                        source.last_year_sheet = last_sheet
                        source.company_name = company_name  # 记录公司名
                        single_file_sources[unique_key] = source
                        self.log(f"✓ 单文件模式: {filename} -> {company_name}/{subject_name}")
                    else:
                        self.log(f"警告: {unique_key} 已存在，跳过", "WARNING")
                        
            except Exception as e:
                self.log(f"读取失败: {filename}, {e}", "WARNING")
        
        self.log(f"成功匹配: {len(single_file_sources)} 个科目")
        return single_file_sources
    
    def read_current_year_data(self, file_path: Path, sheet_name: Optional[str] = None) -> Optional[Tuple[pd.DataFrame, int, Dict[str, str]]]:
        """读取本年工作簿数据"""
        try:
            if sheet_name is None:
                xl_file = pd.ExcelFile(file_path)
                sheet_name = xl_file.sheetnames[0]
            
            self.log(f"读取本年数据: {file_path.name} [{sheet_name}]")
            
            header_row, field_map = self.find_header_row_and_map(file_path, sheet_name, is_last_year=False)
            if header_row < 0:
                return None
            
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=header_row)
            
            reverse_map = {v: k for k, v in field_map.items()}
            df = df.rename(columns=reverse_map)
            
            if '账户名称' in df.columns:
                df = df[df['账户名称'].notna()]
                df = df[~df['账户名称'].astype(str).str.contains('合计|小计|总计', na=False)]
            
            self.log(f"本年数据: {len(df)} 行")
            return df, header_row, field_map
            
        except Exception as e:
            self.log(f"读取本年文件失败: {e}", "ERROR")
            return None
    
    def read_last_year_aging(self, file_path: Path, sheet_name: Optional[str] = None, category: str = 'asset') -> Optional[Dict[str, Dict[str, float]]]:
        """
        读取上年工作簿账龄数据
        
        Args:
            file_path: Excel文件路径
            sheet_name: 工作表名
            category: 'asset' 或 'liability'，用于确定需要哪些账龄字段
        """
        try:
            if sheet_name is None:
                xl_file = pd.ExcelFile(file_path)
                sheet_name = xl_file.sheetnames[0]
            
            self.log(f"读取上年数据: {file_path.name} [{sheet_name}]")
            
            header_row, field_map = self.find_header_row_and_map(file_path, sheet_name, is_last_year=True)
            if header_row < 0:
                return None
            
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=header_row)
            
            aging_dict = {}
            
            for _, row in df.iterrows():
                account_col = field_map.get('账户名称', '账户名称')
                account = str(row.get(account_col, '')).strip()
                if not account or account in ['nan', 'None', '']:
                    continue
                if any(kw in account for kw in ['合计', '小计', '总计']):
                    continue
                
                aging = {}
                
                # 读取所有可能的账龄字段
                for key in LAST_YEAR_AGE_FIELDS.keys():
                    col_name = field_map.get(key)
                    if col_name:
                        value = row.get(col_name, 0) or 0
                        aging[key] = float(value) if pd.notna(value) else 0.0
                    else:
                        aging[key] = 0.0
                
                aging_dict[account] = aging
            
            self.log(f"上年账龄数据: {len(aging_dict)} 个账户")
            return aging_dict
            
        except Exception as e:
            self.log(f"读取上年文件失败: {e}", "ERROR")
            return None
    
    def safe_float(self, value, default=0):
        """安全转换为浮点数，处理Series和None"""
        if value is None or pd.isna(value):
            return default
        if isinstance(value, pd.Series):
            clean_values = value.dropna()
            if len(clean_values) > 0:
                try:
                    return float(clean_values.iloc[0])
                except:
                    return default
            return default
        try:
            return float(value)
        except (ValueError, TypeError):
            return default
    
    def calculate_fifo_aging(
        self,
        current_df: pd.DataFrame,
        last_year_aging: Dict[str, Dict[str, float]],
        category: str,
        aging_4grade: bool = None
    ) -> List[AgingResult]:
        """
        FIFO账龄计算 - 支持6档（资产类）和4档（负债类）
        
        Args:
            current_df: 本年数据DataFrame
            last_year_aging: 上年账龄字典 {账户名: {账龄字段: 金额}}
            category: 'asset' 或 'liability'
            aging_4grade: 是否使用4档账龄，None则根据category自动判断
        
        Returns:
            账龄结果列表
        """
        results = []
        
        # 如果未指定，根据category自动判断
        if aging_4grade is None:
            aging_4grade = (category != 'asset')
        
        self.log(f"开始FIFO计算，类别: {'资产类' if category == 'asset' else '负债类'}, 档数: {'4档' if aging_4grade else '6档'}")
        
        for idx, row in current_df.iterrows():
            try:
                row_dict = row.to_dict()
                
                account = str(row_dict.get('账户名称', '')).strip()
                if not account or account in ['nan', 'None', '', 'NaN']:
                    continue
                
                opening = self.safe_float(row_dict.get('期初余额'), 0)
                debit = self.safe_float(row_dict.get('借方发生额'), 0)
                credit = self.safe_float(row_dict.get('贷方发生额'), 0)
                closing = self.safe_float(row_dict.get('期末余额'), 0)
                
                # 调试输出（第一行）
                if idx == 0:
                    self.log(f"首行数据样例: 账户={account}, 期初={opening}, 借方={debit}, 贷方={credit}, 期末={closing}")
                
                # 科目代码2（如果有）
                account_code2 = None
                for col in current_df.columns:
                    if '科目代码2' in str(col) or '账户代码2' in str(col):
                        val = row.get(col)
                        if val is not None and not isinstance(val, pd.Series):
                            account_code2 = str(val).strip()
                        elif isinstance(val, pd.Series):
                            account_code2 = str(val.iloc[0]).strip() if len(val) > 0 else None
                        break
                
                # 获取上年账龄数据
                last_aging = last_year_aging.get(account, {})
                
                # 确定增减方向
                if category == 'asset':
                    increase = debit
                    decrease = credit
                else:
                    increase = credit
                    decrease = debit
                
                # 步骤1: 账龄前移
                if aging_4grade:
                    # 4档滚动（负债类、预付账款等）
                    rolled_1_2y = last_aging.get('age_1y', 0)
                    rolled_2_3y = last_aging.get('age_1_2y', 0)
                    rolled_3y_plus = last_aging.get('age_2_3y', 0) + last_aging.get('age_3y_plus', 0) + last_aging.get('age_3_4y', 0) + last_aging.get('age_4_5y', 0) + last_aging.get('age_5y_plus', 0)
                    rolled_3_4y = 0
                    rolled_4_5y = 0
                    rolled_5y_plus = 0
                else:
                    # 6档滚动（应收账款、其他应收款等资产类）
                    rolled_1_2y = last_aging.get('age_1y', 0)
                    rolled_2_3y = last_aging.get('age_1_2y', 0)
                    rolled_3_4y = last_aging.get('age_2_3y', 0)
                    rolled_4_5y = last_aging.get('age_3_4y', 0)
                    rolled_5y_plus = last_aging.get('age_4_5y', 0) + last_aging.get('age_5y_plus', 0) + last_aging.get('age_3y_plus', 0)
                    rolled_3y_plus = 0  # 6档不使用3年以上
                
                # 步骤2: FIFO冲减减少额（从旧到新）
                remaining_decrease = decrease
                
                if not aging_4grade:  # 6档（应收账款等）
                    # 资产类：先冲5年以上，再到1-2年
                    if remaining_decrease > 0 and rolled_5y_plus > 0:
                        deduct = min(remaining_decrease, rolled_5y_plus)
                        rolled_5y_plus -= deduct
                        remaining_decrease -= deduct
                    
                    if remaining_decrease > 0 and rolled_4_5y > 0:
                        deduct = min(remaining_decrease, rolled_4_5y)
                        rolled_4_5y -= deduct
                        remaining_decrease -= deduct
                    
                    if remaining_decrease > 0 and rolled_3_4y > 0:
                        deduct = min(remaining_decrease, rolled_3_4y)
                        rolled_3_4y -= deduct
                        remaining_decrease -= deduct
                    
                    if remaining_decrease > 0 and rolled_2_3y > 0:
                        deduct = min(remaining_decrease, rolled_2_3y)
                        rolled_2_3y -= deduct
                        remaining_decrease -= deduct
                    
                    if remaining_decrease > 0 and rolled_1_2y > 0:
                        deduct = min(remaining_decrease, rolled_1_2y)
                        rolled_1_2y -= deduct
                        remaining_decrease -= deduct
                else:
                    # 4档（应付账款、预付账款等）：先冲3年以上，再到1-2年
                    if remaining_decrease > 0 and rolled_3y_plus > 0:
                        deduct = min(remaining_decrease, rolled_3y_plus)
                        rolled_3y_plus -= deduct
                        remaining_decrease -= deduct
                    
                    if remaining_decrease > 0 and rolled_2_3y > 0:
                        deduct = min(remaining_decrease, rolled_2_3y)
                        rolled_2_3y -= deduct
                        remaining_decrease -= deduct
                    
                    if remaining_decrease > 0 and rolled_1_2y > 0:
                        deduct = min(remaining_decrease, rolled_1_2y)
                        rolled_1_2y -= deduct
                        remaining_decrease -= deduct
                
                # 步骤3: 分配增加额到1年以内
                new_1y = increase - remaining_decrease
                
                # 如果为负，重置（异常情况）
                if new_1y < 0:
                    new_1y = closing
                    rolled_1_2y = 0
                    rolled_2_3y = 0
                    if not aging_4grade:  # 6档
                        rolled_3_4y = 0
                        rolled_4_5y = 0
                        rolled_5y_plus = 0
                    else:  # 4档
                        rolled_3y_plus = 0
                
                # 步骤4: 计算期末账龄
                final_1y = new_1y
                final_1_2y = rolled_1_2y
                final_2_3y = rolled_2_3y
                
                if not aging_4grade:  # 6档（应收账款等）
                    final_3_4y = rolled_3_4y
                    final_4_5y = rolled_4_5y
                    final_5y_plus = rolled_5y_plus
                    final_3y_plus = 0
                else:  # 4档（应付账款、预付账款等）
                    final_3_4y = 0
                    final_4_5y = 0
                    final_5y_plus = 0
                    final_3y_plus = rolled_3y_plus
                
                # 处理负数余额情况
                # 对于负数余额（如应付账款的借方余额），统一放在1年以内
                if closing < 0:
                    final_1y = closing  # 负数余额直接放在1年以内
                    final_1_2y = 0
                    final_2_3y = 0
                    if category == 'asset':
                        final_3_4y = 0
                        final_4_5y = 0
                        final_5y_plus = 0
                    else:
                        final_3y_plus = 0
                else:
                    # 校验和调整（仅对正数余额）
                    if category == 'asset':
                        total_age = final_1y + final_1_2y + final_2_3y + final_3_4y + final_4_5y + final_5y_plus
                    else:
                        total_age = final_1y + final_1_2y + final_2_3y + final_3y_plus
                    
                    if abs(total_age - closing) > 0.01:
                        diff = closing - total_age
                        final_1y += diff
                    
                    # 确保非负
                    final_1y = max(0, final_1y)
                    final_1_2y = max(0, final_1_2y)
                    final_2_3y = max(0, final_2_3y)
                    final_3_4y = max(0, final_3_4y) if category == 'asset' else 0
                    final_4_5y = max(0, final_4_5y) if category == 'asset' else 0
                    final_5y_plus = max(0, final_5y_plus) if category == 'asset' else 0
                    final_3y_plus = max(0, final_3y_plus) if category == 'liability' else 0
                
                result = AgingResult(
                    account_name=account,
                    account_code2=account_code2,
                    age_1y=round(final_1y, 2),
                    age_1_2y=round(final_1_2y, 2),
                    age_2_3y=round(final_2_3y, 2),
                    age_3_4y=round(final_3_4y, 2),
                    age_4_5y=round(final_4_5y, 2),
                    age_5y_plus=round(final_5y_plus, 2),
                    age_3y_plus=round(final_3y_plus, 2),
                    category=category
                )
                results.append(result)
                
            except Exception as e:
                self.log(f"计算账户 {account if 'account' in locals() else '未知'} 账龄时出错: {e}", "WARNING")
                continue
        
        self.log(f"计算完成: {len(results)} 个账户")
        return results
    
    def write_results_back(
        self,
        file_path: Path,
        results: List[AgingResult],
        header_row: int,
        target_sheet: Optional[str] = None,
        aging_4grade: bool = True
    ) -> bool:
        """将账龄结果写回本年工作簿"""
        try:
            self.log(f"写回结果到: {file_path.name}")
            
            wb = load_workbook(file_path)
            
            if target_sheet and target_sheet in wb.sheetnames:
                ws = wb[target_sheet]
            else:
                ws = wb[wb.sheetnames[0]]
            
            # 找到"账户名称"列的实际位置
            account_col_idx = None
            for col_idx in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=header_row + 1, column=col_idx).value
                if cell_value and '账户名称' in str(cell_value):
                    account_col_idx = col_idx
                    self.log(f"找到'账户名称'列: 第{col_idx}列")
                    break
            
            if not account_col_idx:
                self.log(f"未找到'账户名称'列，尝试使用第1列", "WARNING")
                account_col_idx = 1
            
            # 确定输出哪些账龄列（根据 aging_4grade 参数）
            if aging_4grade:
                age_fields = LIABILITY_AGE_FIELDS  # 4档账龄
                self.log(f"使用4档账龄（1年以内、1-2年、2-3年、3年以上）")
            else:
                age_fields = ASSET_AGE_FIELDS  # 6档账龄
                self.log(f"使用6档账龄（1年以内、1-2年、2-3年、3-4年、4-5年、5年以上）")
            
            # 找到或创建账龄列
            header_values = []
            for col_idx in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=header_row + 1, column=col_idx).value
                header_values.append((col_idx, str(cell_value) if cell_value else ''))
            
            age_col_map = {}
            next_col = ws.max_column + 1
            
            for age_key, age_name in age_fields.items():
                found_col = None
                for col_idx, header in header_values:
                    if age_name in header:
                        found_col = col_idx
                        break
                
                if found_col:
                    age_col_map[age_key] = found_col
                else:
                    ws.cell(row=header_row + 1, column=next_col).value = age_name
                    age_col_map[age_key] = next_col
                    next_col += 1
            
            self.log(f"账龄列映射: {age_col_map}")
            
            # 查找期末审定数/期末余额列（用于校验公式）
            closing_col_idx = None
            # 首先查找"期末审定数"
            for col_idx, header in header_values:
                if '期末审定数' in header:
                    closing_col_idx = col_idx
                    self.log(f"找到'期末审定数'列: 第{col_idx}列")
                    break
            # 如果没找到，查找"期末余额"
            if not closing_col_idx:
                for col_idx, header in header_values:
                    if '期末余额' in header:
                        closing_col_idx = col_idx
                        self.log(f"找到'期末余额'列: 第{col_idx}列")
                        break
            # 如果还是没找到，使用第一个包含"期末"的列
            if not closing_col_idx:
                for col_idx, header in header_values:
                    if '期末' in header:
                        closing_col_idx = col_idx
                        self.log(f"找到'期末'列: 第{col_idx}列")
                        break
            
            # 创建或找到校验列
            check_col_idx = None
            for col_idx, header in header_values:
                if '校验' in header or '差额' in header:
                    check_col_idx = col_idx
                    break
            
            if not check_col_idx:
                check_col_idx = next_col
                ws.cell(row=header_row + 1, column=check_col_idx).value = '账龄校验'
                next_col += 1
                self.log(f"创建'账龄校验'列: 第{check_col_idx}列")
            
            # 获取账龄列的字母（用于Excel公式）
            def col_idx_to_letter(col_idx):
                """将列数字转换为Excel列字母"""
                result = ""
                while col_idx > 0:
                    col_idx, remainder = divmod(col_idx - 1, 26)
                    result = chr(65 + remainder) + result
                return result
            
            age_col_letters = [col_idx_to_letter(idx) for idx in age_col_map.values()]
            if closing_col_idx:
                closing_col_letter = col_idx_to_letter(closing_col_idx)
            
            result_dict = {r.account_name: r for r in results}
            
            # 写入数据
            data_start_row = header_row + 2
            written_count = 0
            
            for row_idx in range(data_start_row, ws.max_row + 1):
                account_cell = ws.cell(row=row_idx, column=account_col_idx).value
                if not account_cell:
                    continue
                
                account = str(account_cell).strip()
                if account in ['合计', '小计', '总计']:
                    continue
                
                # 标准化账户名称匹配
                matched_result = None
                if account in result_dict:
                    matched_result = result_dict[account]
                else:
                    for key, result in result_dict.items():
                        if key.strip().replace('\n', '') == account.strip().replace('\n', ''):
                            matched_result = result
                            break
                
                if matched_result:
                    for age_key, col_idx in age_col_map.items():
                        value = getattr(matched_result, age_key)
                        ws.cell(row=row_idx, column=col_idx).value = value
                    
                    # 写入校验公式
                    if closing_col_idx and age_col_letters:
                        # 构建SUM公式范围
                        first_age_col = age_col_letters[0]
                        last_age_col = age_col_letters[-1]
                        if first_age_col == last_age_col:
                            sum_formula = f"={first_age_col}{row_idx}-{closing_col_letter}{row_idx}"
                        else:
                            sum_formula = f"=SUM({first_age_col}{row_idx}:{last_age_col}{row_idx})-{closing_col_letter}{row_idx}"
                        ws.cell(row=row_idx, column=check_col_idx).value = sum_formula
                    
                    written_count += 1
            
            wb.save(file_path)
            wb.close()
            
            self.log(f"写回完成: {written_count} 行数据")
            return True
            
        except Exception as e:
            self.log(f"写回结果失败: {e}", "ERROR")
            return False
    
    def process_single_subject(self, source: SubjectDataSource) -> bool:
        """处理单个往来科目"""
        self.log(f"\n{'='*50}")
        self.log(f"处理科目: {source.subject_name}")
        self.log(f"{'='*50}")
        
        last_file, last_sheet = source.get_last_source()
        current_file, current_sheet = source.get_current_source()
        
        # 读取上年账龄数据
        last_year_aging = self.read_last_year_aging(last_file, last_sheet, source.category)
        if last_year_aging is None:
            self.log(f"读取上年数据失败，跳过", "ERROR")
            return False
        
        # 读取本年数据
        current_data = self.read_current_year_data(current_file, current_sheet)
        if current_data is None:
            self.log(f"读取本年数据失败，跳过", "ERROR")
            return False
        
        current_df, header_row, field_map = current_data
        
        # FIFO账龄计算（传递 aging_4grade 参数）
        results = self.calculate_fifo_aging(current_df, last_year_aging, source.category, source.aging_4grade)
        
        if not results:
            self.log(f"没有生成有效结果", "WARNING")
            return False
        
        # 写回结果（根据 aging_4grade 决定使用4档还是6档）
        success = self.write_results_back(current_file, results, header_row, current_sheet, source.aging_4grade)
        
        return success
    
    def process_all(self, folder_path: Path, progress_callback=None) -> Dict:
        """批量处理所有科目"""
        self.errors = []
        stats = {'total': 0, 'success': 0, 'failed': 0, 'details': []}
        
        sources = self.scan_and_pair_files(folder_path)
        
        if not sources:
            self.log("没有找到完整的数据源", "ERROR")
            return stats
        
        stats['total'] = len(sources)
        
        for idx, (unique_key, source) in enumerate(sources.items(), 1):
            # 显示公司+科目
            display_name = f"{source.company_name}/{source.subject_name}" if source.company_name else source.subject_name
            
            if progress_callback:
                progress_callback(idx, len(sources), display_name)
            
            self.log(f"处理 [{idx}/{len(sources)}]: {display_name}")
            success = self.process_single_subject(source)
            
            if success:
                stats['success'] += 1
                stats['details'].append({'subject': display_name, 'status': 'success'})
            else:
                stats['failed'] += 1
                stats['details'].append({'subject': display_name, 'status': 'failed'})
        
        return stats


# ============ GUI界面 ============

def process_aging_analysis():
    """账龄分析GUI入口函数"""
    logger.info("启动账龄分析模块")
    
    root = tk.Tk()
    root.title("往来分账龄 - FIFO自动计算")
    root.geometry("700x650")
    root.resizable(False, False)
    
    root.update_idletasks()
    width, height = 700, 650
    x = (root.winfo_screenwidth() // 2) - (width // 2)
    y = (root.winfo_screenheight() // 2) - (height // 2)
    root.geometry(f'{width}x{height}+{x}+{y}')
    
    folder_path = tk.StringVar()
    engine = AgingAnalyzerEngine()
    
    def log(message: str, level: str = "INFO"):
        tag = "error" if level == "ERROR" else "warning" if level == "WARNING" else "info"
        color = "red" if level == "ERROR" else "orange" if level == "WARNING" else "black"
        
        txt_log.config(state=tk.NORMAL)
        txt_log.insert(tk.END, f"{message}\n", tag)
        txt_log.tag_config(tag, foreground=color)
        txt_log.see(tk.END)
        txt_log.config(state=tk.DISABLED)
        root.update_idletasks()
    
    def select_folder():
        folder = filedialog.askdirectory(title="选择包含往来科目底稿的文件夹")
        if folder:
            folder_path.set(folder)
            lbl_folder.config(text=f"已选择: {Path(folder).name}", fg="green")
            log(f"已选择文件夹: {folder}")
            btn_start.config(state=tk.NORMAL)
    
    def update_progress(current: int, total: int, subject: str):
        progress_var.set(int(current / total * 100))
        lbl_progress.config(text=f"处理中: {subject} ({current}/{total})")
        root.update_idletasks()
    
    def start_analysis():
        folder = folder_path.get()
        if not folder:
            messagebox.showwarning("提示", "请先选择文件夹")
            return
        
        nonlocal engine
        engine = AgingAnalyzerEngine(log_callback=log)
        
        try:
            btn_start.config(state=tk.DISABLED)
            btn_select.config(state=tk.DISABLED)
            log("=" * 60)
            log("开始批量账龄分析...")
            
            folder_path_obj = Path(folder)
            stats = engine.process_all(folder_path_obj, update_progress)
            
            log("\n" + "=" * 60)
            log(f"处理完成统计:")
            log(f"  总科目数: {stats['total']}")
            log(f"  成功: {stats['success']}")
            log(f"  失败: {stats['failed']}")
            
            if stats['success'] > 0:
                success_list = [d for d in stats['details'] if d['status'] == 'success']
                log(f"\n成功处理的科目:")
                for d in success_list:
                    log(f"  ✓ {d['subject']}")
            
            if stats['failed'] > 0:
                failed_list = [d for d in stats['details'] if d['status'] == 'failed']
                log(f"\n处理失败的科目:", "ERROR")
                for d in failed_list:
                    log(f"  ✗ {d['subject']}", "ERROR")
            
            if stats['success'] == stats['total']:
                messagebox.showinfo("完成", f"账龄分析完成！\n\n成功处理: {stats['success']}/{stats['total']} 个科目")
            elif stats['success'] > 0:
                messagebox.showwarning("部分完成", f"部分科目处理完成\n\n成功: {stats['success']}/{stats['total']}\n失败: {stats['failed']}/{stats['total']}")
            else:
                messagebox.showerror("失败", "没有成功处理任何科目\n\n请检查文件格式和命名")
            
            btn_start.config(state=tk.NORMAL)
            btn_select.config(state=tk.NORMAL)
            progress_var.set(0)
            lbl_progress.config(text="就绪")
            
        except Exception as e:
            log(f"处理过程出错: {e}", "ERROR")
            logger.exception("账龄分析失败")
            messagebox.showerror("错误", f"处理失败:\n{str(e)}")
            btn_start.config(state=tk.NORMAL)
            btn_select.config(state=tk.NORMAL)
    
    # UI布局
    tk.Label(root, text="往来分账龄", font=('微软雅黑', 20, 'bold')).pack(pady=10)
    tk.Label(root, text="FIFO自动计算版（支持6档/4档账龄）", font=('微软雅黑', 10), fg='gray').pack()
    
    # 文件夹选择
    file_frame = tk.LabelFrame(root, text="文件夹选择", padx=10, pady=10)
    file_frame.pack(pady=15, padx=20, fill=tk.X)
    
    btn_select = tk.Button(file_frame, text="选择底稿文件夹", command=select_folder, width=30, font=('微软雅黑', 11))
    btn_select.pack(pady=5)
    
    lbl_folder = tk.Label(file_frame, text="未选择", fg="gray")
    lbl_folder.pack()
    
    # 进度条
    progress_frame = tk.Frame(root)
    progress_frame.pack(pady=10, padx=20, fill=tk.X)
    
    lbl_progress = tk.Label(progress_frame, text="就绪", font=('微软雅黑', 10))
    lbl_progress.pack(anchor=tk.W)
    
    progress_var = tk.IntVar(value=0)
    progress_bar = ttk.Progressbar(progress_frame, variable=progress_var, maximum=100, length=650, mode='determinate')
    progress_bar.pack(pady=5, fill=tk.X)
    
    # 日志区域
    tk.Label(root, text="处理日志:", font=('微软雅黑', 10)).pack(pady=(10, 0), anchor=tk.W, padx=20)
    
    log_frame = tk.Frame(root)
    log_frame.pack(pady=5, padx=20, fill=tk.BOTH, expand=True)
    
    txt_log = tk.Text(log_frame, height=15, width=80, state=tk.DISABLED)
    txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    
    scrollbar = tk.Scrollbar(log_frame, command=txt_log.yview)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    txt_log.config(yscrollcommand=scrollbar.set)
    
    # 开始按钮
    btn_start = tk.Button(root, text="开始账龄分析", command=start_analysis, width=30, bg="#4CAF50", fg="white", font=('微软雅黑', 12, 'bold'), state=tk.DISABLED)
    btn_start.pack(pady=15)
    
    # 说明
    help_text = (
        "使用说明:\n"
        "1. 选择包含往来科目底稿的文件夹\n"
        "2. 自动识别单文件多工作表模式（本年/上年工作表）\n"
        "3. 智能匹配字段名，支持6档账龄（资产类）和4档账龄（负债类）\n"
        "4. 自动计算并写回账龄分布"
    )
    tk.Label(root, text=help_text, font=('微软雅黑', 9), fg='gray', justify=tk.LEFT).pack(pady=5, padx=20, anchor=tk.W)
    
    root.mainloop()
    logger.info("账龄分析模块关闭")


def run_aging_gui():
    """便捷启动GUI的函数"""
    process_aging_analysis()


# ============ 便捷函数（向后兼容） ============

def recognize_subject_from_filename(filename: str) -> Optional[str]:
    """从文件名识别科目类型（向后兼容）"""
    engine = AgingAnalyzerEngine()
    result = engine.recognize_subject(filename)
    return result[0] if result else None


def get_subject_category(subject_name: str) -> SubjectCategory:
    """获取科目分类（向后兼容）"""
    config = INTERCOURSE_SUBJECTS.get(subject_name)
    if config:
        return config['category']
    if '应付' in subject_name or '预收' in subject_name or '负债' in subject_name:
        return SubjectCategory.LIABILITY
    return SubjectCategory.ASSET


# 保持向后兼容的别名
analyze_and_write_back = process_aging_analysis
process_archive = process_aging_analysis


if __name__ == "__main__":
    process_aging_analysis()
