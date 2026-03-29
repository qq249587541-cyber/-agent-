# -*- coding: utf-8 -*-
"""
增强版底稿数据搬运 - 支持款项性质和关联方自动匹配
"""
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from typing import Dict, Optional, Tuple
import shutil


class EnhancedDataTransfer:
    """增强版数据搬运器"""
    
    def __init__(self, balance_sheet_folder: Path, related_party_file: Optional[Path] = None):
        """
        初始化
        
        Args:
            balance_sheet_folder: 清洗后余额表文件夹路径
            related_party_file: 关联方清单文件路径（可选）
        """
        self.balance_sheet_folder = Path(balance_sheet_folder)
        self.related_party_file = Path(related_party_file) if related_party_file else None
        
        # 缓存数据
        self._balance_sheet_cache: Dict[str, pd.DataFrame] = {}  # 公司名 -> 余额表
        self._related_party_cache: Optional[pd.DataFrame] = None  # 关联方清单
        
    def _load_balance_sheet(self, company_name: str) -> Optional[pd.DataFrame]:
        """加载指定公司的清洗后余额表"""
        if company_name in self._balance_sheet_cache:
            return self._balance_sheet_cache[company_name]
        
        # 查找余额表文件
        pattern = f"清洗后_{company_name}.xlsx"
        files = list(self.balance_sheet_folder.rglob(pattern))
        
        if not files:
            print(f"  警告: 未找到 {company_name} 的余额表文件")
            return None
        
        try:
            df = pd.read_excel(files[0])
            self._balance_sheet_cache[company_name] = df
            print(f"  已加载余额表: {files[0].name} ({len(df)} 行)")
            return df
        except Exception as e:
            print(f"  错误: 读取余额表失败 - {e}")
            return None
    
    def _load_related_party_list(self) -> Optional[pd.DataFrame]:
        """加载关联方清单"""
        if self._related_party_cache is not None:
            return self._related_party_cache
        
        if not self.related_party_file or not self.related_party_file.exists():
            return None
        
        try:
            df = pd.read_excel(self.related_party_file)
            self._related_party_cache = df
            print(f"  已加载关联方清单: {self.related_party_file.name} ({len(df)} 行)")
            return df
        except Exception as e:
            print(f"  错误: 读取关联方清单失败 - {e}")
            return None
    
    def _get_payment_nature(self, account_code2: str, balance_sheet: pd.DataFrame) -> Optional[str]:
        """
        根据账户代码2获取款项性质
        
        从科目名称中提取，如"应付账款-工程调试费" -> "工程调试费"
        """
        if not account_code2 or pd.isna(account_code2):
            return None
        
        # 在余额表中查找匹配的行
        code_col = None
        name_col = None
        
        # 查找列名 - 更灵活的匹配
        for col in balance_sheet.columns:
            col_str = str(col).lower().replace(' ', '').replace('_', '')
            if '代码2' in col_str or '账户代码2' in col_str or 'code2' in col_str:
                code_col = col
            if '科目名称' in str(col) or 'subject' in col_str:
                name_col = col
        
        if code_col is None:
            # 尝试其他可能的列名
            for col in balance_sheet.columns:
                if '代码' in str(col) and '2' in str(col):
                    code_col = col
                    break
        
        if name_col is None:
            # 默认使用第3列（通常是科目名称）
            if len(balance_sheet.columns) > 2:
                name_col = balance_sheet.columns[2]
        
        if code_col is None:
            print(f"    警告: 未找到'账户代码2'列，可用列: {list(balance_sheet.columns)}")
            return None
        
        if name_col is None:
            return None
        
        print(f"    使用列: 代码2={code_col}, 科目名称={name_col}")
        
        # 查找匹配行
        balance_sheet[code_col] = balance_sheet[code_col].astype(str)
        match = balance_sheet[balance_sheet[code_col] == str(account_code2)]
        
        if match.empty:
            print(f"    未找到匹配: 账户代码2={account_code2}")
            return None
        
        # 获取科目名称并提取款项性质
        subject_name = str(match.iloc[0][name_col])
        print(f"    匹配到科目: {subject_name}")
        
        # 方案1: 提取"-"后的内容 (如 "应付账款-工程调试费" -> "工程调试费")
        if '-' in subject_name:
            result = subject_name.split('-', 1)[1].strip()
            print(f"    提取款项性质: {result}")
            return result
        
        # 方案2: 尝试去除"应付账款"、"预付账款"等前缀
        prefixes = ['应付账款', '预付账款', '应收账款', '其他应收款', '其他应付款']
        for prefix in prefixes:
            if subject_name.startswith(prefix):
                remainder = subject_name[len(prefix):].strip()
                if remainder:  # 如果去除前缀后还有内容
                    print(f"    提取款项性质(去除前缀): {remainder}")
                    return remainder
        
        # 方案3: 如果科目名称就是简单的"应付账款"等，尝试获取"账户名称"列作为款项性质
        account_name_col = None
        for col in balance_sheet.columns:
            if '账户名称' in str(col) and '2' not in str(col) and '科目' not in str(col):
                account_name_col = col
                break
        
        if account_name_col:
            account_name = str(match.iloc[0][account_name_col])
            if account_name and account_name != 'nan':
                print(f"    使用账户名称作为款项性质: {account_name}")
                return account_name
        
        # 最后返回科目名称本身
        print(f"    使用科目名称作为款项性质: {subject_name}")
        return subject_name if subject_name != 'nan' else None
    
    def _get_related_party_type(self, account_name: str, related_party_df: pd.DataFrame) -> Optional[str]:
        """
        根据账户名称获取关联方性质
        
        支持完全匹配和包含匹配
        """
        if not account_name or pd.isna(account_name):
            return None
        
        account_name = str(account_name).strip()
        
        # 查找列名
        name_col = None
        type_col = None
        
        for col in related_party_df.columns:
            col_str = str(col)
            if '单位名称' in col_str or '名称' in col_str:
                name_col = col
            if '性质' in col_str or '类型' in col_str:
                type_col = col
        
        if name_col is None:
            # 假设第一列是名称
            name_col = related_party_df.columns[0]
        if type_col is None:
            # 假设第二列是性质
            type_col = related_party_df.columns[1] if len(related_party_df.columns) > 1 else None
        
        if name_col is None:
            return None
        
        # 完全匹配
        exact_match = related_party_df[related_party_df[name_col].astype(str).str.strip() == account_name]
        if not exact_match.empty:
            if type_col:
                return str(exact_match.iloc[0][type_col])
            return "关联方"  # 默认标记
        
        # 包含匹配（账户名称包含关联方名称）
        for _, row in related_party_df.iterrows():
            party_name = str(row[name_col]).strip()
            if party_name in account_name:
                if type_col:
                    return str(row[type_col])
                return "关联方"
        
        return None
    
    def _find_column_index(self, ws, header_row: int, keywords: list) -> Optional[int]:
        """在工作表中查找包含关键词的列号"""
        for col_idx in range(1, ws.max_column + 1):
            cell_value = ws.cell(row=header_row, column=col_idx).value
            if cell_value:
                cell_str = str(cell_value).lower()
                for kw in keywords:
                    if kw.lower() in cell_str:
                        return col_idx
        return None
    
    def enhance_archive(self, archive_path: Path, company_name: str, data: pd.DataFrame) -> bool:
        """
        增强底稿文件 - 添加款项性质和关联方信息
        
        Args:
            archive_path: 底稿文件路径
            company_name: 公司名称
            data: 已写入的数据DataFrame
        
        Returns:
            bool: 是否成功
        """
        try:
            print(f"\n  [增强] 开始处理附加信息...")
            
            # 加载余额表
            balance_sheet = self._load_balance_sheet(company_name)
            if balance_sheet is None:
                print(f"  [增强] 警告: 无法加载余额表，跳过款项性质匹配")
            
            # 加载关联方清单
            related_party_df = self._load_related_party_list()
            if related_party_df is None:
                print(f"  [增强] 信息: 未配置关联方清单，跳过关联方匹配")
            
            if balance_sheet is None and related_party_df is None:
                return True  # 无需处理
            
            # 加载工作簿
            wb = load_workbook(archive_path)
            ws = wb.active
            
            # 查找表头行
            header_row = 9  # 默认第9行是表头
            for row in range(1, min(15, ws.max_row + 1)):
                for col in range(1, min(10, ws.max_column + 1)):
                    if ws.cell(row, col).value == '账户名称':
                        header_row = row
                        break
            
            print(f"  [增强] 表头行: 第{header_row}行")
            
            # 查找目标列
            account_name_col = None
            account_code2_col = None
            
            for col_idx in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=header_row, column=col_idx).value
                if cell_value:
                    val_str = str(cell_value)
                    if val_str == '账户名称':
                        account_name_col = col_idx
                    elif val_str == '账户代码2':
                        account_code2_col = col_idx
            
            if account_name_col is None:
                print(f"  [增强] 错误: 未找到'账户名称'列")
                wb.close()
                return False
            
            # 查找或创建"期末款项性质"列
            nature_col = self._find_column_index(ws, header_row, ['期末款项性质', '款项性质'])
            if nature_col is None and balance_sheet is not None:
                # 创建新列（在账户代码2后面）
                insert_col = account_code2_col + 1 if account_code2_col else account_name_col + 1
                nature_col = insert_col
                ws.cell(row=header_row, column=nature_col).value = '期末款项性质'
                print(f"  [增强] 创建'期末款项性质'列: 第{nature_col}列")
            
            # 查找或创建"关联方"列
            related_col = self._find_column_index(ws, header_row, ['关联方', '关联关系'])
            if related_col is None and related_party_df is not None:
                # 创建新列
                related_col = ws.max_column + 1
                ws.cell(row=header_row, column=related_col).value = '关联方'
                print(f"  [增强] 创建'关联方'列: 第{related_col}列")
            
            # 填充数据（从表头下一行开始）
            data_start_row = header_row + 1
            filled_count = 0
            
            for row_idx in range(data_start_row, ws.max_row + 1):
                account_name = ws.cell(row=row_idx, column=account_name_col).value
                
                if not account_name:
                    continue
                
                # 填充款项性质
                if nature_col and balance_sheet is not None and account_code2_col:
                    account_code2 = ws.cell(row=row_idx, column=account_code2_col).value
                    nature = self._get_payment_nature(account_code2, balance_sheet)
                    if nature:
                        ws.cell(row=row_idx, column=nature_col).value = nature
                        filled_count += 1
                
                # 填充关联方
                if related_col and related_party_df is not None:
                    related_type = self._get_related_party_type(account_name, related_party_df)
                    if related_type:
                        ws.cell(row=row_idx, column=related_col).value = related_type
            
            print(f"  [增强] 已填充 {filled_count} 条款项性质信息")
            
            # 保存
            wb.save(archive_path)
            wb.close()
            print(f"  [增强] 保存成功")
            return True
            
        except Exception as e:
            print(f"  [增强] 错误: {e}")
            import traceback
            traceback.print_exc()
            return False


# ============ 测试代码 ============
if __name__ == "__main__":
    print("=" * 70)
    print("测试增强版数据搬运功能")
    print("=" * 70)
    
    # 路径配置
    base_path = Path("C:/Users/skyline/Desktop/讯汇数据库")
    balance_folder = base_path / "科目余额表" / "一级科目汇总"
    archive_file = base_path / "底稿" / "江苏埃克威电气有限公司" / "2025-3-江苏埃克威-F5-应付账款.xlsx"
    
    # 注意：请提供关联方清单路径，或设置为 None 跳过
    related_party_file = None  # 例如：base_path / "关联方清单.xlsx"
    
    print(f"\n余额表文件夹: {balance_folder}")
    print(f"底稿文件: {archive_file}")
    print(f"关联方清单: {related_party_file or '未配置'}")
    
    if archive_file.exists():
        # 创建增强器
        transfer = EnhancedDataTransfer(balance_folder, related_party_file)
        
        # 测试增强功能
        result = transfer.enhance_archive(
            archive_path=archive_file,
            company_name="江苏埃克威电气有限公司",
            data=pd.DataFrame()  # 测试用空数据
        )
        
        print(f"\n测试结果: {'成功' if result else '失败'}")
    else:
        print(f"\n错误: 底稿文件不存在: {archive_file}")
