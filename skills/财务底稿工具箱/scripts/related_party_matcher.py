# -*- coding: utf-8 -*-
"""
关联方匹配模块 - 根据账户名称匹配关联方性质
"""
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from typing import Dict, Optional


class RelatedPartyMatcher:
    """关联方匹配器"""
    
    def __init__(self, related_party_file: Path):
        """
        初始化
        
        Args:
            related_party_file: 关联方清单Excel文件路径
        """
        self.related_party_file = Path(related_party_file)
        self._related_party_dict: Dict[str, str] = {}  # 账户名称 -> 关联方性质
        self._loaded = False
        
    def _load_related_party_list(self) -> bool:
        """加载关联方清单"""
        if self._loaded:
            return True
            
        if not self.related_party_file.exists():
            print(f"  错误: 关联方清单文件不存在: {self.related_party_file}")
            return False
        
        try:
            df = pd.read_excel(self.related_party_file)
            print(f"  已加载关联方清单: {len(df)} 行")
            
            # 查找列名
            name_col = None
            type_col = None
            
            for col in df.columns:
                col_str = str(col).strip()
                # 账户名称列
                if any(keyword in col_str for keyword in ['账户名称', '单位名称', '客户名称', '供应商名称', '往来单位', '名称']):
                    name_col = col
                # 关联方性质列
                if any(keyword in col_str for keyword in ['关联方性质', '关联关系', '性质', '关系类型']):
                    type_col = col
            
            # 如果没找到，使用前两列
            if name_col is None and len(df.columns) > 0:
                name_col = df.columns[0]
            if type_col is None and len(df.columns) > 1:
                type_col = df.columns[1]
            
            if name_col is None:
                print(f"  错误: 未找到账户名称列")
                return False
            
            print(f"  使用列: 账户名称={name_col}, 关联方性质={type_col}")
            
            # 构建字典
            for _, row in df.iterrows():
                account_name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
                if account_name and account_name != 'nan':
                    related_type = str(row[type_col]).strip() if type_col and pd.notna(row[type_col]) else "关联方"
                    self._related_party_dict[account_name] = related_type
            
            self._loaded = True
            print(f"  已构建关联方字典: {len(self._related_party_dict)} 条")
            return True
            
        except Exception as e:
            print(f"  错误: 读取关联方清单失败 - {e}")
            return False
    
    def get_related_party_type(self, account_name: str) -> str:
        """
        获取关联方性质
        
        Args:
            account_name: 账户名称
        
        Returns:
            str: 关联方性质，未匹配到返回"非关联方"
        """
        if not self._loaded:
            if not self._load_related_party_list():
                return "非关联方"
        
        if not account_name or pd.isna(account_name):
            return "非关联方"
        
        account_name = str(account_name).strip()
        
        # 完全匹配
        if account_name in self._related_party_dict:
            return self._related_party_dict[account_name]
        
        # 包含匹配（账户名称包含关联方名称，或反之）
        for party_name, party_type in self._related_party_dict.items():
            # 账户名称包含关联方名称
            if party_name in account_name:
                return party_type
            # 关联方名称包含账户名称
            if account_name in party_name and len(account_name) >= 4:  # 至少4个字避免短名误匹配
                return party_type
        
        return "非关联方"
    
    def match_archive(self, archive_path: Path) -> bool:
        """
        匹配底稿文件并填充关联方列
        
        Args:
            archive_path: 底稿文件路径
        
        Returns:
            bool: 是否成功
        """
        try:
            print(f"\n  [关联方匹配] 处理: {archive_path.name}")
            
            # 加载关联方清单
            if not self._load_related_party_list():
                print(f"  [关联方匹配] 跳过: 无法加载关联方清单")
                return False
            
            # 加载工作簿
            wb = load_workbook(archive_path)
            ws = wb.active
            
            # 查找表头行
            header_row = 9  # 默认
            for row in range(1, min(15, ws.max_row + 1)):
                for col in range(1, min(10, ws.max_column + 1)):
                    if ws.cell(row, col).value == '账户名称':
                        header_row = row
                        break
            
            # 查找账户名称列和关联方列
            account_col = None
            related_col = None
            
            for col in range(1, ws.max_column + 1):
                cell_value = ws.cell(header_row, col).value
                if cell_value:
                    val_str = str(cell_value).strip()
                    if val_str == '账户名称':
                        account_col = col
                    elif '关联方' in val_str or '关联关系' in val_str:
                        related_col = col
            
            if account_col is None:
                print(f"  [关联方匹配] 错误: 未找到'账户名称'列")
                wb.close()
                return False
            
            # 如果没有关联方列，创建新列
            if related_col is None:
                related_col = ws.max_column + 1
                ws.cell(header_row, related_col).value = '关联方'
                print(f"  [关联方匹配] 创建'关联方'列: 第{related_col}列")
            
            # 匹配并填充
            matched_count = 0
            data_start_row = header_row + 1
            
            for row in range(data_start_row, ws.max_row + 1):
                account_name = ws.cell(row, account_col).value
                
                if not account_name or str(account_name).strip() == '':
                    continue
                
                related_type = self.get_related_party_type(account_name)
                ws.cell(row, related_col).value = related_type
                
                if related_type != "非关联方":
                    matched_count += 1
            
            print(f"  [关联方匹配] 已填充 {matched_count} 条关联方信息")
            
            # 保存
            wb.save(archive_path)
            wb.close()
            print(f"  [关联方匹配] 保存成功")
            return True
            
        except Exception as e:
            print(f"  [关联方匹配] 错误: {e}")
            import traceback
            traceback.print_exc()
            return False
