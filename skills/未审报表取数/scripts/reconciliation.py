# -*- coding: utf-8 -*-
"""
报表核对模块 - 将报表取数结果与底稿进行核对

功能：
1. 根据报表取数结果中的公司名和科目名匹配底稿
2. 将报表金额写入底稿审定表
3. 计算差异（报表金额 - 明细表期末余额合计）
"""

import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font
from typing import List, Dict, Optional, Callable


class ReconciliationEngine:
    """报表核对引擎"""
    
    def __init__(self, log_callback: Optional[Callable] = None):
        self.log_callback = log_callback
        
    def log(self, message: str):
        """记录日志"""
        if self.log_callback:
            self.log_callback(message)
    
    def col_to_letter(self, col_idx: int) -> str:
        """将列数字转换为Excel列字母"""
        result = ""
        while col_idx > 0:
            col_idx, remainder = divmod(col_idx - 1, 26)
            result = chr(65 + remainder) + result
        return result
    
    def extract_subject_keyword(self, filename: str) -> Optional[str]:
        """从文件名提取科目关键词"""
        # 优先匹配完整科目名
        for kw in ['应付账款', '应收账款', '预付账款', '预收账款', 
                   '其他应收款', '其他应付款', '合同负债']:
            if kw in filename:
                return kw
        
        # 尝试从分隔符中提取
        for sep in ['-', '_']:
            if sep in filename:
                parts = filename.split(sep)
                for part in parts:
                    for kw in ['应收', '应付', '预收', '预付']:
                        if kw in part:
                            return kw
                if parts:
                    return parts[-1].replace('.xlsx', '').replace('.xls', '')
        
        return None
    
    def find_report_amount(self, report_df: pd.DataFrame, 
                          target_company: str, 
                          subject_keyword: str) -> Optional[float]:
        """在报表取数结果中查找对应金额"""
        for _, row in report_df.iterrows():
            company_match = False
            subject_match = False
            
            # 匹配公司名
            for col in report_df.columns:
                col_str = str(col)
                if '公司' in col_str or '企业' in col_str or '单位' in col_str:
                    cell_val = str(row[col]) if pd.notna(row[col]) else ''
                    if target_company in cell_val or cell_val in target_company:
                        company_match = True
                        break
            
            # 匹配科目
            if subject_keyword:
                for col in report_df.columns:
                    col_str = str(col)
                    if '科目' in col_str or '项目' in col_str:
                        cell_val = str(row[col]) if pd.notna(row[col]) else ''
                        if subject_keyword in cell_val:
                            subject_match = True
                            break
            
            if company_match and subject_match:
                # 获取报表金额
                for col in report_df.columns:
                    col_str = str(col)
                    if '金额' in col_str or '期末' in col_str or '本期' in col_str:
                        val = row[col]
                        if pd.notna(val):
                            try:
                                return float(val)
                            except:
                                continue
        
        return None
    
    def build_diff_formula(self, wb, report_cell: str) -> Optional[str]:
        """
        构建差异公式
        差异 = 报表未审数 - SUMIF(明细表账户名称列, "<>合计", 明细表期末余额列)
        """
        for sheet_name in wb.sheetnames:
            if ('本年' in sheet_name or '明细' in sheet_name) and '上年' not in sheet_name:
                ws_detail = wb[sheet_name]
                
                # 查找表头行中的"期末余额"列和"账户名称"列
                header_row = None
                closing_col_idx = None
                account_col_idx = None
                
                for row_idx in range(1, min(15, ws_detail.max_row + 1)):
                    for col_idx in range(1, ws_detail.max_column + 1):
                        cell_val = ws_detail.cell(row=row_idx, column=col_idx).value
                        if cell_val:
                            cell_str = str(cell_val).strip()
                            if '期末余额' in cell_str:
                                header_row = row_idx
                                closing_col_idx = col_idx
                            if '账户名称' in cell_str or '往来单位' in cell_str:
                                account_col_idx = col_idx
                    if closing_col_idx:
                        break
                
                if header_row and closing_col_idx:
                    closing_col_letter = self.col_to_letter(closing_col_idx)
                    
                    # Excel公式中，工作表名称包含特殊字符时需要加单引号
                    special_chars = [' ', '-', '!', '@', '#', '$', '%', '^', '&', 
                                   '*', '(', ')', '+', '=', '{', '}', '|', ':', ';', 
                                   "'", '<', '>', ',', '.', '?', '/']
                    sheet_name_safe = f"'{sheet_name}'" if any(c in sheet_name for c in special_chars) else sheet_name
                    
                    data_start_row = header_row + 1
                    
                    # 使用SUMIF排除"合计"行
                    if account_col_idx:
                        account_col_letter = self.col_to_letter(account_col_idx)
                        sumif_range = f"{sheet_name_safe}!{account_col_letter}{data_start_row}:{account_col_letter}10000"
                        sumif_sum_range = f"{sheet_name_safe}!{closing_col_letter}{data_start_row}:{closing_col_letter}10000"
                        return f"={report_cell}-SUMIF({sumif_range},\"<>合计\",{sumif_sum_range})"
                    else:
                        # 如果没有账户名称列，使用普通SUM
                        sum_range = f"{sheet_name_safe}!{closing_col_letter}{data_start_row}:{closing_col_letter}10000"
                        return f"={report_cell}-SUM({sum_range})"
        
        return None
    
    def reconcile_archive(self, archive_path: Path, 
                         report_df: pd.DataFrame,
                         target_company: str) -> Dict:
        """
        核对单个底稿文件
        
        Returns:
            {'status': 'success'/'skipped'/'error', 'message': str, 'report_amount': float}
        """
        filename = archive_path.name
        
        # 提取科目关键词
        subject_keyword = self.extract_subject_keyword(filename)
        if not subject_keyword:
            return {'status': 'skipped', 'message': '无法识别科目类型', 'report_amount': None}
        
        self.log(f"处理: {filename} (科目: {subject_keyword})")
        
        # 查找报表金额
        report_amount = self.find_report_amount(report_df, target_company, subject_keyword)
        if report_amount is None:
            return {'status': 'skipped', 'message': '未在报表取数中找到匹配数据', 'report_amount': None}
        
        # 打开底稿文件
        try:
            wb = load_workbook(archive_path)
            
            # 查找审定表
            audit_sheet = None
            for sheet_name in wb.sheetnames:
                if '审定' in sheet_name or '审核' in sheet_name:
                    audit_sheet = sheet_name
                    break
            
            if not audit_sheet:
                audit_sheet = wb.sheetnames[0]
            
            ws_audit = wb[audit_sheet]
            
            # 查找有数据的最后一列
            last_col_with_data = 0
            for col_idx in range(1, ws_audit.max_column + 1):
                has_data = False
                for row_idx in range(1, min(20, ws_audit.max_row + 1)):
                    if ws_audit.cell(row=row_idx, column=col_idx).value:
                        has_data = True
                        break
                if has_data:
                    last_col_with_data = col_idx
            
            # 在数据区域右侧+2列的位置写入
            REPORT_COL = last_col_with_data + 2
            DIFF_COL = REPORT_COL + 1
            
            # 写入标题
            ws_audit.cell(row=1, column=REPORT_COL).value = '报表未审数'
            ws_audit.cell(row=1, column=REPORT_COL).font = Font(bold=True)
            ws_audit.cell(row=1, column=DIFF_COL).value = '差异'
            ws_audit.cell(row=1, column=DIFF_COL).font = Font(bold=True)
            
            # 写入报表金额
            ws_audit.cell(row=2, column=REPORT_COL).value = report_amount
            
            # 构建并写入差异公式
            report_cell = f"{self.col_to_letter(REPORT_COL)}2"
            diff_formula = self.build_diff_formula(wb, report_cell)
            
            if diff_formula:
                ws_audit.cell(row=2, column=DIFF_COL).value = diff_formula
                ws_audit.cell(row=2, column=DIFF_COL).data_type = 'f'
                self.log(f"  差异公式: {diff_formula[:60]}...")
            else:
                ws_audit.cell(row=2, column=DIFF_COL).value = 0
                self.log(f"  未找到明细表，差异设为0")
            
            wb.save(archive_path)
            wb.close()
            
            return {
                'status': 'success',
                'message': f'报表未审数: {report_amount:,.2f}',
                'report_amount': report_amount
            }
            
        except Exception as e:
            return {'status': 'error', 'message': str(e), 'report_amount': None}
    
    def is_intercourse_subject(self, filename: str) -> bool:
        """判断是否为往来科目底稿"""
        intercourse_keywords = [
            '应收账款', '应付账款', '预付账款', '预收账款',
            '其他应收款', '其他应付款', '合同负债',
            '应收', '应付', '预收', '预付'
        ]
        for kw in intercourse_keywords:
            if kw in filename:
                return True
        return False
    
    def reconcile_all(self, report_file: str, archive_folder: str,
                     progress_callback: Optional[Callable] = None) -> Dict:
        """
        批量核对底稿文件夹中的往来科目文件（递归遍历子文件夹，按公司分组处理）
        
        Args:
            report_file: 报表取数结果文件路径
            archive_folder: 底稿文件夹路径
            progress_callback: 进度回调函数(current, total, filename)
        
        Returns:
            {'total': int, 'success': int, 'skipped': int, 'failed': int, 'details': List[Dict]}
        """
        report_df = pd.read_excel(report_file, header=0)
        folder_path = Path(archive_folder)
        
        self.log(f"报表取数结果: {len(report_df)} 条记录")
        
        # 递归查找底稿文件（包含子文件夹）
        all_archive_files = []
        for ext in ['*.xlsx', '*.xls', '*.xlsm']:
            all_archive_files.extend(folder_path.rglob(ext))
        all_archive_files = [f for f in all_archive_files if not f.name.startswith('~$')]
        
        # 过滤只保留往来科目底稿
        intercourse_files = [f for f in all_archive_files if self.is_intercourse_subject(f.name)]
        
        self.log(f"扫描到底稿文件: {len(all_archive_files)} 个")
        self.log(f"往来科目底稿: {len(intercourse_files)} 个")
        
        if not intercourse_files:
            self.log("未找到往来科目底稿文件")
            return {'total': 0, 'success': 0, 'skipped': 0, 'failed': 0, 'details': []}
        
        # 按公司（子文件夹）分组底稿文件
        company_archives = {}
        for af in intercourse_files:
            rel_path = af.relative_to(folder_path)
            parts = rel_path.parts
            
            if len(parts) >= 2:
                # 第一级子文件夹作为公司名
                company_name = parts[0]
                if company_name not in company_archives:
                    company_archives[company_name] = []
                company_archives[company_name].append(af)
            else:
                # 如果文件直接在根文件夹下
                company_name = "_根目录_"
                if company_name not in company_archives:
                    company_archives[company_name] = []
                company_archives[company_name].append(af)
        
        self.log(f"\\n发现 {len(company_archives)} 个公司:")
        for company, files in company_archives.items():
            self.log(f"  - {company}: {len(files)} 个往来科目底稿")
        
        results = []
        total_files = sum(len(files) for files in company_archives.values())
        processed_count = 0
        
        # 按公司循环处理
        for company_name, archive_files in company_archives.items():
            if company_name == "_根目录_":
                self.log(f"\\n处理根目录下的往来科目底稿:")
            else:
                self.log(f"\\n处理公司: {company_name}")
            
            for archive_path in archive_files:
                processed_count += 1
                if progress_callback:
                    progress_callback(processed_count, total_files, archive_path.name)
                
                result = self.reconcile_archive(archive_path, report_df, company_name)
                results.append({
                    'file': str(archive_path.relative_to(folder_path)),
                    'company': company_name,
                    **result
                })
        
        success_count = sum(1 for r in results if r['status'] == 'success')
        skipped_count = sum(1 for r in results if r['status'] == 'skipped')
        failed_count = sum(1 for r in results if r['status'] == 'error')
        
        return {
            'total': total_files,
            'success': success_count,
            'skipped': skipped_count,
            'failed': failed_count,
            'details': results
        }


def run_reconciliation(report_file: str, archive_folder: str,
                       log_callback: Optional[Callable] = None,
                       progress_callback: Optional[Callable] = None) -> Dict:
    """
    运行报表核对（便捷函数）
    
    Args:
        report_file: 报表取数结果文件路径
        archive_folder: 底稿文件夹路径
        log_callback: 日志回调函数(message)
        progress_callback: 进度回调函数(current, total, filename)
    
    Returns:
        核对结果统计
    """
    engine = ReconciliationEngine(log_callback=log_callback)
    return engine.reconcile_all(report_file, archive_folder, progress_callback)
