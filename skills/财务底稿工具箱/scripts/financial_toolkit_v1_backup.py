"""
财务底稿工具箱 - 整合科目余额表清洗、底稿搬运、账龄分析
"""

import json
import logging
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path
from queue import Queue
from concurrent.futures import ThreadPoolExecutor
import threading
from datetime import datetime

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class ConfigManager:
    """配置管理器"""
    
    CONFIG_FILE = Path.home() / '.kimi' / 'financial_toolkit_config.json'
    
    def __init__(self):
        self.config = {
            'balance_folder': '',
            'mapping_file': '',
            'archive_folder': '',
            'matched_file': '',
            'output_folder': ''
        }
        self.ensure_config_dir()
    
    def ensure_config_dir(self):
        """确保配置目录存在"""
        config_dir = self.CONFIG_FILE.parent
        config_dir.mkdir(parents=True, exist_ok=True)
    
    def load(self):
        """加载配置"""
        if self.CONFIG_FILE.exists():
            try:
                with open(self.CONFIG_FILE, 'r', encoding='utf-8') as f:
                    loaded = json.load(f)
                    self.config.update(loaded)
                return True
            except Exception as e:
                logger.error(f"加载配置失败: {e}")
        return False
    
    def save(self):
        """保存配置"""
        try:
            with open(self.CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            logger.error(f"保存配置失败: {e}")
            return False
    
    def get(self, key, default=''):
        return self.config.get(key, default)
    
    def set(self, key, value):
        self.config[key] = value


class FinancialToolkit:
    """财务底稿工具箱核心类"""
    
    # 往来科目关键词
    INTERCOURSE_KEYWORDS = {
        '应收账款': ['应收', '应收账款'],
        '预付账款': ['预付', '预付账款', '预付款'],
        '其他应收款': ['其他应收', '其他应收款'],
        '应付账款': ['应付', '应付账款', '应付款'],
        '预收账款': ['预收', '预收账款'],
        '合同负债': ['合同负债'],
        '其他应付款': ['其他应付', '其他应付款']
    }
    
    def __init__(self):
        self.config_manager = ConfigManager()
        self.config = self.config_manager.config
        self.cleaned_files = []
        self.processed_archives = []
        self.intercourse_archives = []
        self.log_callback = None
        self.progress_callback = None
    
    def load_config(self):
        """加载配置"""
        return self.config_manager.load()
    
    def save_config(self):
        """保存配置"""
        return self.config_manager.save()
    
    def log(self, message, level='INFO'):
        """记录日志"""
        logger.log(getattr(logging, level), message)
        if self.log_callback:
            self.log_callback(message, level)
    
    def validate_paths(self):
        """验证所有路径是否有效"""
        errors = []
        
        balance_folder = self.config.get('balance_folder', '')
        if not balance_folder or not Path(balance_folder).exists():
            errors.append("余额表文件夹路径无效")
        
        mapping_file = self.config.get('mapping_file', '')
        if not mapping_file or not Path(mapping_file).exists():
            errors.append("对照表文件路径无效")
        
        archive_folder = self.config.get('archive_folder', '')
        if not archive_folder or not Path(archive_folder).exists():
            errors.append("底稿文件夹路径无效")
        
        matched_file = self.config.get('matched_file', '')
        if not matched_file or not Path(matched_file).exists():
            errors.append("匹配清单文件路径无效")
        
        return len(errors) == 0, errors
    
    def run_cleaning(self):
        """
        执行科目余额表清洗
        
        Returns:
            dict: {'success': bool, 'output_dir': str, 'file_count': int, 'error': str}
        """
        try:
            import sys
            skills_dir = Path(__file__).parent.parent.parent
            sys.path.insert(0, str(skills_dir))
            
            from 科目余额表清洗.scripts.balance_cleaner import process_balance_folder
            import pandas as pd
            
            self.log("开始科目余额表清洗...")
            
            balance_folder = self.config.get('balance_folder')
            mapping_file = self.config.get('mapping_file')
            output_folder = self.config.get('output_folder') or str(Path(balance_folder) / '清洗后')
            
            # 读取对照表
            self.log(f"加载对照表: {mapping_file}")
            mapping_df = pd.read_excel(mapping_file)
            
            # 清理输出目录中旧的中间文件，避免干扰
            self._clean_intermediate_files(output_folder)
            
            # 批量处理
            self.log(f"处理文件夹: {balance_folder}")
            self.log(f"输出目录: {output_folder}")
            result_df, output_dir = process_balance_folder(
                folder_path=balance_folder,
                mapping_df=mapping_df,
                auto_fix=True,
                output_dir=output_folder
            )
            
            # 查找生成的文件（排除对比结果、汇总结果等）
            output_path = Path(output_dir)
            all_cleaned = list(output_path.glob("清洗后_*.xlsx"))
            exclude_keywords = ['对比结果', '汇总结果', '对比', '汇总']
            self.cleaned_files = [
                f for f in all_cleaned 
                if not any(kw in f.name for kw in exclude_keywords)
            ]
            
            self.log(f"清洗完成，生成 {len(self.cleaned_files)} 个公司文件")
            for f in self.cleaned_files[:10]:  # 最多显示10个
                self.log(f"  - {f.name}")
            if len(self.cleaned_files) > 10:
                self.log(f"  ... 还有 {len(self.cleaned_files) - 10} 个文件")
            
            return {
                'success': True,
                'output_dir': str(output_dir),
                'file_count': len(self.cleaned_files)
            }
            
        except Exception as e:
            error_msg = f"清洗失败: {str(e)}"
            self.log(error_msg, 'ERROR')
            return {'success': False, 'error': error_msg}
    
    def run_transfer(self, auto_confirm=True):
        """
        执行底稿数据搬运（真正写入数据到底稿）
        
        遍历逻辑：
        1. 从余额表获取所有公司名称
        2. 遍历底稿文件夹及其子文件夹
        3. 当子文件夹名称与公司名称匹配时，处理该子文件夹下的底稿
        
        Args:
            auto_confirm: 是否自动确认写入，不弹窗询问
            
        Returns:
            dict: {'success': bool, 'processed': int, 'skipped': int, 'error': str}
        """
        try:
            import sys
            import pandas as pd
            from datetime import datetime
            
            skills_dir = Path(__file__).parent.parent.parent
            sys.path.insert(0, str(skills_dir))
            
            from 底稿数据搬运.scripts.archive_transfer import (
                ValidationEngine, INTERCOURSE_SUBJECT_CONFIG, 
                SHEET_NAME_PATTERNS, HEADER_KEYWORDS
            )
            from openpyxl import load_workbook
            from openpyxl.cell.cell import MergedCell
            from openpyxl.utils import range_boundaries
            
            self.log("开始底稿数据搬运...")
            
            archive_folder = self.config.get('archive_folder')
            matched_file = self.config.get('matched_file')
            
            self.log(f"底稿根文件夹: {archive_folder}")
            
            # 加载所有清洗后的余额表文件（支持多公司）
            balance_df = self._load_all_balance_files()
            if balance_df is None or balance_df.empty:
                raise Exception("未找到有效的清洗后余额表文件")
            
            self.log(f"加载余额表: {len(balance_df)} 行")
            
            # 获取所有公司名称
            company_names = self._extract_company_names(balance_df)
            self.log(f"发现 {len(company_names)} 个公司: {', '.join(list(company_names)[:5])}{'...' if len(company_names) > 5 else ''}")
            
            # 加载验证引擎
            validator = ValidationEngine(Path(matched_file))
            success, msg = validator.load()
            if not success:
                raise Exception(f"匹配清单加载失败: {msg}")
            self.log(f"匹配清单: {msg}")
            
            # 扫描底稿文件夹，建立公司与底稿的映射
            company_archives = self._scan_archives_by_company(archive_folder, company_names)
            
            if not company_archives:
                self.log("未找到任何匹配的底稿文件，请检查：")
                self.log("  1. 底稿文件夹路径是否正确")
                self.log("  2. 子文件夹名称是否与公司名称匹配")
                self.log(f"  3. 余额表中的公司名称: {list(company_names)[:3]}...")
                return {'success': False, 'error': '未找到匹配的底稿文件'}
            
            self.log(f"找到 {len(company_archives)} 个公司的底稿文件夹")
            
            # 处理结果
            results = []
            self.processed_archives = []
            self.intercourse_archives = []
            
            for company_name, archive_files in company_archives.items():
                self.log(f"\n{'='*60}")
                self.log(f"处理公司: {company_name}")
                self.log(f"底稿数量: {len(archive_files)} 个")
                self.log(f"{'='*60}")
                
                # 列出所有底稿文件
                for i, fp in enumerate(archive_files, 1):
                    self.log(f"  [{i}] {fp.name}")
                
                # 筛选该公司的数据
                company_balance_df = balance_df[balance_df['公司名称'] == company_name].copy()
                if company_balance_df.empty:
                    self.log(f"  警告: 余额表中未找到 {company_name} 的数据")
                    continue
                
                self.log(f"  该公司余额表数据: {len(company_balance_df)} 行")
                
                for idx, archive_path in enumerate(archive_files, 1):
                    self.log(f"\n  >>> 开始处理 [{idx}/{len(archive_files)}]: {archive_path.name}")
                    self.log(f"  >>> 文件路径: {archive_path}")
                    
                    result = self._process_single_archive(
                        archive_path, company_balance_df, validator, auto_confirm, company_name
                    )
                    
                    self.log(f"  >>> 处理结果: {result['status']}")
                    results.append(result)
                    
                    if result['status'] == 'success':
                        self.processed_archives.append(archive_path)
                        subject = result.get('subject', '')
                        if self._is_intercourse_subject(subject):
                            self.intercourse_archives.append({
                                'path': archive_path,
                                'subject': subject,
                                'company': company_name
                            })
            
            # 生成搬运清单
            self._generate_transfer_report(results, Path(archive_folder))
            
            success_count = sum(1 for r in results if r['status'] == 'success')
            skipped_count = sum(1 for r in results if r['status'] == 'skipped')
            error_count = sum(1 for r in results if r['status'] == 'error')
            
            self.log(f"\n搬运完成: 成功 {success_count} 个, 跳过 {skipped_count} 个, 失败 {error_count} 个")
            
            if self.intercourse_archives:
                subjects = list(set(a['subject'] for a in self.intercourse_archives))
                self.log(f"检测到往来科目: {', '.join(subjects)}")
            
            return {
                'success': True,
                'processed': success_count,
                'skipped': skipped_count,
                'errors': error_count,
                'details': results
            }
            
        except Exception as e:
            error_msg = f"搬运失败: {str(e)}"
            self.log(error_msg, 'ERROR')
            import traceback
            self.log(traceback.format_exc(), 'ERROR')
            return {'success': False, 'error': error_msg}
    
    def _clean_intermediate_files(self, output_folder):
        """清理输出目录中的中间文件，避免干扰清洗"""
        output_path = Path(output_folder)
        if not output_path.exists():
            return
        
        # 需要清理的中间文件关键词
        intermediate_keywords = ['对比结果', '汇总结果', '对比', '汇总', '清单']
        
        cleaned_count = 0
        for file_path in output_path.glob("*.xlsx"):
            if any(kw in file_path.name for kw in intermediate_keywords):
                try:
                    file_path.unlink()
                    cleaned_count += 1
                    self.log(f"清理旧文件: {file_path.name}")
                except Exception as e:
                    self.log(f"无法清理文件 {file_path.name}: {e}", 'WARNING')
        
        if cleaned_count > 0:
            self.log(f"共清理 {cleaned_count} 个旧文件")
    
    def _extract_company_names(self, balance_df):
        """从余额表提取所有公司名称"""
        if '公司名称' not in balance_df.columns:
            raise Exception("余额表缺少'公司名称'列")
        
        company_names = set(balance_df['公司名称'].dropna().astype(str).str.strip())
        # 过滤掉无效值
        company_names = {c for c in company_names if c and c.lower() not in ['nan', 'none', '']}
        return company_names
    
    def _scan_archives_by_company(self, archive_folder, company_names):
        """
        扫描底稿文件夹，按公司名称分组
        
        遍历逻辑：
        1. 遍历所有子文件夹
        2. 如果文件夹名称与公司名称匹配，将该文件夹下的底稿分配给该公司
        """
        company_archives = {name: [] for name in company_names}
        folder_path = Path(archive_folder)
        
        self.log(f"扫描底稿文件夹: {archive_folder}")
        self.log(f"期望的公司名称: {list(company_names)}")
        
        # 检查文件夹是否存在
        if not folder_path.exists():
            self.log(f"错误: 文件夹不存在: {archive_folder}")
            return company_archives
        
        # 首先尝试直接子文件夹匹配（更高效）
        subdirs = [d for d in folder_path.iterdir() if d.is_dir()]
        self.log(f"找到 {len(subdirs)} 个直接子文件夹")
        
        for subdir in subdirs:
            subdir_name = subdir.name.strip()
            self.log(f"  检查子文件夹: '{subdir_name}'")
            
            # 检查文件夹名称是否匹配任何公司名称
            matched_company = None
            for company_name in company_names:
                if company_name == subdir_name:
                    matched_company = company_name
                    self.log(f"    ✓ 精确匹配公司: {company_name}")
                    break
                elif company_name in subdir_name or subdir_name in company_name:
                    matched_company = company_name
                    self.log(f"    ✓ 模糊匹配公司: {company_name}")
                    break
            
            if matched_company:
                # 查找该文件夹下的所有底稿文件
                for ext in ['*.xlsx', '*.xls', '*.xlsm']:
                    files = list(subdir.glob(ext))
                    self.log(f"    查找 {ext}: 找到 {len(files)} 个文件")
                    for file_path in files:
                        # 过滤清单文件
                        if self._is_valid_archive_file(file_path.name):
                            company_archives[matched_company].append(file_path)
                            self.log(f"      + {file_path.name}")
                        else:
                            self.log(f"      - 跳过(无效): {file_path.name}")
        
        # 如果直接子文件夹没有找到，尝试递归遍历（更深层的子文件夹）
        total_archives = sum(len(v) for v in company_archives.values())
        if total_archives == 0:
            self.log("直接子文件夹未找到匹配，尝试递归遍历...")
            for subdir in folder_path.rglob('*'):
                if not subdir.is_dir():
                    continue
                
                subdir_name = subdir.name.strip()
                
                for company_name in company_names:
                    if company_name == subdir_name:
                        self.log(f"  [递归] 匹配: '{subdir_name}' -> 公司 '{company_name}'")
                        
                        for ext in ['*.xlsx', '*.xls', '*.xlsm']:
                            for file_path in subdir.glob(ext):
                                if self._is_valid_archive_file(file_path.name):
                                    company_archives[company_name].append(file_path)
                        break
        
        # 清理没有底稿的公司
        company_archives = {k: v for k, v in company_archives.items() if v}
        
        self.log(f"扫描完成，找到 {len(company_archives)} 个公司的底稿")
        for company, files in company_archives.items():
            self.log(f"  {company}: {len(files)} 个文件")
        
        return company_archives
    
    def _is_valid_archive_file(self, filename):
        """检查是否为有效的底稿文件（排除清单文件）"""
        invalid_patterns = ['匹配清单', 'matched_subjects', '搬运清单', '清单', '~$']
        return not any(pattern in filename for pattern in invalid_patterns)
    
    def _load_all_balance_files(self):
        """
        加载所有清洗后的余额表文件（支持多公司）
        
        排除对比结果、汇总结果等非公司数据文件
        将所有公司的数据合并到一个DataFrame中
        """
        import pandas as pd
        
        # 排除的关键词（这些不是公司数据文件）
        exclude_keywords = ['对比结果', '汇总结果', '对比', '汇总', '清单']
        
        balance_folder = Path(self.config.get('balance_folder'))
        cleaned_folder = balance_folder / '清洗后'
        
        all_files = []
        
        # 从 cleaned_files 或文件夹中查找
        if self.cleaned_files:
            all_files = self.cleaned_files
        elif cleaned_folder.exists():
            all_files = list(cleaned_folder.glob("清洗后_*.xlsx"))
        
        # 过滤掉非公司数据文件
        valid_files = [
            f for f in all_files 
            if not any(kw in f.name for kw in exclude_keywords)
        ]
        
        if not valid_files:
            self.log("警告: 未找到有效的公司余额表文件")
            self.log(f"  所有文件: {[f.name for f in all_files]}")
            return None
        
        self.log(f"找到 {len(valid_files)} 个有效的公司余额表文件:")
        for f in valid_files:
            self.log(f"  - {f.name}")
        
        # 合并所有文件的数据
        all_data = []
        for file_path in valid_files:
            try:
                df = pd.read_excel(file_path)
                # 检查是否有公司名称列
                if '公司名称' not in df.columns:
                    self.log(f"  警告: {file_path.name} 缺少'公司名称'列，尝试从文件名提取")
                    # 从文件名提取公司名称（清洗后_公司名.xlsx）
                    company_name = file_path.stem.replace('清洗后_', '')
                    df['公司名称'] = company_name
                
                all_data.append(df)
                self.log(f"  ✓ {file_path.name}: {len(df)} 行")
            except Exception as e:
                self.log(f"  ✗ {file_path.name}: 读取失败 - {e}", 'ERROR')
        
        if all_data:
            merged_df = pd.concat(all_data, ignore_index=True)
            self.log(f"合并完成: 共 {len(merged_df)} 行")
            return merged_df
        
        return None
    
    def _process_single_archive(self, archive_path, balance_df, validator, auto_confirm, company_name=''):
        """处理单个底稿文件"""
        filename = archive_path.name
        prefix = f"[{company_name}] " if company_name else ""
        
        # 1. 识别科目类型
        subject_name = self._recognize_subject_from_filename(filename)
        if not subject_name:
            return {'file': filename, 'status': 'skipped', 'reason': '无法识别科目类型', 'company': company_name}
        
        # 2. 校验匹配清单
        is_valid, reason, subject_info = validator.validate(subject_name)
        if not is_valid:
            return {'file': filename, 'status': 'skipped', 'reason': reason, 'subject': subject_name, 'company': company_name}
        
        try:
            # 3. 筛选数据
            filtered_data = self._filter_intercourse_data(balance_df, subject_name)
            if filtered_data is None or filtered_data.empty:
                return {'file': filename, 'status': 'skipped', 'reason': '没有符合条件的明细数据', 'subject': subject_name, 'company': company_name}
            
            self.log(f"  {prefix}{subject_name}: 筛选到 {len(filtered_data)} 条记录")
            
            # 4. 写入底稿
            if auto_confirm:
                success = self._write_to_archive(archive_path, filtered_data)
                if success:
                    # 5. 关联方匹配（如果配置了关联方清单）
                    related_party_file = self.config.get('related_party_file')
                    if related_party_file and Path(related_party_file).exists():
                        try:
                            # 动态导入关联方匹配模块
                            from .related_party_matcher import RelatedPartyMatcher
                            matcher = RelatedPartyMatcher(Path(related_party_file))
                            matcher.match_archive(archive_path)
                        except Exception as e:
                            self.log(f"  关联方匹配失败: {e}", 'WARNING')
                    
                    return {
                        'file': filename, 
                        'status': 'success', 
                        'subject': subject_name,
                        'records': len(filtered_data),
                        'company': company_name
                    }
                else:
                    return {'file': filename, 'status': 'error', 'reason': '写入失败', 'subject': subject_name, 'company': company_name}
            else:
                # 如果需要确认，返回待确认状态
                return {'file': filename, 'status': 'pending', 'subject': subject_name, 'records': len(filtered_data), 'company': company_name}
                
        except Exception as e:
            return {'file': filename, 'status': 'error', 'reason': str(e), 'subject': subject_name, 'company': company_name}
    
    def _recognize_subject_from_filename(self, filename):
        """从文件名识别科目类型"""
        # 往来科目配置
        INTERCOURSE_SUBJECT_CONFIG = {
            '应收账款': {'keywords': ['应收', '应收账款']},
            '预付账款': {'keywords': ['预付', '预付款', '预付账款']},
            '其他应收款': {'keywords': ['其他应收', '其他应收款']},
            '应付账款': {'keywords': ['应付', '应付款', '应付账款']},
            '预收账款': {'keywords': ['预收', '预收账款']},
            '合同负债': {'keywords': ['合同负债']},
            '其他应付款': {'keywords': ['其他应付', '其他应付款']}
        }
        
        for subject_name, cfg in INTERCOURSE_SUBJECT_CONFIG.items():
            keywords = cfg.get('keywords', [])
            for keyword in keywords:
                if keyword in filename:
                    return subject_name
        return None
    
    def _filter_intercourse_data(self, balance_df, subject_name):
        """筛选往来科目数据"""
        import pandas as pd
        
        # 往来科目配置（包含别名）
        INTERCOURSE_SUBJECT_CONFIG = {
            '应收账款': {'aliases': ['应收账款', '应收款项']},
            '预付账款': {'aliases': ['预付账款', '预付款项']},
            '其他应收款': {'aliases': ['其他应收款', '其他应收']},
            '应付账款': {'aliases': ['应付账款', '应付款项']},
            '预收账款': {'aliases': ['预收账款']},
            '合同负债': {'aliases': ['合同负债']},
            '其他应付款': {'aliases': ['其他应付款', '其他应付']}
        }
        
        # 查找列
        col_report = self._find_column(balance_df, ['报表科目名称'])
        col_account = self._find_column(balance_df, ['账户名称'])
        col_code2 = self._find_column(balance_df, ['账户代码2', '代码2'])
        col_opening = self._find_column(balance_df, ['期初余额'])
        col_debit = self._find_column(balance_df, ['借方金额', '借方发生额'])
        col_credit = self._find_column(balance_df, ['贷方金额', '贷方发生额'])
        col_closing = self._find_column(balance_df, ['期末余额'])
        
        # 获取科目别名
        aliases = INTERCOURSE_SUBJECT_CONFIG[subject_name]['aliases']
        
        # 筛选科目
        mask = balance_df[col_report].isin(aliases)
        df = balance_df[mask].copy()
        
        if df.empty:
            return df
        
        # 清理数据
        df[col_account] = df[col_account].astype(str).str.strip()
        df = df[df[col_account].notna() & (df[col_account] != '') & (df[col_account] != 'nan')]
        
        if df.empty:
            return df
        
        # 排除无效行
        invalid_keywords = ['合计', '小计', '序号', '账户名称', '项目名称']
        for keyword in invalid_keywords:
            df = df[~df[col_account].str.contains(keyword, na=False)]
        
        # 构建结果
        result = pd.DataFrame({
            '账户名称': df[col_account],
            '账户代码2': df[col_code2].fillna('').astype(str).str.strip() if col_code2 else '',
            '期初余额': pd.to_numeric(df[col_opening], errors='coerce').fillna(0),
            '借方金额': pd.to_numeric(df[col_debit], errors='coerce').fillna(0),
            '贷方金额': pd.to_numeric(df[col_credit], errors='coerce').fillna(0),
            '期末余额': pd.to_numeric(df[col_closing], errors='coerce').fillna(0),
        }).reset_index(drop=True)
        
        # 分组聚合
        result = result.groupby(['账户名称', '账户代码2'], as_index=False).agg({
            '期初余额': 'sum', '借方金额': 'sum', '贷方金额': 'sum', '期末余额': 'sum'
        })
        
        return result
    
    def _find_column(self, df, possible_names):
        """查找列名"""
        for col in df.columns:
            col_str = str(col).strip()
            for name in possible_names:
                if name in col_str:
                    return col
        return None
    
    def _write_to_archive(self, archive_path, data):
        """将数据写入底稿文件（带备份，正确写入表头下方）"""
        import pandas as pd
        from openpyxl import load_workbook
        import shutil
        import os
        
        try:
            self.log(f"  [1/6] 备份原文件...")
            backup_path = archive_path.with_suffix('.xlsx.bak')
            if not backup_path.exists():  # 只备份一次
                shutil.copy2(archive_path, backup_path)
                self.log(f"      已备份: {backup_path.name}")
            
            # 检查文件是否被占用
            try:
                with open(archive_path, 'r+b') as f:
                    pass
            except PermissionError:
                self.log(f"  错误: 文件被占用！请关闭Excel后重试", 'ERROR')
                self.log(f"  文件路径: {archive_path}", 'ERROR')
                # 尝试从备份恢复
                if backup_path.exists():
                    self.log(f"  尝试从备份恢复...")
                    try:
                        shutil.copy2(backup_path, archive_path)
                        self.log(f"  已从备份恢复，请重新运行工具箱")
                    except Exception as restore_err:
                        self.log(f"  恢复失败: {restore_err}", 'ERROR')
                return False
            
            self.log(f"  [2/6] 加载底稿: {archive_path.name}")
            self.log(f"      文件大小: {archive_path.stat().st_size / 1024:.1f} KB")
            
            # 检查是否有临时文件（表示Excel正在打开）
            temp_file = archive_path.parent / f"~${archive_path.name}"
            if temp_file.exists():
                self.log(f"  警告: 检测到Excel临时文件，文件可能正被占用", 'WARNING')
            
            # 使用pandas只读取目标工作表的表头来检测结构
            self.log(f"  [3/6] 检测表头结构...")
            
            # 先用只读模式获取工作表列表
            wb_read = load_workbook(archive_path, read_only=True, data_only=True)
            sheet_names = wb_read.sheetnames
            wb_read.close()
            
            # 先找到目标工作表索引
            detail_sheet_name = self._find_detail_sheet(sheet_names)
            if not detail_sheet_name:
                self.log(f"  未找到目标工作表", 'ERROR')
                return False
            sheet_idx = sheet_names.index(detail_sheet_name)
            
            # 读取目标工作表前20行来检测表头
            df_preview = pd.read_excel(archive_path, sheet_name=sheet_idx, header=None, nrows=20)
            header_row, col_mapping = self._detect_header_row_in_df(df_preview)
            
            # 重要：数据从表头下一行开始写入！
            # header_row 是 0-based 索引（DataFrame），openpyxl 是 1-based
            start_row = header_row + 2  # +1转换为1-based，+1是表头下一行
            
            self.log(f"      表头在第{header_row + 1}行(1-based)")
            self.log(f"      数据从第{start_row}行开始写入（表头下方）")
            self.log(f"      列映射: {col_mapping}")
            
            # 使用openpyxl加载并写入
            self.log(f"  [4/6] 加载工作簿...")
            wb = load_workbook(archive_path, data_only=False)
            
            # 找到目标工作表（明细表-本年）
            detail_sheet_name = self._find_detail_sheet(wb.sheetnames)
            if not detail_sheet_name:
                self.log(f"  未找到目标工作表，可用: {wb.sheetnames[:5]}...")
                return False
            ws = wb[detail_sheet_name]
            self.log(f"      目标工作表: {detail_sheet_name}")
            
            self.log(f"  [5/6] 写入数据...")
            
            # 取消合并单元格（如果目标区域有合并）
            merged_ranges = list(ws.merged_cells.ranges)
            rows_to_clear = range(start_row, start_row + len(data) + 10)
            for merged_range in merged_ranges:
                if merged_range.min_row in rows_to_clear or merged_range.max_row in rows_to_clear:
                    self.log(f"      取消合并单元格: {merged_range}")
                    ws.unmerge_cells(str(merged_range))
            
            # 批量写入数据到表头下方（根据实际检测到的列）
            from openpyxl.cell.cell import MergedCell
            
            for idx, row in data.iterrows():
                target_row = start_row + idx  # 从表头下一行开始
                
                # 辅助函数：安全写入单元格
                def safe_write(row, col, value):
                    cell = ws.cell(row=row, column=col)
                    if isinstance(cell, MergedCell):
                        # 如果是合并单元格，找到左上角单元格写入
                        for merged_range in ws.merged_cells.ranges:
                            if merged_range.min_row <= row <= merged_range.max_row and \
                               merged_range.min_col <= col <= merged_range.max_col:
                                ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = value
                                return
                    else:
                        cell.value = value
                
                # 根据实际检测到的列写入数据
                if 'seq_col' in col_mapping:
                    safe_write(target_row, col_mapping['seq_col'], idx + 1)
                if 'account_col' in col_mapping:
                    safe_write(target_row, col_mapping['account_col'], row['账户名称'])
                if 'account_code2_col' in col_mapping:
                    safe_write(target_row, col_mapping['account_code2_col'], row['账户代码2'] if row['账户代码2'] else '')
                
                # 金额列根据实际存在的列写入
                if 'opening_balance_col' in col_mapping:
                    safe_write(target_row, col_mapping['opening_balance_col'], row['期初余额'])
                if 'debit_amount_col' in col_mapping:
                    safe_write(target_row, col_mapping['debit_amount_col'], row['借方金额'])
                if 'credit_amount_col' in col_mapping:
                    safe_write(target_row, col_mapping['credit_amount_col'], row['贷方金额'])
                if 'closing_balance_col' in col_mapping:
                    safe_write(target_row, col_mapping['closing_balance_col'], row['期末余额'])
                
                # 每10条输出进度
                if (idx + 1) % 10 == 0:
                    self.log(f"      进度: {idx + 1}/{len(data)}")
            
            self.log(f"      写入完成: {len(data)} 条")
            
            # 保存
            self.log(f"  [6/6] 保存文件...")
            wb.save(archive_path)
            wb.close()
            self.log(f"✓ 已写入 {archive_path.name}: {len(data)} 条记录")
            return True
            
        except Exception as e:
            self.log(f"写入失败 {archive_path.name}: {str(e)}", 'ERROR')
            import traceback
            self.log(traceback.format_exc(), 'ERROR')
            return False
    
    def _find_detail_sheet(self, sheet_names):
        """查找明细表工作表"""
        # 优先级排序
        keywords_priority = [
            ['明细表-本年', '明细表本年', '本年明细'],
            ['明细表'],
            ['sheet1', '工作表1'],
        ]
        
        for keyword_list in keywords_priority:
            for sheet_name in sheet_names:
                sheet_lower = sheet_name.lower()
                for keyword in keyword_list:
                    if keyword.lower() in sheet_lower:
                        return sheet_name
        
        # 排除非数据表后使用第一个
        excluded = ['目录', '封面', '说明', '审定']
        for sheet_name in sheet_names:
            if not any(ex in sheet_name for ex in excluded):
                return sheet_name
        
        return None
    
    def _detect_header_row_in_df(self, df):
        """在DataFrame中检测表头行"""
        HEADER_KEYWORDS = {
            'seq_col': ['序号', 'No', '编号', '行号'],
            'account_col': ['账户名称', '往来单位', '客户名称', '供应商', '单位名称'],
            'account_code2_col': ['账户代码2', '科目代码2', '辅助核算代码'],
            'opening_balance_col': ['期初余额', '期初数', '年初余额'],
            'debit_amount_col': ['借方金额', '借方发生额', '借方', '本期增加', '借方余额'],
            'credit_amount_col': ['贷方金额', '贷方发生额', '贷方', '本期减少', '贷方余额'],
            'closing_balance_col': ['期末余额', '期末数', '年末余额']
        }
        
        # 核心列：必须有账户名称和期末余额
        # 期初余额可能没有（如期末余额表），用借方/贷方金额替代
        core_columns = ['account_col', 'closing_balance_col']
        
        max_scan = min(15, len(df))
        
        for row_idx in range(max_scan):
            row_values = df.iloc[row_idx].astype(str).str.strip().str.replace(' ', '').str.replace('\n', '')
            found_cols = {}
            
            for col_key, keywords in HEADER_KEYWORDS.items():
                for col_idx, val in enumerate(row_values, 1):
                    if any(kw in val for kw in keywords):
                        found_cols[col_key] = col_idx
                        break
            
            if all(col in found_cols for col in core_columns):
                if 'account_code2_col' not in found_cols:
                    found_cols['account_code2_col'] = found_cols.get('account_col', 2) + 1
                if 'seq_col' not in found_cols:
                    found_cols['seq_col'] = 1
                return row_idx, found_cols
        
        # 默认
        return 8, {'seq_col': 1, 'account_col': 2, 'account_code2_col': 3,
                   'opening_balance_col': 6, 'debit_amount_col': 7,
                   'credit_amount_col': 8, 'closing_balance_col': 9}
    
    def _detect_header_row(self, ws):
        """检测表头行"""
        # 表头关键词配置
        HEADER_KEYWORDS = {
            'seq_col': ['序号', 'No', '编号', '行号'],
            'account_col': ['账户名称', '往来单位', '客户名称', '供应商', '单位名称'],
            'account_code2_col': ['账户代码2', '科目代码2', '辅助核算代码', '客户代码'],
            'opening_balance_col': ['期初余额', '期初数', '年初余额'],
            'debit_amount_col': ['借方金额', '借方发生额', '借方', '本期增加', '借方余额'],
            'credit_amount_col': ['贷方金额', '贷方发生额', '贷方', '本期减少', '贷方余额'],
            'closing_balance_col': ['期末余额', '期末数', '年末余额']
        }
        
        max_scan_rows = min(15, ws.max_row)
        
        # 核心列：账户名称和期末余额必须有
        core_columns = ['account_col', 'closing_balance_col']
        
        for row_idx in range(1, max_scan_rows + 1):
            found_cols = {}
            
            for col_idx in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=row_idx, column=col_idx).value
                if not cell_value:
                    continue
                
                cell_str = str(cell_value).strip().replace(' ', '').replace('\n', '').replace('\t', '')
                
                for col_key, keywords in HEADER_KEYWORDS.items():
                    if any(keyword in cell_str for keyword in keywords):
                        found_cols[col_key] = col_idx
            
            if all(col in found_cols for col in core_columns):
                if 'account_code2_col' not in found_cols:
                    found_cols['account_code2_col'] = found_cols.get('account_col', 2) + 1
                if 'seq_col' not in found_cols:
                    found_cols['seq_col'] = 1
                
                return row_idx, found_cols
        
        # 默认配置
        return 9, {
            'seq_col': 1, 'account_col': 2, 'account_code2_col': 3,
            'opening_balance_col': 6, 'debit_amount_col': 7,
            'credit_amount_col': 8, 'closing_balance_col': 9
        }
    
    def _generate_transfer_report(self, results, output_folder):
        """生成搬运清单"""
        import pandas as pd
        
        records = []
        for r in results:
            record = {
                '公司名称': r.get('company', ''),
                '科目名称': r.get('subject', ''),
                '底稿文件': r['file'],
                '记录数': r.get('records', 0),
                '状态': r['status']
            }
            
            if r['status'] == 'skipped':
                record['状态'] = f"跳过: {r.get('reason', '')}"
            elif r['status'] == 'error':
                record['状态'] = f"失败: {r.get('reason', '')}"
            elif r['status'] == 'success':
                record['状态'] = '成功'
            
            records.append(record)
        
        if records:
            report_df = pd.DataFrame(records)
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            report_path = output_folder / f"搬运清单_{timestamp}.xlsx"
            report_df.to_excel(report_path, index=False)
            self.log(f"搬运清单已生成: {report_path}")
            return report_path
        return None
    
    def run_aging(self, archive_folder=None):
        """
        执行往来账龄分析
        
        Args:
            archive_folder: 底稿文件夹路径，默认使用配置中的路径
            
        Returns:
            dict: {'success': bool, 'total': int, 'success_count': int, 'error': str}
        """
        try:
            import sys
            skills_dir = Path(__file__).parent.parent.parent
            sys.path.insert(0, str(skills_dir))
            
            from 往来账龄分析.scripts.aging_analyzer import AgingAnalyzerEngine
            
            self.log("开始往来账龄分析...")
            
            folder = archive_folder or self.config.get('archive_folder')
            
            def log_handler(message, level):
                self.log(message, level)
            
            def progress_handler(current, total, subject):
                percent = int(current / total * 100)
                self.log(f"进度: {percent}% - 正在处理 {subject} ({current}/{total})")
            
            engine = AgingAnalyzerEngine(log_callback=log_handler)
            stats = engine.process_all(
                folder_path=Path(folder),
                progress_callback=progress_handler
            )
            
            self.log(f"账龄分析完成: 总科目 {stats['total']}, 成功 {stats['success']}, 失败 {stats['failed']}")
            
            return {
                'success': True,
                'total': stats['total'],
                'success_count': stats['success'],
                'failed_count': stats['failed']
            }
            
        except Exception as e:
            error_msg = f"账龄分析失败: {str(e)}"
            self.log(error_msg, 'ERROR')
            return {'success': False, 'error': error_msg}
    
    def _is_intercourse_subject(self, subject_name):
        """判断是否为往来科目"""
        if not subject_name:
            return False
        
        for keywords in self.INTERCOURSE_KEYWORDS.values():
            for keyword in keywords:
                if keyword in subject_name:
                    return True
        return False
    
    def has_intercourse_subjects(self):
        """检查是否存在往来科目"""
        return len(self.intercourse_archives) > 0
    
    def get_intercourse_subjects(self):
        """获取检测到的往来科目列表"""
        return self.intercourse_archives
    
    def run_full_workflow(self, skip_aging_confirm=False):
        """
        执行完整工作流程
        
        Args:
            skip_aging_confirm: 是否跳过账龄分析确认，直接执行
            
        Returns:
            dict: 各步骤的执行结果
        """
        results = {
            'cleaning': None,
            'transfer': None,
            'aging': None
        }
        
        # 步骤1：清洗
        self.log("="*60)
        self.log("【步骤1/3】科目余额表清洗")
        self.log("="*60)
        results['cleaning'] = self.run_cleaning()
        
        if not results['cleaning']['success']:
            self.log("清洗步骤失败，停止执行", 'ERROR')
            return results
        
        # 步骤2：搬运
        self.log("\n" + "="*60)
        self.log("【步骤2/3】底稿数据搬运")
        self.log("="*60)
        results['transfer'] = self.run_transfer()
        
        if not results['transfer']['success']:
            self.log("搬运步骤失败", 'ERROR')
            return results
        
        # 步骤3：账龄分析（如果是往来科目）
        if self.has_intercourse_subjects():
            self.log("\n" + "="*60)
            self.log("【步骤3/3】往来账龄分析")
            self.log("="*60)
            
            subjects = [a['subject'] for a in self.intercourse_archives]
            self.log(f"检测到往来科目: {', '.join(subjects)}")
            
            if skip_aging_confirm:
                do_aging = True
            else:
                # 这里返回一个标记，让GUI层弹出确认对话框
                results['awaiting_aging_confirm'] = True
                results['intercourse_subjects'] = subjects
                return results
            
            if do_aging:
                results['aging'] = self.run_aging()
        else:
            self.log("未检测到往来科目，跳过账龄分析")
        
        self.log("\n" + "="*60)
        self.log("【工作流执行完成】")
        self.log("="*60)
        
        return results


class ToolkitGUI:
    """财务底稿工具箱 GUI"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("财务底稿工具箱 v1.1")
        self.root.geometry("900x750")
        self.root.attributes('-topmost', True)  # 窗口置顶
        
        self.toolkit = FinancialToolkit()
        self.toolkit.log_callback = self.append_log
        
        self.executor = ThreadPoolExecutor(max_workers=1)
        
        self.setup_ui()
        self.load_config()
    
    def setup_ui(self):
        """设置UI界面"""
        # 主容器
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # ===== 路径配置区域 =====
        path_frame = ttk.LabelFrame(main_frame, text="路径配置", padding="10")
        path_frame.grid(row=0, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=5)
        path_frame.columnconfigure(1, weight=1)
        
        # 余额表文件夹
        ttk.Label(path_frame, text="余额表文件夹:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.balance_var = tk.StringVar()
        ttk.Entry(path_frame, textvariable=self.balance_var).grid(row=0, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(path_frame, text="浏览...", command=self.browse_balance).grid(row=0, column=2)
        
        # 对照表文件
        ttk.Label(path_frame, text="对照表文件:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.mapping_var = tk.StringVar()
        ttk.Entry(path_frame, textvariable=self.mapping_var).grid(row=1, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(path_frame, text="浏览...", command=self.browse_mapping).grid(row=1, column=2)
        
        # 底稿文件夹
        ttk.Label(path_frame, text="底稿文件夹:").grid(row=2, column=0, sticky=tk.W, pady=5)
        self.archive_var = tk.StringVar()
        ttk.Entry(path_frame, textvariable=self.archive_var).grid(row=2, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(path_frame, text="浏览...", command=self.browse_archive).grid(row=2, column=2)
        
        # 匹配清单
        ttk.Label(path_frame, text="匹配清单文件:").grid(row=3, column=0, sticky=tk.W, pady=5)
        self.matched_var = tk.StringVar()
        ttk.Entry(path_frame, textvariable=self.matched_var).grid(row=3, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(path_frame, text="浏览...", command=self.browse_matched).grid(row=3, column=2)
        
        # 关联方清单
        ttk.Label(path_frame, text="关联方清单:").grid(row=4, column=0, sticky=tk.W, pady=5)
        self.related_party_var = tk.StringVar()
        ttk.Entry(path_frame, textvariable=self.related_party_var).grid(row=4, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(path_frame, text="浏览...", command=self.browse_related_party).grid(row=4, column=2, padx=(0, 100))
        
        # 配置按钮（放在右侧，节省垂直空间）
        btn_frame = ttk.Frame(path_frame)
        btn_frame.grid(row=0, column=3, rowspan=5, sticky=(tk.N, tk.E), padx=10, pady=5)
        ttk.Button(btn_frame, text="保存配置", command=self.save_config, width=10).pack(pady=2)
        ttk.Button(btn_frame, text="加载配置", command=self.load_config, width=10).pack(pady=2)
        ttk.Separator(btn_frame, orient='horizontal').pack(fill='x', pady=5)
        self.topmost_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(btn_frame, text="窗口置顶", variable=self.topmost_var, 
                       command=self.toggle_topmost, width=10).pack(pady=2)
        
        # ===== 执行模式区域 =====
        mode_frame = ttk.LabelFrame(main_frame, text="执行模式", padding="10")
        mode_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=5)
        
        self.mode_var = tk.StringVar(value="full")
        ttk.Radiobutton(mode_frame, text="完整流程（清洗→搬运→账龄询问）", 
                       variable=self.mode_var, value="full").pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(mode_frame, text="仅清洗科目余额表", 
                       variable=self.mode_var, value="cleaning").pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(mode_frame, text="仅搬运底稿数据", 
                       variable=self.mode_var, value="transfer").pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(mode_frame, text="仅执行账龄分析", 
                       variable=self.mode_var, value="aging").pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(mode_frame, text="📊 报表取数与核对", 
                       variable=self.mode_var, value="report_check").pack(anchor=tk.W, pady=2)
        
        # 开始执行按钮
        ttk.Button(main_frame, text="开始执行", command=self.start_execution).grid(
            row=2, column=0, columnspan=3, pady=10)
        
        # ===== 日志区域 =====
        log_frame = ttk.LabelFrame(main_frame, text="处理日志", padding="10")
        log_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        main_frame.rowconfigure(3, weight=1)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=15, wrap=tk.WORD)
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.log_text.config(state=tk.DISABLED)
        
        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=5)
    
    def browse_balance(self):
        folder = filedialog.askdirectory(title="选择余额表文件夹")
        if folder:
            self.balance_var.set(folder)
            # 自动设置输出目录
            if not self.toolkit.config.get('output_folder'):
                self.toolkit.config['output_folder'] = str(Path(folder) / '清洗后')
    
    def browse_mapping(self):
        file = filedialog.askopenfilename(title="选择对照表", filetypes=[("Excel文件", "*.xlsx")])
        if file:
            self.mapping_var.set(file)
    
    def browse_archive(self):
        folder = filedialog.askdirectory(title="选择底稿文件夹")
        if folder:
            self.archive_var.set(folder)
    
    def browse_matched(self):
        file = filedialog.askopenfilename(title="选择匹配清单", filetypes=[("Excel文件", "*.xlsx")])
        if file:
            self.matched_var.set(file)
    
    def browse_related_party(self):
        file = filedialog.askopenfilename(title="选择关联方清单", filetypes=[("Excel文件", "*.xlsx *.xls")])
        if file:
            self.related_party_var.set(file)
            self.append_log(f"已选择关联方清单: {file}")
    
    def toggle_topmost(self):
        """切换窗口置顶状态"""
        self.root.attributes('-topmost', self.topmost_var.get())
    
    def load_config(self):
        """加载配置到界面"""
        if self.toolkit.load_config():
            self.balance_var.set(self.toolkit.config.get('balance_folder', ''))
            self.mapping_var.set(self.toolkit.config.get('mapping_file', ''))
            self.archive_var.set(self.toolkit.config.get('archive_folder', ''))
            self.matched_var.set(self.toolkit.config.get('matched_file', ''))
            self.related_party_var.set(self.toolkit.config.get('related_party_file', ''))
            self.append_log("配置已加载")
        else:
            self.append_log("未找到配置文件或加载失败")
    
    def save_config(self):
        """保存界面配置"""
        self.toolkit.config['balance_folder'] = self.balance_var.get()
        self.toolkit.config['mapping_file'] = self.mapping_var.get()
        self.toolkit.config['archive_folder'] = self.archive_var.get()
        self.toolkit.config['matched_file'] = self.matched_var.get()
        self.toolkit.config['related_party_file'] = self.related_party_var.get()
        
        if self.toolkit.save_config():
            self.append_log("配置已保存")
            messagebox.showinfo("成功", "配置已保存")
        else:
            messagebox.showerror("错误", "配置保存失败")
    
    def append_log(self, message, level='INFO'):
        """添加日志到文本框"""
        import datetime
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        log_line = f"[{timestamp}] [{level}] {message}\n"
        
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, log_line)
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
    
    def start_execution(self):
        """开始执行"""
        # 更新配置
        self.toolkit.config['balance_folder'] = self.balance_var.get()
        self.toolkit.config['mapping_file'] = self.mapping_var.get()
        self.toolkit.config['archive_folder'] = self.archive_var.get()
        self.toolkit.config['matched_file'] = self.matched_var.get()
        self.toolkit.config['related_party_file'] = self.related_party_var.get()
        
        # 验证路径
        valid, errors = self.toolkit.validate_paths()
        if not valid:
            messagebox.showerror("路径错误", "\n".join(errors))
            return
        
        mode = self.mode_var.get()
        self.status_var.set("正在执行...")
        
        # 在后台线程执行
        self.executor.submit(self._execute_workflow, mode)
    
    def _execute_workflow(self, mode):
        """在后台执行工作流"""
        try:
            if mode == 'full':
                results = self.toolkit.run_full_workflow(skip_aging_confirm=False)
                
                # 检查是否需要确认账龄分析
                if results.get('awaiting_aging_confirm'):
                    subjects = results.get('intercourse_subjects', [])
                    self.root.after(0, self._ask_aging_confirm, subjects)
                    
            elif mode == 'cleaning':
                self.toolkit.run_cleaning()
            elif mode == 'transfer':
                self.toolkit.run_transfer()
            elif mode == 'aging':
                self.toolkit.run_aging()
            elif mode == 'report_check':
                self.root.after(0, self._launch_report_check)
            
            self.root.after(0, lambda: self.status_var.set("执行完成"))
            
        except Exception as e:
            self.root.after(0, lambda: self.append_log(f"执行错误: {str(e)}", 'ERROR'))
            self.root.after(0, lambda: self.status_var.set("执行出错"))
    
    def _ask_aging_confirm(self, subjects):
        """询问是否执行账龄分析"""
        subject_str = ", ".join(subjects)
        result = messagebox.askyesno(
            "账龄分析确认",
            f"检测到以下往来科目需要账龄分析:\n\n{subject_str}\n\n是否执行账龄分析？"
        )
        
        if result:
            self.status_var.set("正在执行账龄分析...")
            self.executor.submit(self._run_aging)
    
    def _run_aging(self):
        """执行账龄分析"""
        try:
            self.toolkit.run_aging()
            self.root.after(0, lambda: self.status_var.set("账龄分析完成"))
        except Exception as e:
            self.root.after(0, lambda: self.append_log(f"账龄分析错误: {str(e)}", 'ERROR'))
            self.root.after(0, lambda: self.status_var.set("账龄分析出错"))
    
    def _launch_report_check(self):
        """启动报表取数与核对"""
        try:
            # 动态导入报表取数模块
            import sys
            skills_dir = Path(__file__).parent.parent.parent
            sys.path.insert(0, str(skills_dir))
            
            from 报表取数与核对.scripts.report_gui import ReportCheckApp
            
            # 创建新窗口
            report_window = tk.Toplevel(self.root)
            report_window.title("报表取数与核对")
            report_window.geometry("850x700")
            
            # 居中显示
            report_window.update_idletasks()
            x = self.root.winfo_x() + (self.root.winfo_width() - 850) // 2
            y = self.root.winfo_y() + (self.root.winfo_height() - 700) // 2
            report_window.geometry(f"850x700+{x}+{y}")
            
            # 创建应用
            app = ReportCheckApp(report_window)
            
            self.status_var.set("报表取数窗口已打开")
            
        except Exception as e:
            messagebox.showerror("错误", f"启动报表取数模块失败:\n{str(e)}")
            self.append_log(f"启动报表取数失败: {str(e)}", 'ERROR')
            self.status_var.set("启动失败")


def run_toolkit_gui():
    """启动工具箱 GUI"""
    root = tk.Tk()
    app = ToolkitGUI(root)
    root.mainloop()


if __name__ == "__main__":
    run_toolkit_gui()
