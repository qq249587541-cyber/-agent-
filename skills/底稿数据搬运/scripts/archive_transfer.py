"""
底稿数据搬运脚本 - 完整版
自动识别工作表、表头、列，将科目余额表数据搬运到对应底稿文件中

功能特性：
1. 匹配清单校验（ValidationEngine）
2. 动态表头识别
3. 后台线程处理
4. GUI图形界面
5. 搬运清单生成
"""
from __future__ import annotations
import pandas as pd
import logging
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union, Callable, Any
from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum, auto
from queue import Queue, Empty
from concurrent.futures import ThreadPoolExecutor
import time
import re
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import range_boundaries

logger = logging.getLogger(__name__)

# ============ 配置常量 ============

# 往来科目配置（与项目config.py保持一致）
INTERCOURSE_SUBJECT_CONFIG = {
    # 资产类往来科目（借方增加，贷方减少）
    '应收账款': {
        'keywords': ['应收', '应收账款'],
        'aliases': ['应收账款', '应收款项'],
        'category': 'asset'
    },
    '预付账款': {
        'keywords': ['预付', '预付款', '预付账款'],
        'aliases': ['预付账款', '预付款项'],
        'category': 'asset'
    },
    '其他应收款': {
        'keywords': ['其他应收', '其他应收款'],
        'aliases': ['其他应收款', '其他应收'],
        'category': 'asset'
    },
    # 负债类往来科目（贷方增加，借方减少）
    '应付账款': {
        'keywords': ['应付', '应付款', '应付账款'],
        'aliases': ['应付账款', '应付款项'],
        'category': 'liability'
    },
    '预收账款': {
        'keywords': ['预收', '预收账款'],
        'aliases': ['预收账款'],
        'category': 'liability'
    },
    '合同负债': {
        'keywords': ['合同负债', '合同负债款'],
        'aliases': ['合同负债'],
        'category': 'liability'
    },
    '其他应付款': {
        'keywords': ['其他应付', '其他应付款'],
        'aliases': ['其他应付款', '其他应付'],
        'category': 'liability'
    }
}

# 工作表名称匹配模式
SHEET_NAME_PATTERNS = {
    'audit_table': ['审定表', '审定'],
    'detail_current': ['明细表-本年', '明细表本年', '本年明细', '明细表'],
    'detail_last': ['明细表-上年', '明细表上年', '上年明细']
}

# 表头关键词配置（用于动态识别）
HEADER_KEYWORDS = {
    'seq_col': ['序号', 'No', '编号', '行号'],
    'account_col': ['账户名称', '往来单位', '客户名称', '供应商', '单位名称'],
    'account_code2_col': ['账户代码2', '科目代码2', '辅助核算代码', '客户代码'],
    'opening_balance_col': ['期初余额', '期初数', '年初余额'],
    'debit_amount_col': ['借方金额', '借方发生额', '借方', '本期增加'],
    'credit_amount_col': ['贷方金额', '贷方发生额', '贷方', '本期减少'],
    'closing_balance_col': ['期末余额', '期末数', '年末余额']
}

# 数据筛选时排除的关键词
INVALID_KEYWORDS = [
    '合计', '小计', '序号', '账户名称', '项目名称',
    '编制', '复核', '日期', '总计'
]


class EventType(Enum):
    """事件类型"""
    PROGRESS = auto()
    CONFIRM_REQUEST = auto()
    COMPLETE = auto()
    ERROR = auto()
    SKIP = auto()


@dataclass
class TransferEvent:
    """传输事件"""
    type: EventType
    payload: Dict[str, Any] = field(default_factory=dict)


@dataclass
class TransferTask:
    """传输任务"""
    archive_path: Path
    subject_name: str
    subject_info: Dict[str, Any]
    filtered_data: Optional[pd.DataFrame] = None
    status: str = "pending"


# ============ 核心类 ============

class ValidationEngine:
    """
    匹配清单校验引擎
    
    功能：
    1. 加载匹配清单文件
    2. 校验科目是否在匹配清单中
    3. 校验匹配状态
    """
    
    def __init__(self, matched_subjects_path: Path) -> None:
        self.matched_subjects_path = matched_subjects_path
        self._matched_data: Optional[Dict] = None
        self._load_error: Optional[str] = None
    
    def load(self) -> Tuple[bool, str]:
        """加载匹配清单文件"""
        if not self.matched_subjects_path.exists():
            self._load_error = "匹配清单文件已丢失，请重新选择"
            return False, self._load_error
        
        try:
            df = pd.read_excel(self.matched_subjects_path, header=0, index_col=None)
            self._matched_data = {}
            for _, row in df.iterrows():
                subject_name = str(row.get('科目名称', '')).strip()
                if subject_name:
                    self._matched_data[subject_name] = {
                        '余额表科目编码': str(row.get('余额表科目编码', '')),
                        '期末余额': float(row.get('期末余额', 0)) if pd.notna(row.get('期末余额')) else 0,
                        '匹配状态': str(row.get('匹配状态', '')).strip()
                    }
            return True, f'加载成功，共 {len(self._matched_data)} 个科目'
        except Exception as e:
            self._load_error = f'读取匹配清单失败：{str(e)}'
            return False, self._load_error
    
    def validate(self, subject_name: str) -> Tuple[bool, str, Optional[Dict]]:
        """校验科目是否在匹配清单中"""
        if self._matched_data is None:
            success, msg = self.load()
            if not success:
                return False, msg, None
        
        subject_info = self._matched_data.get(subject_name)
        if not subject_info:
            self._log_skip(subject_name, '科目不在匹配清单中')
            return False, f'科目 \'{subject_name}\' 不在匹配清单中，已跳过', None
        
        match_status = subject_info.get('匹配状态', '')
        if match_status not in ['已匹配', '成功']:
            self._log_skip(subject_name, f'匹配状态为：{match_status}')
            return False, f'科目 \'{subject_name}\' 匹配状态为\'{match_status}\'，已跳过', None
        
        return True, '校验通过', subject_info
    
    def _log_skip(self, subject_name: str, reason: str) -> None:
        """记录跳过的科目"""
        log_path = self.matched_subjects_path.parent / 'skipped_archives.log'
        timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        with open(log_path, 'a', encoding='utf-8') as f:
            f.write(f'[{timestamp}] 科目: {subject_name}, 原因: {reason}\n')


class ArchiveProcessor:
    """
    后台处理器（工作线程）
    
    功能：
    1. 加载科目余额表
    2. 遍历处理底稿文件
    3. 生成搬运清单
    """
    
    def __init__(
        self,
        balance_file_path: Path,
        archive_files: List[Path],
        matched_json_path: Path,
        callback_queue: Queue[TransferEvent]
    ) -> None:
        self.balance_file_path = balance_file_path
        self.archive_files = archive_files
        self.matched_json_path = matched_json_path
        self.callback_queue = callback_queue
        
        self.balance_data: Optional[pd.DataFrame] = None
        self.validation_engine: Optional[ValidationEngine] = None
        self.transfer_records: List[Dict[str, Any]] = []
    
    def _send_event(self, event_type: EventType, payload: Dict[str, Any] = None) -> None:
        """发送事件到主线程"""
        self.callback_queue.put(TransferEvent(type=event_type, payload=payload or {}))
    
    def process_all(self) -> None:
        """处理所有底稿"""
        try:
            self._send_event(EventType.PROGRESS, {'message': '步骤1：加载科目余额表...'})
            self.balance_data = self._load_balance_sheet()
            
            self._send_event(EventType.PROGRESS, {'message': '步骤2.5：加载匹配清单...'})
            self.validation_engine = ValidationEngine(self.matched_json_path)
            success, msg = self.validation_engine.load()
            if not success:
                self._send_event(EventType.ERROR, {'message': msg})
                return
            self._send_event(EventType.PROGRESS, {'message': f'匹配清单加载成功：{msg}'})
            
            for i, archive_path in enumerate(self.archive_files):
                self._send_event(EventType.PROGRESS, {
                    'message': f'处理第 {i+1}/{len(self.archive_files)} 个：{archive_path.name}'
                })
                success = self._process_single_archive(archive_path)
                if not success:
                    continue
            
            if self.transfer_records:
                report_path = self._generate_transfer_report()
                self._send_event(EventType.COMPLETE, {
                    'message': f'处理完成！共搬运 {len(self.transfer_records)} 个科目',
                    'report_path': str(report_path) if report_path else None,
                    'records': self.transfer_records
                })
            else:
                self._send_event(EventType.COMPLETE, {
                    'message': '处理完成，没有科目被搬运（可能都不在匹配清单中）',
                    'records': []
                })
        
        except Exception as e:
            logger.exception('后台处理失败')
            self._send_event(EventType.ERROR, {'message': str(e)})
    
    def _process_single_archive(self, archive_path: Path) -> bool:
        """处理单个底稿"""
        filename = archive_path.name
        
        subject_name = self._recognize_subject(filename)
        if not subject_name:
            self._send_event(EventType.SKIP, {
                'archive': filename, 'reason': '无法识别科目类型'
            })
            return False
        
        is_valid, reason, subject_info = self.validation_engine.validate(subject_name)
        if not is_valid:
            self._send_event(EventType.SKIP, {
                'archive': filename, 'subject': subject_name, 'reason': reason
            })
            return False
        
        try:
            structure = self._read_archive_structure(archive_path)
            if not structure.get('detail_current'):
                self._send_event(EventType.SKIP, {
                    'archive': filename, 'reason': '缺少明细表-本年工作表'
                })
                return False
        except Exception as e:
            self._send_event(EventType.SKIP, {
                'archive': filename, 'reason': f'读取底稿结构失败：{e}'
            })
            return False
        
        try:
            filtered_data = self._filter_data(subject_name)
            if filtered_data is None or filtered_data.empty:
                self._send_event(EventType.SKIP, {
                    'archive': filename, 'subject': subject_name,
                    'reason': '没有符合条件的明细数据'
                })
                return False
        except Exception as e:
            self._send_event(EventType.SKIP, {
                'archive': filename, 'reason': f'筛选数据失败：{e}'
            })
            return False
        
        task = TransferTask(archive_path, subject_name, subject_info, filtered_data)
        
        confirm_result = {'confirmed': None}
        
        def on_confirm(result: bool):
            confirm_result['confirmed'] = result
        
        self._send_event(EventType.CONFIRM_REQUEST, {'task': task, 'callback': on_confirm})
        
        # 等待用户确认（最多300秒）
        max_wait = 300
        waited = 0
        while waited < max_wait:
            if confirm_result['confirmed'] is not None:
                break
            time.sleep(0.1)
            waited += 0.1
        
        if confirm_result['confirmed'] is not True:
            self._send_event(EventType.PROGRESS, {'message': f'用户取消搬运：{filename}'})
            return False
        
        try:
            success = self._write_archive(archive_path, filtered_data)
            if not success:
                return False
            
            # 记录搬运
            record = {
                'subject_name': subject_name,
                'archive_name': filename,
                'record_count': len(filtered_data),
                'closing_balance': subject_info.get('期末余额', 0),
                'backup_name': '',
                'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            }
            self.transfer_records.append(record)
            
            self._send_event(EventType.PROGRESS, {
                'message': f'✓ 完成：{subject_name} ({len(filtered_data)}条)'
            })
            return True
        
        except Exception as e:
            self._send_event(EventType.ERROR, {'message': f'写入失败：{e}'})
            return False
    
    def _load_balance_sheet(self) -> pd.DataFrame:
        """加载科目余额表"""
        df = pd.read_excel(self.balance_file_path, header=0, index_col=None)
        logger.info(f'加载余额表：{len(df)} 行')
        return df
    
    def _recognize_subject(self, filename: str) -> Optional[str]:
        """识别科目类型"""
        for subject_name, cfg in INTERCOURSE_SUBJECT_CONFIG.items():
            keywords = cfg.get('keywords', [])
            for keyword in keywords:
                if keyword in filename:
                    return subject_name
        return None
    
    def _read_archive_structure(self, archive_path: Path) -> Dict:
        """读取底稿结构"""
        wb = load_workbook(archive_path, data_only=False, read_only=True)
        structure = {'audit_table': None, 'detail_current': None, 'detail_last': None}
        
        for sheet_name in wb.sheetnames:
            sheet_lower = sheet_name.lower()
            for keyword in SHEET_NAME_PATTERNS['audit_table']:
                if keyword.lower() in sheet_lower:
                    structure['audit_table'] = sheet_name
            for keyword in SHEET_NAME_PATTERNS['detail_current']:
                if keyword.lower() in sheet_lower:
                    structure['detail_current'] = sheet_name
            for keyword in SHEET_NAME_PATTERNS['detail_last']:
                if keyword.lower() in sheet_lower:
                    structure['detail_last'] = sheet_name
        
        wb.close()
        return structure
    
    def _filter_data(self, subject_name: str) -> pd.DataFrame:
        """筛选往来明细（保留账户代码2为空的情况）"""
        df = self.balance_data
        
        col_report_subject = self._find_column(df, ['报表科目名称'])
        col_account_name = self._find_column(df, ['账户名称'])
        col_account_code2 = self._find_column(df, ['账户代码2'])
        col_opening = self._find_column(df, ['期初余额'])
        col_debit = self._find_column(df, ['借方金额'])
        col_credit = self._find_column(df, ['贷方金额'])
        col_closing = self._find_column(df, ['期末余额'])
        
        aliases = INTERCOURSE_SUBJECT_CONFIG[subject_name]['aliases']
        mask1 = df[col_report_subject].isin(aliases)
        df = df[mask1].copy()
        
        if df.empty:
            return df
        
        df[col_account_name] = df[col_account_name].astype(str).str.strip()
        mask2 = (
            df[col_account_name].notna()
            & (df[col_account_name] != '')
            & (df[col_account_name] != 'nan')
        )
        df = df[mask2].copy()
        
        if df.empty:
            return df
        
        for keyword in INVALID_KEYWORDS:
            df = df[~df[col_account_name].str.contains(keyword, na=False)]
        
        result = pd.DataFrame({
            '账户名称': df[col_account_name],
            '账户代码2': df[col_account_code2].fillna('').astype(str).str.strip(),
            '期初余额': pd.to_numeric(df[col_opening], errors='coerce').fillna(0),
            '借方金额': pd.to_numeric(df[col_debit], errors='coerce').fillna(0),
            '贷方金额': pd.to_numeric(df[col_credit], errors='coerce').fillna(0),
            '期末余额': pd.to_numeric(df[col_closing], errors='coerce').fillna(0),
        }).reset_index(drop=True)
        
        # 按"账户名称" + "账户代码2"分组聚合
        result = result.groupby(['账户名称', '账户代码2'], as_index=False).agg({
            '期初余额': 'sum', '借方金额': 'sum', '贷方金额': 'sum', '期末余额': 'sum'
        })
        
        return result
    
    def _find_column(self, df: pd.DataFrame, possible_names: List[str]) -> str:
        """查找列"""
        for col in df.columns:
            col_str = str(col).strip()
            for name in possible_names:
                if name in col_str:
                    return col
        raise ValueError(f'找不到列：{possible_names}')
    
    def _detect_header_row(self, ws) -> Tuple[int, Dict[str, int]]:
        """
        动态检测表头行：扫描前15行，找到同时包含核心列名的行
        """
        max_scan_rows = min(15, ws.max_row)
        
        # 核心必需列
        core_columns = [
            'account_col', 'opening_balance_col', 'debit_amount_col',
            'credit_amount_col', 'closing_balance_col'
        ]
        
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
            
            # 检查是否包含所有核心列
            if all(col in found_cols for col in core_columns):
                if 'account_code2_col' not in found_cols:
                    found_cols['account_code2_col'] = found_cols.get('account_col', 2) + 1
                if 'seq_col' not in found_cols:
                    found_cols['seq_col'] = 1
                
                print(f'✓ 在第{row_idx}行识别到完整表头')
                return row_idx, found_cols
        
        # 默认配置
        print('⚠ 未识别到动态表头，使用默认第9行')
        return 9, {
            'seq_col': 1, 'account_col': 2, 'account_code2_col': 3,
            'opening_balance_col': 6, 'debit_amount_col': 7,
            'credit_amount_col': 8, 'closing_balance_col': 9
        }
    
    def _write_archive(self, archive_path: Path, data: pd.DataFrame) -> bool:
        """写入底稿（动态表头识别）"""
        wb = load_workbook(archive_path)
        
        # 查找明细表
        detail_sheet_name = None
        for sheet_name in wb.sheetnames:
            sheet_lower = sheet_name.lower()
            for keyword in SHEET_NAME_PATTERNS['detail_current']:
                if keyword.lower() in sheet_lower:
                    detail_sheet_name = sheet_name
                    break
            if detail_sheet_name:
                break
        
        if not detail_sheet_name:
            return False
        
        ws = wb[detail_sheet_name]
        
        # 动态识别表头行和列位置
        header_row, col_mapping = self._detect_header_row(ws)
        start_row = header_row + 1
        
        print(f'表头在第{header_row}行，数据从第{start_row}行开始写入')
        
        # 写入数据
        for idx, row in data.iterrows():
            target_row = start_row + idx
            
            # 处理合并单元格
            for col_key in col_mapping.keys():
                col_idx = col_mapping[col_key]
                cell = ws.cell(row=target_row, column=col_idx)
                if isinstance(cell, MergedCell):
                    for merged_range in list(ws.merged_cells.ranges):
                        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
                        if min_row <= target_row <= max_row and min_col <= col_idx <= max_col:
                            ws.unmerge_cells(str(merged_range))
                            break
            
            # 写入各列数据
            ws.cell(row=target_row, column=col_mapping['seq_col']).value = idx + 1
            ws.cell(row=target_row, column=col_mapping['account_col']).value = row['账户名称']
            ws.cell(row=target_row, column=col_mapping['account_code2_col']).value = (
                row['账户代码2'] if row['账户代码2'] else ''
            )
            
            # 写入金额列
            amount_cols = [
                ('期初余额', 'opening_balance_col'), ('借方金额', 'debit_amount_col'),
                ('贷方金额', 'credit_amount_col'), ('期末余额', 'closing_balance_col')
            ]
            
            for col_name, col_key in amount_cols:
                val = row[col_name]
                cell = ws.cell(row=target_row, column=col_mapping[col_key])
                cell.value = float(val) if pd.notna(val) else 0
                cell.number_format = '#,##0.00'
        
        wb.save(archive_path)
        return True
    
    def _generate_transfer_report(self) -> Optional[Path]:
        """生成搬运清单"""
        try:
            import winreg
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r'Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders'
            ) as key:
                desktop = winreg.QueryValueEx(key, 'Desktop')[0]
        except:
            desktop = str(Path.home() / 'Desktop')
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f'往来科目搬运清单_{timestamp}.xlsx'
        output_path = Path(desktop) / filename
        
        df = pd.DataFrame(self.transfer_records)
        
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='搬运清单', index=False)
            worksheet = writer.sheets['搬运清单']
            column_widths = [15, 40, 12, 15, 40, 20]
            for i, width in enumerate(column_widths, 1):
                worksheet.column_dimensions[chr(64 + i)].width = width
        
        return output_path


class IntercourseTransferApp:
    """
    GUI主控制器
    
    提供图形界面用于：
    1. 选择科目余额表
    2. 选择底稿文件夹
    3. 选择匹配清单
    4. 显示处理进度
    5. 用户确认弹窗
    """
    
    def __init__(self, master: tk.Tk) -> None:
        self.master = master
        self.master.title('搬运往来科目明细（完整版）')
        self.master.geometry('650x550')
        
        self.executor = ThreadPoolExecutor(max_workers=1)
        self.callback_queue: Queue[TransferEvent] = Queue()
        
        self.balance_file_path: Optional[Path] = None
        self.archive_folder: Optional[Path] = None
        self.archive_files: List[Path] = []
        self.matched_json_path: Optional[Path] = None
        
        self._confirm_callback: Optional[Callable[[bool], None]] = None
        
        self._build_ui()
        self._check_queue()
    
    def _build_ui(self) -> None:
        """构建UI"""
        tk.Label(
            self.master, text='搬运往来科目明细', font=('微软雅黑', 16, 'bold')
        ).pack(pady=10)
        
        file_frame = tk.LabelFrame(self.master, text='文件选择', padx=10, pady=10)
        file_frame.pack(pady=10, padx=20, fill=tk.X)
        
        tk.Button(
            file_frame, text='步骤1：选择科目余额表',
            command=self._select_balance_sheet, width=30
        ).pack(pady=5)
        self.lbl_balance = tk.Label(file_frame, text='未选择', fg='gray')
        self.lbl_balance.pack()
        
        tk.Button(
            file_frame, text='步骤2：选择底稿文件夹',
            command=self._select_archive_folder, width=30
        ).pack(pady=5)
        self.lbl_archive = tk.Label(file_frame, text='未选择', fg='gray')
        self.lbl_archive.pack()
        
        tk.Button(
            file_frame, text='步骤2.5：选择匹配清单文件',
            command=self._select_matched_subjects, width=30
        ).pack(pady=5)
        self.lbl_matched = tk.Label(file_frame, text='未选择', fg='gray')
        self.lbl_matched.pack()
        
        tk.Label(self.master, text='处理进度：', font=('微软雅黑', 10, 'bold')).pack(pady=(10, 0))
        self.progress_text = tk.Text(
            self.master, height=10, width=75, state=tk.DISABLED
        )
        self.progress_text.pack(pady=5, padx=20)
        
        self.btn_start = tk.Button(
            self.master, text='开始处理', command=self._start_transfer,
            width=25, bg='#4CAF50', fg='white',
            font=('微软雅黑', 10, 'bold'), state=tk.DISABLED
        )
        self.btn_start.pack(pady=10)
    
    def _select_balance_sheet(self) -> None:
        """步骤1：选择余额表"""
        path = filedialog.askopenfilename(
            title='步骤1：选择清洗后科目余额表',
            filetypes=[('Excel文件', '*.xlsx *.xls *.xlsm')]
        )
        if path:
            self.balance_file_path = Path(path)
            self.lbl_balance.config(text=self.balance_file_path.name, fg='green')
            self._log(f'已选择余额表：{self.balance_file_path.name}')
            self._check_can_start()
    
    def _select_archive_folder(self) -> None:
        """步骤2：选择底稿文件夹"""
        folder = filedialog.askdirectory(title='步骤2：选择底稿文件夹')
        if not folder:
            return
        
        folder_path = Path(folder)
        
        all_excel = (
            list(folder_path.glob('*.xlsx')) +
            list(folder_path.glob('*.xls')) +
            list(folder_path.glob('*.xlsm'))
        )
        
        filtered = []
        for f in all_excel:
            name_lower = f.name.lower()
            if (
                '匹配清单' not in f.name
                and 'matched_subjects' not in name_lower
                and '搬运清单' not in f.name
                and '清单' not in f.name
                and not name_lower.startswith('~$')
                and not name_lower.startswith('.')
            ):
                filtered.append(f)
        
        if not filtered:
            messagebox.showwarning('提示', '所选文件夹中没有有效的底稿文件')
            return
        
        self.archive_folder = folder_path
        self.archive_files = filtered
        
        self.lbl_archive.config(
            text=f'{folder_path.name} ({len(filtered)}个文件)', fg='green'
        )
        self._log(f'已选择底稿文件夹：{folder_path.name}，共 {len(filtered)} 个文件')
        self._check_can_start()
    
    def _select_matched_subjects(self) -> None:
        """步骤2.5：选择匹配清单文件"""
        file_path = filedialog.askopenfilename(
            title='步骤2.5：请选择匹配清单文件 (Excel格式)',
            filetypes=[('Excel文件', '*.xlsx *.xls *.xlsm'), ('所有文件', '*.*')]
        )
        
        if not file_path:
            messagebox.showerror('错误', '必须先选择匹配清单文件才能继续')
            return
        
        path = Path(file_path)
        
        if path.suffix.lower() not in ['.xlsx', '.xls', '.xlsm']:
            messagebox.showerror('错误', '请选择 Excel 格式的匹配清单文件')
            return
        
        try:
            df = pd.read_excel(path, header=0, index_col=None)
            subject_count = len(df)
            
            self.matched_json_path = path
            
            self.lbl_matched.config(
                text=f'已加载匹配清单：{path.name}\n待处理科目：{subject_count}个',
                fg='green'
            )
            self._log(f'已加载匹配清单：{path.name}，包含 {subject_count} 个科目')
            self._check_can_start()
        
        except Exception as e:
            messagebox.showerror('错误', f'匹配清单文件格式错误：{str(e)}')
    
    def _check_can_start(self) -> None:
        """检查是否可以开始"""
        if self.balance_file_path and self.archive_files and self.matched_json_path:
            self.btn_start.config(state=tk.NORMAL)
    
    def _log(self, message: str) -> None:
        """记录日志"""
        self.progress_text.config(state=tk.NORMAL)
        self.progress_text.insert(tk.END, f'{message}\n')
        self.progress_text.see(tk.END)
        self.progress_text.config(state=tk.DISABLED)
    
    def _start_transfer(self) -> None:
        """开始处理"""
        if not all([self.balance_file_path, self.archive_files, self.matched_json_path]):
            messagebox.showwarning('提示', '请先完成所有文件选择')
            return
        
        self.btn_start.config(state=tk.DISABLED)
        self._log('=' * 50)
        self._log('开始处理...')
        
        processor = ArchiveProcessor(
            self.balance_file_path,
            self.archive_files,
            self.matched_json_path,
            self.callback_queue
        )
        self.executor.submit(processor.process_all)
    
    def _check_queue(self) -> None:
        """轮询回调队列"""
        try:
            while not self.callback_queue.empty():
                event = self.callback_queue.get_nowait()
                self._handle_event(event)
        except Empty:
            pass
        self.master.after(100, self._check_queue)
    
    def _handle_event(self, event: TransferEvent) -> None:
        """处理事件"""
        if event.type == EventType.PROGRESS:
            self._log(event.payload.get('message', ''))
        
        elif event.type == EventType.SKIP:
            archive = event.payload.get('archive', '')
            reason = event.payload.get('reason', '')
            self._log(f'跳过：{archive} - {reason}')
        
        elif event.type == EventType.CONFIRM_REQUEST:
            self._show_confirm_dialog(event.payload)
        
        elif event.type == EventType.ERROR:
            msg = event.payload.get('message', '未知错误')
            self._log(f'错误：{msg}')
            messagebox.showerror('错误', msg)
            self.btn_start.config(state=tk.NORMAL)
        
        elif event.type == EventType.COMPLETE:
            msg = event.payload.get('message', '处理完成')
            report_path = event.payload.get('report_path')
            self._log(f'完成：{msg}')
            if report_path:
                self._log(f'搬运清单：{report_path}')
            messagebox.showinfo('完成', msg)
            self.btn_start.config(state=tk.NORMAL)
    
    def _show_confirm_dialog(self, payload: Dict) -> None:
        """显示确认弹窗"""
        task = payload.get('task')
        callback = payload.get('callback')
        
        if not task or not callback:
            callback(False)
            return
        
        preview = f'科目：{task.subject_name}\n'
        preview += f'底稿：{task.archive_path.name}\n'
        preview += f'数据条数：{len(task.filtered_data)}\n'
        
        closing_balance = task.subject_info.get('期末余额', 0)
        preview += f'匹配清单期末余额：{closing_balance:,.2f}\n\n'
        
        preview += '明细预览（前5条）：\n'
        for i, name in enumerate(task.filtered_data['账户名称'].head(5), 1):
            preview += f'{i}. {name}\n'
        if len(task.filtered_data) > 5:
            preview += f'... 等共 {len(task.filtered_data)} 条\n'
        
        result = messagebox.askyesno('步骤6：确认搬运', f'{preview}\n是否确认搬运？')
        callback(result)


# ============ 便捷函数 ============

def run_transfer_gui():
    """启动搬运GUI"""
    root = tk.Tk()
    app = IntercourseTransferApp(root)
    root.mainloop()


def process_transfer(
    balance_file: Union[str, Path],
    archive_folder: Union[str, Path],
    matched_subjects_file: Union[str, Path]
) -> Dict[str, Any]:
    """
    程序化处理入口（无GUI）
    
    Args:
        balance_file: 科目余额表文件路径
        archive_folder: 底稿文件夹路径
        matched_subjects_file: 匹配清单文件路径
    
    Returns:
        处理结果字典
    """
    balance_path = Path(balance_file)
    folder_path = Path(archive_folder)
    matched_path = Path(matched_subjects_file)
    
    # 获取所有Excel文件
    archive_files = []
    for ext in ['*.xlsx', '*.xls', '*.xlsm']:
        archive_files.extend(folder_path.glob(ext))
    
    # 过滤
    archive_files = [
        f for f in archive_files
        if '匹配清单' not in f.name
        and 'matched_subjects' not in f.name.lower()
        and '搬运清单' not in f.name
        and '清单' not in f.name
        and not f.name.startswith('~$')
        and not f.name.startswith('.')
    ]
    
    results = []
    
    # 加载余额表
    balance_df = pd.read_excel(balance_path, header=0, index_col=None)
    
    # 加载验证引擎
    validator = ValidationEngine(matched_path)
    success, msg = validator.load()
    if not success:
        return {'success': False, 'message': msg}
    
    for archive_path in archive_files:
        filename = archive_path.name
        
        # 识别科目
        subject_name = None
        for name, cfg in INTERCOURSE_SUBJECT_CONFIG.items():
            for keyword in cfg.get('keywords', []):
                if keyword in filename:
                    subject_name = name
                    break
            if subject_name:
                break
        
        if not subject_name:
            results.append({'file': filename, 'status': 'skipped', 'reason': '无法识别科目类型'})
            continue
        
        # 校验
        is_valid, reason, subject_info = validator.validate(subject_name)
        if not is_valid:
            results.append({'file': filename, 'status': 'skipped', 'reason': reason})
            continue
        
        # 筛选数据
        try:
            col_report = None
            col_account = None
            col_code2 = None
            col_opening = None
            col_debit = None
            col_credit = None
            col_closing = None
            
            for col in balance_df.columns:
                col_str = str(col).lower()
                if '报表科目' in col_str and '名称' in col_str:
                    col_report = col
                elif '账户名称' in col_str:
                    col_account = col
                elif '账户代码2' in col_str or '代码2' in col_str:
                    col_code2 = col
                elif '期初' in col_str and '余额' in col_str:
                    col_opening = col
                elif '借方' in col_str and ('金额' in col_str or '发生' in col_str):
                    col_debit = col
                elif '贷方' in col_str and ('金额' in col_str or '发生' in col_str):
                    col_credit = col
                elif '期末' in col_str and '余额' in col_str:
                    col_closing = col
            
            aliases = INTERCOURSE_SUBJECT_CONFIG[subject_name]['aliases']
            df = balance_df[balance_df[col_report].isin(aliases)].copy()
            
            if df.empty:
                results.append({'file': filename, 'status': 'skipped', 'reason': '没有符合条件的明细数据'})
                continue
            
            # 处理数据...
            result_data = pd.DataFrame({
                '账户名称': df[col_account].astype(str).str.strip(),
                '账户代码2': df[col_code2].fillna('').astype(str).str.strip() if col_code2 else '',
                '期初余额': pd.to_numeric(df[col_opening], errors='coerce').fillna(0),
                '借方金额': pd.to_numeric(df[col_debit], errors='coerce').fillna(0),
                '贷方金额': pd.to_numeric(df[col_credit], errors='coerce').fillna(0),
                '期末余额': pd.to_numeric(df[col_closing], errors='coerce').fillna(0),
            })
            
            results.append({
                'file': filename,
                'status': 'success',
                'subject': subject_name,
                'records': len(result_data)
            })
        
        except Exception as e:
            results.append({'file': filename, 'status': 'error', 'reason': str(e)})
    
    return {
        'success': True,
        'total': len(archive_files),
        'results': results
    }


if __name__ == '__main__':
    # 测试
    logging.basicConfig(level=logging.INFO)
    print('底稿数据搬运脚本已加载')
    print('使用 run_transfer_gui() 启动GUI界面')
