"""
科目余额表清洗脚本 - 完整版
提供标准化的科目余额表清洗功能，支持手动修复和财务报表对比

功能特性：
1. 列名标准化（暴力修改索引位置）
2. 提取报表科目编码（前4位）
3. 对照表匹配
4. 手动修复未匹配项（弹窗交互）
5. 一级科目汇总
6. 财务报表对比
"""
import pandas as pd
import logging
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union
import re
import tkinter as tk
from tkinter import simpledialog, messagebox

logger = logging.getLogger(__name__)

# ============ 配置常量 ============

# 列名映射配置
COLUMN_MAPPINGS = {
    'subject_code': '科目编码',           # A列（索引0）
    'financial_report_code': '财务报表科目编码',  # B列（索引1），提取前4位
    'report_subject_name': '报表科目名称',       # C列（索引2）
    'company_name': '公司名称',            # 插入到A列
    'opening_balance': '期初余额',         # E列（索引4）
    'debit_amount': '借方金额',           # F列
    'credit_amount': '贷方金额',          # G列
    'closing_balance': '期末余额',         # I列（索引8）
    'data_source': '取数来源',            # 对照表匹配
}

# 对照表必要列
MAPPING_REQUIRED_COLS = ['报表科目编码', '报表科目名称', '财务报表取数列']


# ============ 核心函数 ============

def standardize_amount(value) -> float:
    """
    标准化金额为数值类型
    
    支持格式：
    - 带逗号：1,234.56 → 1234.56
    - 括号负数：(100) → -100
    - 普通数字
    
    Args:
        value: 原始金额值
        
    Returns:
        标准化后的浮点数值
    """
    if pd.isna(value):
        return 0.0
    
    if isinstance(value, (int, float)):
        return float(value)
    
    value_str = str(value).strip()
    
    # 处理带逗号的数字
    value_str = value_str.replace(',', '')
    
    # 处理括号表示的负数
    if value_str.startswith('(') and value_str.endswith(')'):
        value_str = '-' + value_str[1:-1]
    
    try:
        return float(value_str)
    except ValueError:
        return 0.0


def extract_subject_code_4digit(account_code: str) -> str:
    """
    从科目编码提取前4位作为报表科目编码
    
    Args:
        account_code: 科目编码，如 "100101" 或 "1001.01"
        
    Returns:
        前4位编码，如 "1001"
    """
    if pd.isna(account_code):
        return ""
    
    code_str = str(account_code).strip()
    
    # 提取纯数字部分
    digits = re.sub(r'\D', '', code_str)
    
    # 返回前4位
    return digits[:4] if len(digits) >= 4 else digits


def read_balance_sheet(file_path: Union[str, Path],
                       sheet_name: Optional[str] = None,
                       header_row: int = 0) -> pd.DataFrame:
    """
    读取科目余额表
    
    Args:
        file_path: 文件路径
        sheet_name: 工作表名称，None则使用第一个
        header_row: 表头行索引，默认第0行
        
    Returns:
        DataFrame
    """
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f'文件不存在: {path}')
    
    try:
        if sheet_name:
            df = pd.read_excel(path, sheet_name=sheet_name, header=header_row, index_col=None)
        else:
            df = pd.read_excel(path, header=header_row, index_col=None)
        
        logger.info(f'成功读取: {path}, 共 {len(df)} 行, 列: {list(df.columns)}')
        return df
    except Exception as e:
        raise ValueError(f'读取科目余额表失败: {e}')


def standardize_columns(df: pd.DataFrame,
                        column_positions: Optional[Dict[int, str]] = None) -> pd.DataFrame:
    """
    暴力修改列名（基于索引位置）
    
    默认映射：
    - 索引0 → 科目编码
    - 索引4 → 期初余额
    - 索引5 → 借方金额
    - 索引6 → 贷方金额
    - 索引8 → 期末余额
    
    Args:
        df: 原始DataFrame
        column_positions: 自定义列位置映射
        
    Returns:
        列名标准化后的DataFrame
    """
    df = df.copy()
    cols = list(df.columns)
    
    # 默认位置映射
    default_positions = {
        0: COLUMN_MAPPINGS['subject_code'],
        4: COLUMN_MAPPINGS['opening_balance'],
        5: COLUMN_MAPPINGS['debit_amount'],
        6: COLUMN_MAPPINGS['credit_amount'],
        8: COLUMN_MAPPINGS['closing_balance'],
    }
    
    positions = column_positions or default_positions
    
    # 应用列名修改
    for idx, new_name in positions.items():
        if len(cols) > idx:
            old_name = cols[idx]
            cols[idx] = new_name
            logger.info(f'[列名标准化] 索引{idx}: \'{old_name}\' → \'{new_name}\'')
    
    df.columns = cols
    return df


def extract_financial_report_code(df: pd.DataFrame,
                                  source_col: str = '科目编码',
                                  target_col: str = '财务报表科目编码',
                                  insert_pos: int = 1) -> pd.DataFrame:
    """
    提取报表科目编码（前4位）并插入到指定位置
    
    Args:
        df: DataFrame
        source_col: 源列名
        target_col: 目标列名
        insert_pos: 插入位置，默认1（B列）
        
    Returns:
        处理后的DataFrame
    """
    df = df.copy()
    
    if source_col not in df.columns:
        raise ValueError(f'源列不存在: {source_col}')
    
    # 提取前4位
    report_codes = df[source_col].astype(str).apply(extract_subject_code_4digit)
    
    # 插入到指定位置
    df.insert(insert_pos, target_col, report_codes)
    logger.info(f'已插入列 \'{target_col}\' 到位置 {insert_pos}')
    
    return df


def add_report_subject_name_column(df: pd.DataFrame,
                                   target_col: str = '报表科目名称',
                                   insert_pos: int = 2) -> pd.DataFrame:
    """
    添加报表科目名称列（空列，后续填充）
    
    Args:
        df: DataFrame
        target_col: 列名
        insert_pos: 插入位置
        
    Returns:
        处理后的DataFrame
    """
    df = df.copy()
    df.insert(insert_pos, target_col, None)
    logger.info(f'已插入列 \'{target_col}\' 到位置 {insert_pos}')
    return df


def add_company_name_column(df: pd.DataFrame,
                            company_name: str,
                            target_col: str = '公司名称',
                            insert_pos: int = 0) -> pd.DataFrame:
    """
    添加公司名称列
    
    Args:
        df: DataFrame
        company_name: 公司名称
        target_col: 列名
        insert_pos: 插入位置
        
    Returns:
        处理后的DataFrame
    """
    df = df.copy()
    df.insert(insert_pos, target_col, company_name)
    logger.info(f'已插入列 \'{target_col}\'，值: {company_name}')
    return df


def match_mapping_table(df: pd.DataFrame,
                        mapping_df: pd.DataFrame,
                        code_col: str = '财务报表科目编码',
                        name_col: str = '报表科目名称',
                        source_col: str = '取数来源') -> pd.DataFrame:
    """
    匹配对照表，填充报表科目名称和取数来源
    
    Args:
        df: 科目余额表DataFrame
        mapping_df: 对照表DataFrame
        code_col: 匹配键列名
        name_col: 填充的科目名称列名
        source_col: 填充的取数来源列名
        
    Returns:
        匹配后的DataFrame
    """
    df = df.copy()
    
    # 验证对照表列
    missing_cols = [c for c in MAPPING_REQUIRED_COLS if c not in mapping_df.columns]
    if missing_cols:
        raise ValueError(f'对照表缺少必要列: {missing_cols}')
    
    # 创建映射字典
    name_dict = dict(zip(
        mapping_df['报表科目编码'].astype(str),
        mapping_df['报表科目名称']
    ))
    source_dict = dict(zip(
        mapping_df['报表科目编码'].astype(str),
        mapping_df['财务报表取数列']
    ))
    
    # 填充报表科目名称
    df[name_col] = df[code_col].astype(str).map(name_dict)
    
    # 填充取数来源
    df[source_col] = df[code_col].astype(str).map(source_dict).fillna('期末余额')
    
    matched_count = df[name_col].notna().sum()
    logger.info(f'对照表匹配: {matched_count}/{len(df)} 条成功')
    
    return df


def manual_fix_mapping(unmatched_codes: list, 
                       mapping_df: pd.DataFrame,
                       parent: Optional[tk.Tk] = None) -> pd.DataFrame:
    """
    弹窗让用户逐个修正未匹配的科目编码
    
    Args:
        unmatched_codes: 未匹配的科目编码列表
        mapping_df: 对照表DataFrame
        parent: 父窗口
        
    Returns:
        更新后的对照表DataFrame
    """
    if not unmatched_codes:
        return mapping_df
    
    # 创建临时根窗口
    if parent is None:
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
    else:
        root = parent
    
    new_mappings = []
    
    for code in unmatched_codes:
        name = simpledialog.askstring(
            '修正科目匹配',
            f'科目编码 {code} 未匹配到报表科目名称，请输入：',
            parent=root
        )
        
        if name:
            source = simpledialog.askstring(
                '选择取数来源',
                f'科目 {name} 的取数来源（期末余额/借方发生额/贷方发生额）：',
                initialvalue='期末余额',
                parent=root
            )
            
            new_mappings.append({
                '报表科目编码': code,
                '报表科目名称': name,
                '财务报表取数列': source if source else '期末余额'
            })
    
    if parent is None:
        root.destroy()
    
    if new_mappings:
        new_df = pd.DataFrame(new_mappings)
        updated_mapping = pd.concat([mapping_df, new_df], ignore_index=True)
        return updated_mapping
    
    return mapping_df


def clean_balance_sheet(file_path: Union[str, Path],
                        mapping_df: pd.DataFrame,
                        company_name: Optional[str] = None,
                        output_dir: Optional[Union[str, Path]] = None,
                        column_positions: Optional[Dict[int, str]] = None,
                        auto_fix: bool = False) -> Tuple[pd.DataFrame, Optional[pd.DataFrame]]:
    """
    清洗单个科目余额表（完整流程）
    
    执行顺序：
    1. 读取文件
    2. 暴力修改列名
    3. 插入财务报表科目编码（前4位）
    4. 插入报表科目名称列
    5. 匹配对照表
    6. 手动修复未匹配项（可选）
    7. 添加公司名称
    8. 保存文件
    
    Args:
        file_path: 原始文件路径
        mapping_df: 对照表DataFrame
        company_name: 公司名称，默认使用文件名
        output_dir: 输出目录
        column_positions: 自定义列位置映射
        auto_fix: 是否自动弹窗修复未匹配项
        
    Returns:
        (清洗后的DataFrame, 更新后的对照表DataFrame或None)
    """
    path = Path(file_path)
    updated_mapping = None
    
    # 1. 读取
    df = read_balance_sheet(path)
    
    # 2. 标准化列名
    df = standardize_columns(df, column_positions)
    
    # 3. 提取报表科目编码
    df = extract_financial_report_code(df)
    
    # 4. 添加报表科目名称列（空列）
    df = add_report_subject_name_column(df)
    
    # 5. 匹配对照表
    df = match_mapping_table(df, mapping_df)
    
    # 6. 检查并处理未匹配项
    unmatched_df = df[df['报表科目名称'].isna() | (df['报表科目名称'] == '')]
    unmatched_codes = unmatched_df['财务报表科目编码'].unique().tolist() if len(unmatched_df) > 0 else []
    
    if unmatched_codes:
        logger.info(f'发现 {len(unmatched_codes)} 个未匹配科目: {unmatched_codes}')
        
        if auto_fix:
            # 弹窗修复
            updated_mapping = manual_fix_mapping(unmatched_codes, mapping_df)
            
            # 使用新对照表重新匹配
            name_dict = dict(zip(
                updated_mapping['报表科目编码'].astype(str),
                updated_mapping['报表科目名称']
            ))
            source_dict = dict(zip(
                updated_mapping['报表科目编码'].astype(str),
                updated_mapping['财务报表取数列']
            ))
            
            df['报表科目名称'] = df['财务报表科目编码'].astype(str).map(name_dict)
            df['取数来源'] = df['财务报表科目编码'].astype(str).map(source_dict).fillna('期末余额')
    
    # 7. 添加公司名称
    if company_name is None:
        company_name = path.stem
    df = add_company_name_column(df, company_name)
    
    # 8. 保存
    if output_dir:
        output_path = Path(output_dir) / f'清洗后_{path.name}'
        output_path.parent.mkdir(parents=True, exist_ok=True)
        df.to_excel(output_path, index=False, engine='openpyxl')
        logger.info(f'清洗后文件已保存: {output_path}')
        
        # 如果有更新后的对照表，也保存
        if updated_mapping is not None:
            mapping_output_path = Path(output_dir) / '企业会计准则科目与报表项目对照表_更新.xlsx'
            updated_mapping.to_excel(mapping_output_path, index=False)
            logger.info(f'新对照表已保存: {mapping_output_path}')
    
    logger.info(f'清洗完成: {company_name}, 共 {len(df)} 条记录')
    return df, updated_mapping


def process_balance_folder(folder_path: Union[str, Path],
                           mapping_df: pd.DataFrame,
                           output_dir: Optional[Union[str, Path]] = None,
                           pattern: str = '*.xlsx',
                           auto_fix: bool = False) -> Tuple[pd.DataFrame, Path]:
    """
    批量处理文件夹中的所有科目余额表
    
    Args:
        folder_path: 文件夹路径
        mapping_df: 对照表DataFrame
        output_dir: 输出目录
        pattern: 文件匹配模式
        auto_fix: 是否自动修复未匹配项
        
    Returns:
        (合并后的DataFrame, 输出文件夹Path)
    """
    folder = Path(folder_path)
    if not folder.exists():
        raise FileNotFoundError(f'文件夹不存在: {folder}')
    
    if output_dir is None:
        output_dir = folder / '一级科目余额表'
    else:
        output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    
    # 查找文件
    files = list(folder.glob(pattern))
    # 排除已清洗的文件和各种中间结果文件
    exclude_prefixes = ['清洗后_', '~$']
    exclude_keywords = ['汇总结果', '对比结果', '汇总', '对比']
    
    def should_exclude(f):
        name = f.name
        # 排除以特定前缀开头的文件
        for prefix in exclude_prefixes:
            if name.startswith(prefix):
                return True
        # 排除包含特定关键词的文件
        for keyword in exclude_keywords:
            if keyword in name:
                return True
        return False
    
    files = [f for f in files if not should_exclude(f)]
    
    if not files:
        raise FileNotFoundError(f'文件夹中没有符合条件的Excel文件: {folder}')
    
    logger.info(f'找到 {len(files)} 个文件待处理')
    
    # 逐个处理
    all_data = []
    current_mapping = mapping_df.copy()
    
    for file_path in files:
        try:
            df, updated_mapping = clean_balance_sheet(
                file_path, current_mapping, 
                output_dir=output_dir, auto_fix=auto_fix
            )
            all_data.append(df)
            
            # 更新对照表（如果用户添加了新映射）
            if updated_mapping is not None:
                current_mapping = updated_mapping
        except Exception as e:
            logger.error(f'处理文件失败 {file_path}: {e}')
    
    # 合并
    if all_data:
        combined_df = pd.concat(all_data, ignore_index=True)
        logger.info(f'合并完成: 共 {len(combined_df)} 条记录')
        return combined_df, output_dir
    else:
        return pd.DataFrame(), output_dir


def group_by_subject(df: pd.DataFrame,
                     group_cols: Optional[List[str]] = None,
                     amount_cols: Optional[List[str]] = None) -> pd.DataFrame:
    """
    按科目分组汇总（一级科目汇总）
    
    汇总规则：
    1. 筛选一级科目（科目编码为4位）
    2. 按 group_cols 分组
    3. 根据取数来源决定取哪一列求和
    4. 删除金额为0的行
    
    Args:
        df: 清洗后的DataFrame
        group_cols: 分组列
        amount_cols: 金额列
        
    Returns:
        汇总后的DataFrame
    """
    if group_cols is None:
        group_cols = ['公司名称', '报表科目名称', '取数来源']
    if amount_cols is None:
        amount_cols = ['期初余额', '借方金额', '贷方金额', '期末余额']
    
    df = df.copy()
    
    # 确保取数来源列存在
    if '取数来源' not in df.columns:
        df['取数来源'] = '期末余额'
        logger.warning("缺少'取数来源'列，默认填充'期末余额'")
    
    # 筛选一级科目（科目编码为4位）
    is_first_level = df['科目编码'].astype(str).str.match(r'^\d{4}$')
    first_level_df = df[is_first_level].copy()
    
    logger.info(f'筛选一级科目: 保留 {len(first_level_df)} 条，过滤 {len(df) - len(first_level_df)} 条')
    
    if first_level_df.empty:
        logger.warning('没有一级科目数据')
        return pd.DataFrame(columns=['公司名称', '报表科目名称', '金额'])
    
    # 分组汇总
    result_rows = []
    grouped = first_level_df.groupby(group_cols, sort=False)
    
    for group_key, group in grouped:
        company, subject_name, source = group_key
        
        # 根据取数来源决定取哪一列
        if source == '期末余额':
            amount = group['期末余额'].sum()
        elif source == '期初余额':
            amount = group['期初余额'].sum()
        elif source in ['借方发生额', '借方金额']:
            amount = group['借方金额'].sum()
        elif source in ['贷方发生额', '贷方金额']:
            amount = group['贷方金额'].sum()
        else:
            amount = group['期末余额'].sum()
        
        result_rows.append({
            '公司名称': company,
            '报表科目名称': subject_name,
            '金额': amount
        })
    
    result_df = pd.DataFrame(result_rows)
    
    # 删除金额为0的行
    rows_before = len(result_df)
    result_df = result_df[abs(result_df['金额']) > 0.01]
    rows_deleted = rows_before - len(result_df)
    
    logger.info(f'汇总完成: {len(result_df)} 个科目，删除 {rows_deleted} 条金额为0')
    
    return result_df


def compare_with_report(balance_df: pd.DataFrame,
                        report_df: pd.DataFrame,
                        merge_cols: Optional[List[str]] = None) -> pd.DataFrame:
    """
    对比科目余额表汇总结果和财务报表
    
    Args:
        balance_df: 科目余额表汇总DataFrame（需包含公司名称、报表科目名称、金额列）
        report_df: 财务报表DataFrame（需包含公司名称、报表科目、金额列）
        merge_cols: 合并键列
        
    Returns:
        对比结果DataFrame（包含差异列）
    """
    if merge_cols is None:
        merge_cols = ['公司名称', '报表科目名称']
    
    # 标准化列名
    balance_cmp = balance_df.rename(columns={
        '报表科目名称': '财务报表名称',
        '金额': '金额-科目余额表'
    })
    
    # 尝试找到报表中的科目名称列
    report_subject_col = None
    for col in report_df.columns:
        if '科目' in str(col) and '名称' in str(col):
            report_subject_col = col
            break
    
    if report_subject_col is None:
        # 假设第一列是公司名称，第二列是科目名称
        report_subject_col = report_df.columns[1] if len(report_df.columns) > 1 else report_df.columns[0]
    
    report_cmp = report_df.rename(columns={
        report_subject_col: '财务报表名称',
        report_df.columns[-1]: '金额-财务报表'  # 假设最后一列是金额
    })
    
    # 外连接合并
    merged = balance_cmp.merge(
        report_cmp[['公司名称', '财务报表名称', '金额-财务报表']],
        on=['公司名称', '财务报表名称'],
        how='outer'
    )
    
    # 计算差异
    merged['差异'] = merged['金额-科目余额表'].fillna(0) - merged['金额-财务报表'].fillna(0)
    
    return merged


def save_comparison_report(compare_df: pd.DataFrame,
                           output_path: Union[str, Path],
                           highlight_diff: bool = True) -> Path:
    """
    保存对比报告
    
    Args:
        compare_df: 对比结果DataFrame
        output_path: 输出路径
        highlight_diff: 是否高亮差异
        
    Returns:
        输出文件路径
    """
    output_path = Path(output_path)
    
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        compare_df.to_excel(writer, sheet_name='对比结果', index=False)
        
        if highlight_diff:
            from openpyxl.styles import PatternFill
            
            worksheet = writer.sheets['对比结果']
            diff_col = None
            
            # 找到差异列
            for idx, col in enumerate(compare_df.columns, 1):
                if col == '差异':
                    diff_col = idx
                    break
            
            if diff_col:
                red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
                
                for row_idx in range(2, worksheet.max_row + 1):
                    cell = worksheet.cell(row=row_idx, column=diff_col)
                    if cell.value and abs(float(cell.value)) > 0.01:
                        cell.fill = red_fill
    
    logger.info(f'对比报告已保存: {output_path}')
    return output_path


# ============ GUI入口 ============

def run_cleaning_gui():
    """启动清洗GUI"""
    root = tk.Tk()
    root.title('科目余额表清洗工具')
    root.geometry('600x500')
    root.resizable(False, False)
    
    # 居中窗口
    root.update_idletasks()
    width, height = 600, 500
    x = (root.winfo_screenwidth() // 2) - (width // 2)
    y = (root.winfo_screenheight() // 2) - (height // 2)
    root.geometry(f'{width}x{height}+{x}+{y}')
    
    # 变量
    balance_folder = tk.StringVar()
    mapping_file = tk.StringVar()
    report_file = tk.StringVar()
    
    # 标题
    tk.Label(root, text='科目余额表清洗', font=('微软雅黑', 20, 'bold')).pack(pady=20)
    tk.Label(root, text='标准化清洗、对照表匹配、财务报表对比', font=('微软雅黑', 10), fg='gray').pack()
    
    # 文件选择区域
    file_frame = tk.LabelFrame(root, text='文件选择', padx=10, pady=10)
    file_frame.pack(pady=15, padx=20, fill=tk.X)
    
    def select_balance_folder():
        folder = filedialog.askdirectory(title='选择科目余额表文件夹')
        if folder:
            balance_folder.set(folder)
            lbl_balance.config(text=f'已选择: {Path(folder).name}', fg='green')
    
    def select_mapping_file():
        file = filedialog.askopenfilename(
            title='选择对照表',
            filetypes=[('Excel文件', '*.xlsx *.xls *.xlsm')]
        )
        if file:
            mapping_file.set(file)
            lbl_mapping.config(text=f'已选择: {Path(file).name}', fg='green')
    
    def select_report_file():
        file = filedialog.askopenfilename(
            title='选择财务报表（可选）',
            filetypes=[('Excel文件', '*.xlsx *.xls *.xlsm')]
        )
        if file:
            report_file.set(file)
            lbl_report.config(text=f'已选择: {Path(file).name}', fg='green')
    
    tk.Button(file_frame, text='1. 选择余额表文件夹', command=select_balance_folder, width=25).pack(pady=5)
    lbl_balance = tk.Label(file_frame, text='未选择', fg='gray')
    lbl_balance.pack()
    
    tk.Button(file_frame, text='2. 选择对照表', command=select_mapping_file, width=25).pack(pady=5)
    lbl_mapping = tk.Label(file_frame, text='未选择', fg='gray')
    lbl_mapping.pack()
    
    tk.Button(file_frame, text='3. 选择财务报表（可选）', command=select_report_file, width=25).pack(pady=5)
    lbl_report = tk.Label(file_frame, text='未选择', fg='gray')
    lbl_report.pack()
    
    # 日志区域
    tk.Label(root, text='处理日志:', font=('微软雅黑', 10)).pack(pady=(10, 0), anchor=tk.W, padx=20)
    
    log_frame = tk.Frame(root)
    log_frame.pack(pady=5, padx=20, fill=tk.BOTH, expand=True)
    
    txt_log = tk.Text(log_frame, height=8, width=70, state=tk.DISABLED)
    txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    
    scrollbar = tk.Scrollbar(log_frame, command=txt_log.yview)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    txt_log.config(yscrollcommand=scrollbar.set)
    
    def log(message: str):
        txt_log.config(state=tk.NORMAL)
        txt_log.insert(tk.END, f'{message}\n')
        txt_log.see(tk.END)
        txt_log.config(state=tk.DISABLED)
        root.update_idletasks()
    
    # 开始处理
    def start_processing():
        if not balance_folder.get() or not mapping_file.get():
            messagebox.showwarning('提示', '请先选择余额表文件夹和对照表')
            return
        
        try:
            btn_start.config(state=tk.DISABLED)
            log('=' * 50)
            log('开始处理...')
            
            # 读取对照表
            mapping_df = pd.read_excel(mapping_file.get(), header=0, index_col=None)
            log(f'对照表已读取: {len(mapping_df)} 条记录')
            
            # 批量处理
            result_df, output_dir = process_balance_folder(
                balance_folder.get(),
                mapping_df,
                auto_fix=True
            )
            
            log(f'汇总结果已保存到: {output_dir / "汇总结果.xlsx"}')
            
            # 分组汇总
            summary_df = group_by_subject(result_df)
            summary_file = output_dir / '汇总结果.xlsx'
            summary_df.to_excel(summary_file, index=False, engine='openpyxl')
            
            # 如果有财务报表，进行对比
            if report_file.get():
                log('正在进行财务报表对比...')
                report_df = pd.read_excel(report_file.get(), header=0, index_col=None)
                compare_df = compare_with_report(summary_df, report_df)
                
                compare_file = output_dir / '对比结果.xlsx'
                save_comparison_report(compare_df, compare_file)
                log(f'对比结果已保存: {compare_file}')
            
            log('处理完成！')
            messagebox.showinfo('完成', f'处理完成！\n结果保存至: {output_dir}')
            
        except Exception as e:
            log(f'错误: {str(e)}')
            messagebox.showerror('错误', f'处理失败: {str(e)}')
        finally:
            btn_start.config(state=tk.NORMAL)
    
    btn_start = tk.Button(
        root, text='开始清洗', command=start_processing,
        width=25, bg='#4CAF50', fg='white',
        font=('微软雅黑', 12, 'bold')
    )
    btn_start.pack(pady=15)
    
    root.mainloop()


if __name__ == '__main__':
    # 测试
    logging.basicConfig(level=logging.INFO)
    
    # 测试金额标准化
    assert standardize_amount('1,234.56') == 1234.56
    assert standardize_amount('(100)') == -100.0
    assert standardize_amount('-500.50') == -500.5
    print('金额标准化测试通过')
    
    # 测试编码提取
    assert extract_subject_code_4digit('100101') == '1001'
    assert extract_subject_code_4digit('1001.01') == '1001'
    assert extract_subject_code_4digit('1001') == '1001'
    print('编码提取测试通过')
    
    print('\n所有测试通过！')
    print('使用 run_cleaning_gui() 启动GUI界面')
