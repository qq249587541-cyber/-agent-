# -*- coding: utf-8 -*-
"""
步骤3调试脚本 - 诊断数据搬运问题
"""
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

def debug_step3(balance_file, archive_file):
    """调试步骤3的数据筛选和写入过程"""
    
    print("=" * 60)
    print("步骤3调试分析")
    print("=" * 60)
    
    # 1. 加载余额表
    print(f"\n1. 加载余额表: {balance_file}")
    balance_df = pd.read_excel(balance_file, header=0, index_col=None)
    print(f"   总行数: {len(balance_df)}")
    print(f"   列名: {list(balance_df.columns)}")
    
    # 2. 分析余额表的关键列
    print("\n2. 分析余额表列:")
    col_report = None
    col_account = None
    col_code2 = None
    col_opening = None
    col_debit = None
    col_credit = None
    col_closing = None
    
    for col in balance_df.columns:
        col_str = str(col).strip()
        print(f"   列: '{col_str}'")
        if '报表科目名称' in col_str:
            col_report = col
            print(f"      -> 报表科目名称列: {col}")
        elif col_str == '账户名称':
            col_account = col
            print(f"      -> 账户名称列: {col}")
        elif '账户代码2' in col_str:
            col_code2 = col
            print(f"      -> 账户代码2列: {col}")
        elif '期初余额' in col_str:
            col_opening = col
            print(f"      -> 期初余额列: {col}")
        elif '借方金额' in col_str:
            col_debit = col
            print(f"      -> 借方金额列: {col}")
        elif '贷方金额' in col_str:
            col_credit = col
            print(f"      -> 贷方金额列: {col}")
        elif '期末余额' in col_str:
            col_closing = col
            print(f"      -> 期末余额列: {col}")
    
    # 3. 查看报表科目名称的唯一值
    if col_report:
        print(f"\n3. 报表科目名称唯一值:")
        unique_values = balance_df[col_report].dropna().unique()
        for val in unique_values[:20]:  # 只显示前20个
            print(f"   - '{val}'")
    
    # 4. 测试数据筛选（以应付账款为例）
    if col_report and col_account:
        print(f"\n4. 测试筛选'应付账款':")
        aliases = ['应付账款', '应付款项']
        df = balance_df[balance_df[col_report].isin(aliases)].copy()
        print(f"   筛选结果: {len(df)} 行")
        
        if not df.empty:
            # 过滤无效数据
            df[col_account] = df[col_account].astype(str).str.strip()
            df = df[df[col_account].notna() & (df[col_account] != '') & (df[col_account] != 'nan')]
            
            INVALID_KEYWORDS = ['合计', '小计', '序号', '账户名称', '项目名称', '编制', '复核', '日期', '总计']
            for keyword in INVALID_KEYWORDS:
                df = df[~df[col_account].str.contains(keyword, na=False)]
            
            print(f"   过滤后: {len(df)} 行")
            if not df.empty:
                print(f"   前5条账户名称:")
                for name in df[col_account].head(5):
                    print(f"      - {name}")
    
    # 5. 检查底稿文件
    print(f"\n5. 检查底稿文件: {archive_file}")
    archive_path = Path(archive_file)
    if not archive_path.exists():
        print("   文件不存在!")
        return
    
    wb = load_workbook(archive_path, data_only=False, read_only=True)
    print(f"   工作表列表: {wb.sheetnames}")
    
    # 6. 查找明细表-本年
    SHEET_NAME_PATTERNS = ['明细表-本年', '明细表本年', '本年明细', '明细表']
    detail_current = None
    for sheet_name in wb.sheetnames:
        sheet_lower = sheet_name.lower()
        for keyword in SHEET_NAME_PATTERNS:
            if keyword.lower() in sheet_lower:
                detail_current = sheet_name
                print(f"   找到明细表: '{sheet_name}'")
                break
        if detail_current:
            break
    
    if detail_current:
        ws = wb[detail_current]
        print(f"   工作表行数: {ws.max_row}")
        print(f"   工作表列数: {ws.max_column}")
        
        # 7. 分析表头
        print(f"\n6. 分析表头（前15行）:")
        HEADER_KEYWORDS = {
            'account_col': ['账户名称', '往来单位', '客户名称', '供应商', '单位名称'],
            'account_code2_col': ['账户代码2', '科目代码2', '辅助核算代码', '客户代码'],
            'opening_balance_col': ['期初余额', '期初数', '年初余额'],
            'debit_amount_col': ['借方金额', '借方发生额', '借方', '本期增加'],
            'credit_amount_col': ['贷方金额', '贷方发生额', '贷方', '本期减少'],
            'closing_balance_col': ['期末余额', '期末数', '年末余额'],
            'seq_col': ['序号', 'No', '编号', '行号'],
        }
        
        for row_idx in range(1, min(15, ws.max_row + 1)):
            row_values = []
            for col_idx in range(1, min(10, ws.max_column + 1)):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val:
                    row_values.append(f"Col{col_idx}:{val}")
            if row_values:
                print(f"   第{row_idx}行: {row_values}")
    
    wb.close()
    print("\n" + "=" * 60)
    print("调试完成")
    print("=" * 60)


if __name__ == "__main__":
    import sys
    
    if len(sys.argv) < 3:
        print("用法: python debug_step3.py <余额表文件> <底稿文件>")
        print("示例: python debug_step3.py \"清洗后_余额表.xlsx\" \"应付账款底稿.xlsx\"")
        sys.exit(1)
    
    balance_file = sys.argv[1]
    archive_file = sys.argv[2]
    
    debug_step3(balance_file, archive_file)
