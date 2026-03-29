# -*- coding: utf-8 -*-
"""
报表取数与核对 - GUI界面
美化的图形界面
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path
from datetime import datetime
import pandas as pd
import threading

from .report_extractor import ReportExtractor
from .report_comparator import ReportComparator


class ReportCheckApp:
    """报表取数与核对应用 - 美化版GUI"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("报表取数与核对系统")
        self.root.geometry("850x700")
        self.root.minsize(800, 650)
        
        # 设置主题色
        self.colors = {
            'primary': '#2196F3',
            'success': '#4CAF50',
            'warning': '#FF9800',
            'danger': '#f44336',
            'bg': '#f5f5f5',
            'card': '#ffffff'
        }
        
        self.center_window()
        self.setup_styles()
        self.setup_ui()
        
        # 存储数据
        self.config_file = None
        self.balance_file = None
        self.report_df = None
        self.result_df = None
    
    def center_window(self):
        """居中窗口"""
        self.root.update_idletasks()
        width = 850
        height = 700
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def setup_styles(self):
        """设置自定义样式"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # 按钮样式
        style.configure('Primary.TButton',
                       font=('微软雅黑', 10),
                       background=self.colors['primary'],
                       foreground='white',
                       padding=10)
        
        style.configure('Success.TButton',
                       font=('微软雅黑', 10),
                       background=self.colors['success'],
                       foreground='white',
                       padding=10)
        
        # 标签样式
        style.configure('Title.TLabel',
                       font=('微软雅黑', 14, 'bold'),
                       padding=10)
        
        style.configure('Card.TFrame',
                       background=self.colors['card'])
    
    def setup_ui(self):
        """设置UI界面"""
        # 主容器 - 使用Canvas实现滚动
        main_container = ttk.Frame(self.root)
        main_container.pack(fill='both', expand=True, padx=20, pady=10)
        
        # 标题区域
        title_frame = ttk.Frame(main_container)
        title_frame.pack(fill='x', pady=(0, 15))
        
        title_label = ttk.Label(title_frame,
                               text="📊 报表取数与核对系统",
                               font=('微软雅黑', 18, 'bold'),
                               foreground=self.colors['primary'])
        title_label.pack()
        
        subtitle = ttk.Label(title_frame,
                            text="自动提取财务报表数据并与科目余额表核对",
                            font=('微软雅黑', 10),
                            foreground='gray')
        subtitle.pack()
        
        # 步骤1：文件选择区域
        step1_frame = self.create_card(main_container, "步骤1：选择文件")
        
        # 基础配置表
        config_frame = ttk.Frame(step1_frame)
        config_frame.pack(fill='x', pady=8)
        
        ttk.Label(config_frame, text="基础配置表:", width=12).pack(side='left')
        self.config_var = tk.StringVar()
        config_entry = ttk.Entry(config_frame, textvariable=self.config_var, font=('微软雅黑', 9))
        config_entry.pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(config_frame, text="📁 浏览", command=self.browse_config).pack(side='left')
        
        # 科目余额表
        balance_frame = ttk.Frame(step1_frame)
        balance_frame.pack(fill='x', pady=8)
        
        ttk.Label(balance_frame, text="科目余额表:", width=12).pack(side='left')
        self.balance_var = tk.StringVar()
        balance_entry = ttk.Entry(balance_frame, textvariable=self.balance_var, font=('微软雅黑', 9))
        balance_entry.pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(balance_frame, text="📁 浏览", command=self.browse_balance).pack(side='left')
        
        # 步骤2：操作区域
        step2_frame = self.create_card(main_container, "步骤2：执行操作")
        
        # 按钮区域
        btn_frame = ttk.Frame(step2_frame)
        btn_frame.pack(fill='x', pady=10)
        
        self.btn_extract = tk.Button(btn_frame,
                                    text="🔍 1. 报表取数",
                                    font=('微软雅黑', 11),
                                    bg=self.colors['primary'],
                                    fg='white',
                                    width=15,
                                    height=2,
                                    command=self.run_extraction,
                                    cursor='hand2')
        self.btn_extract.pack(side='left', padx=10)
        
        self.btn_compare = tk.Button(btn_frame,
                                    text="🔄 2. 核对差异",
                                    font=('微软雅黑', 11),
                                    bg=self.colors['warning'],
                                    fg='white',
                                    width=15,
                                    height=2,
                                    command=self.run_comparison,
                                    cursor='hand2',
                                    state='disabled')
        self.btn_compare.pack(side='left', padx=10)
        
        self.btn_export = tk.Button(btn_frame,
                                   text="💾 3. 导出结果",
                                   font=('微软雅黑', 11),
                                   bg=self.colors['success'],
                                   fg='white',
                                   width=15,
                                   height=2,
                                   command=self.export_results,
                                   cursor='hand2',
                                   state='disabled')
        self.btn_export.pack(side='left', padx=10)
        
        # 统计信息区域
        self.stats_frame = self.create_card(main_container, "统计信息")
        self.stats_frame.pack(fill='x', pady=10)
        
        self.stats_text = scrolledtext.ScrolledText(self.stats_frame,
                                                     height=4,
                                                     font=('Consolas', 10),
                                                     wrap=tk.WORD)
        self.stats_text.pack(fill='both', expand=True, padx=5, pady=5)
        self.stats_text.insert('1.0', "等待执行...")
        self.stats_text.config(state='disabled')
        
        # 日志区域
        log_frame = self.create_card(main_container, "处理日志")
        log_frame.pack(fill='both', expand=True, pady=10)
        
        self.log_text = scrolledtext.ScrolledText(log_frame,
                                                   height=10,
                                                   font=('Consolas', 9),
                                                   wrap=tk.WORD)
        self.log_text.pack(fill='both', expand=True, padx=5, pady=5)
        
        # 底部版权
        copyright = ttk.Label(main_container,
                             text="© 财务底稿工具箱 - 报表取数与核对模块",
                             font=('微软雅黑', 8),
                             foreground='gray')
        copyright.pack(side='bottom', pady=5)
    
    def create_card(self, parent, title):
        """创建卡片式框架"""
        outer = ttk.Frame(parent)
        outer.pack(fill='x', pady=5)
        
        # 标题
        title_label = ttk.Label(outer,
                               text=title,
                               font=('微软雅黑', 11, 'bold'),
                               foreground=self.colors['primary'])
        title_label.pack(anchor='w', pady=(0, 5))
        
        # 内容区域
        card = ttk.LabelFrame(outer, padding=10)
        card.pack(fill='x')
        
        return card
    
    def browse_config(self):
        """浏览配置表"""
        file = filedialog.askopenfilename(
            title="选择基础配置表",
            filetypes=[("Excel文件", "*.xlsx *.xls")]
        )
        if file:
            self.config_var.set(file)
            self.config_file = Path(file)
            self.log(f"已选择配置表: {file}")
    
    def browse_balance(self):
        """浏览余额表"""
        file = filedialog.askopenfilename(
            title="选择科目余额表",
            filetypes=[("Excel文件", "*.xlsx *.xls")]
        )
        if file:
            self.balance_var.set(file)
            self.balance_file = Path(file)
            self.log(f"已选择余额表: {file}")
    
    def log(self, message):
        """添加日志"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert('end', f"[{timestamp}] {message}\n")
        self.log_text.see('end')
        self.root.update_idletasks()
    
    def update_stats(self, message):
        """更新统计信息"""
        self.stats_text.config(state='normal')
        self.stats_text.delete('1.0', 'end')
        self.stats_text.insert('1.0', message)
        self.stats_text.config(state='disabled')
    
    def run_extraction(self):
        """执行报表取数"""
        if not self.config_file or not self.config_file.exists():
            messagebox.showerror("错误", "请先选择基础配置表")
            return
        
        self.btn_extract.config(state='disabled')
        self.log("=" * 50)
        self.log("开始报表取数...")
        
        # 在后台线程执行
        thread = threading.Thread(target=self._do_extraction)
        thread.daemon = True
        thread.start()
    
    def _do_extraction(self):
        """实际取数操作"""
        try:
            extractor = ReportExtractor()
            self.report_df, stats = extractor.extract_all(self.config_file)
            
            # 更新UI
            self.root.after(0, lambda: self._on_extraction_complete(stats))
            
        except Exception as e:
            self.root.after(0, lambda: self._on_error(f"取数失败: {str(e)}"))
    
    def _on_extraction_complete(self, stats):
        """取数完成回调"""
        self.log(f"取数完成!")
        self.log(f"  总计: {stats['total_companies']} 家公司")
        self.log(f"  成功: {stats['success']} 家")
        self.log(f"  失败: {stats['failed']} 家")
        
        if stats['failed'] > 0:
            self.log(f"  失败列表:")
            for item in stats['failed_list']:
                self.log(f"    - {item['name']}: {item['reason']}")
        
        stats_msg = f"""取数统计:
━━━━━━━━━━━━━━━━━━━━
总  计: {stats['total_companies']} 家公司
成  功: {stats['success']} 家 ❌ 失败: {stats['failed']} 家
━━━━━━━━━━━━━━━━━━━━
✓ 可进行核对操作"""
        
        self.update_stats(stats_msg)
        
        if stats['success'] > 0:
            self.btn_compare.config(state='normal')
        
        self.btn_extract.config(state='normal')
    
    def run_comparison(self):
        """执行核对"""
        if not self.balance_file or not self.balance_file.exists():
            messagebox.showerror("错误", "请先选择科目余额表")
            return
        
        if self.report_df is None or self.report_df.empty:
            messagebox.showerror("错误", "请先执行报表取数")
            return
        
        self.btn_compare.config(state='disabled')
        self.log("=" * 50)
        self.log("开始核对报表与余额表...")
        
        # 在后台线程执行
        thread = threading.Thread(target=self._do_comparison)
        thread.daemon = True
        thread.start()
    
    def _do_comparison(self):
        """实际核对操作"""
        try:
            # 读取余额表
            balance_df = pd.read_excel(self.balance_file)
            
            # 获取成功公司列表
            extractor = ReportExtractor()
            configs = extractor.read_base_config(self.config_file)
            company_list = [c.company_name for c in configs]
            
            # 核对
            comparator = ReportComparator(tolerance=0.01)
            self.result_df = comparator.compare_all(
                self.report_df, balance_df, company_list
            )
            
            # 生成汇总
            summary = comparator.generate_summary(self.result_df)
            
            # 更新UI
            self.root.after(0, lambda s=summary: self._on_comparison_complete(s))
            
        except Exception as e:
            self.root.after(0, lambda: self._on_error(f"核对失败: {str(e)}"))
    
    def _on_comparison_complete(self, summary):
        """核对完成回调"""
        self.log(f"核对完成!")
        self.log(f"  总项目: {summary['total_items']}")
        self.log(f"  一致: {summary['consistent']}")
        self.log(f"  有差异: {summary['different']}")
        self.log(f"  一致率: {summary['consistency_rate']:.2f}%")
        
        stats_msg = f"""核对统计:
━━━━━━━━━━━━━━━━━━━━
总项目: {summary['total_items']}
✓ 一致: {summary['consistent']} 项
✗ 差异: {summary['different']} 项
一致率: {summary['consistency_rate']:.2f}%
━━━━━━━━━━━━━━━━━━━━
✓ 可导出结果"""
        
        self.update_stats(stats_msg)
        
        self.btn_compare.config(state='normal')
        self.btn_export.config(state='normal')
    
    def export_results(self):
        """导出结果"""
        if self.result_df is None or self.result_df.empty:
            messagebox.showerror("错误", "没有可导出的结果")
            return
        
        # 选择保存路径
        file_path = filedialog.asksaveasfilename(
            title="保存核对结果",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx")],
            initialfile=f"报表核对结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        
        if not file_path:
            return
        
        try:
            # 添加高亮标记
            comparator = ReportComparator()
            export_df = comparator.highlight_differences(self.result_df)
            
            # 保存
            export_df.to_excel(file_path, index=False, sheet_name='核对结果')
            
            self.log(f"结果已导出: {file_path}")
            messagebox.showinfo("成功", f"核对结果已保存到:\n{file_path}")
            
        except Exception as e:
            messagebox.showerror("错误", f"导出失败:\n{str(e)}")
    
    def _on_error(self, message):
        """错误处理"""
        self.log(f"❌ {message}")
        messagebox.showerror("错误", message)
        self.btn_extract.config(state='normal')
        self.btn_compare.config(state='normal')


def run_report_gui():
    """启动报表取数与核对GUI"""
    root = tk.Tk()
    app = ReportCheckApp(root)
    root.mainloop()


if __name__ == "__main__":
    run_report_gui()
