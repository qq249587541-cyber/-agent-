# -*- coding: utf-8 -*-
"""
财务底稿工具箱 v4.0 - 左右分栏 + 可折叠步骤

布局：
┌─────────────────────────────────────┬──────────────────┐
│  步骤1 [展开/折叠]                  │                  │
│  ├── 基础取数原则表                 │    处 理 日 志   │
│  ├── 各公司报表文件夹               │                  │
│  └── ...                            │                  │
├─────────────────────────────────────┤                  │
│  步骤2 [展开/折叠]                  │                  │
│  └── ...                            │                  │
├─────────────────────────────────────┤                  │
│  步骤3 [展开/折叠]                  │                  │
│  └── ...                            │                  │
├─────────────────────────────────────┤                  │
│  数据流向图                         │                  │
└─────────────────────────────────────┴──────────────────┘
"""
import json
import logging
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path
from datetime import datetime

import pandas as pd

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class ConfigManager:
    """配置管理器"""
    CONFIG_FILE = Path.home() / '.kimi' / 'financial_toolkit_config.json'
    
    def __init__(self):
        self.config = {
            'step1_config_file': '',
            'step1_report_folder': '',
            'step1_output_folder': '',
            'step2_balance_folder': '',
            'step2_mapping_file': '',
            'step2_output_folder': '',
            'step3_balance_folder': '',  # 清洗后余额表文件夹
            'step3_archive_folder': '',
            'step3_related_party_file': '',  # 关联方清单文件
            'step3_report_extract_file': '',  # 报表取数结果文件
        }
        self.ensure_config_dir()
    
    def ensure_config_dir(self):
        config_dir = self.CONFIG_FILE.parent
        config_dir.mkdir(parents=True, exist_ok=True)
    
    def load(self):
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


class CollapsibleFrame(ttk.LabelFrame):
    """可折叠的Frame组件"""
    
    def __init__(self, parent, title, expanded=True, **kwargs):
        super().__init__(parent, text=title, padding=10, **kwargs)
        self.expanded = expanded
        self.title = title
        
        # 创建标题栏（包含展开/折叠按钮）
        self.header = ttk.Frame(self)
        self.header.pack(fill='x', pady=(0, 5))
        
        # 展开/折叠按钮
        self.toggle_btn = ttk.Button(self.header, text="▼" if expanded else "▶", 
                                     width=3, command=self.toggle)
        self.toggle_btn.pack(side='left', padx=(0, 5))
        
        # 标题标签
        self.title_label = ttk.Label(self.header, text=title, 
                                    font=('微软雅黑', 11, 'bold'))
        self.title_label.pack(side='left')
        
        # 内容容器
        self.content_frame = ttk.Frame(self)
        if expanded:
            self.content_frame.pack(fill='x', expand=True)
    
    def toggle(self):
        """切换展开/折叠状态"""
        if self.expanded:
            self.content_frame.pack_forget()
            self.toggle_btn.config(text="▶")
            self.expanded = False
        else:
            self.content_frame.pack(fill='x', expand=True, pady=5)
            self.toggle_btn.config(text="▼")
            self.expanded = True
    
    def get_content_frame(self):
        """获取内容容器"""
        return self.content_frame


class ToolkitGUI:
    """财务底稿工具箱 GUI - v4.0 左右分栏 + 可折叠"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("财务底稿工具箱 v4.0")
        self.root.geometry("1200x800")
        self.root.minsize(1100, 700)
        self.root.attributes('-topmost', True)
        
        self.config_manager = ConfigManager()
        
        # 颜色主题
        self.colors = {
            'primary': '#2196F3',
            'success': '#4CAF50',
            'warning': '#FF9800',
            'step1': '#E3F2FD',
            'step2': '#E8F5E9',
            'step3': '#FFF3E0',
        }
        
        self.center_window()
        self.setup_ui()
        self.load_config()
    
    def center_window(self):
        self.root.update_idletasks()
        width = 1200
        height = 800
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def setup_ui(self):
        """设置UI界面 - 左右分栏"""
        # 主容器 - 左右分栏
        main_paned = ttk.PanedWindow(self.root, orient='horizontal')
        main_paned.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 左侧：步骤区域（带滚动条）
        left_frame = ttk.Frame(main_paned, width=700)
        main_paned.add(left_frame, weight=3)
        
        # 左侧滚动条
        left_canvas = tk.Canvas(left_frame, highlightthickness=0)
        left_scrollbar = ttk.Scrollbar(left_frame, orient="vertical", command=left_canvas.yview)
        left_scroll_frame = ttk.Frame(left_canvas)
        
        left_scroll_frame.bind("<Configure>", 
                               lambda e: left_canvas.configure(scrollregion=left_canvas.bbox("all")))
        left_canvas.create_window((0, 0), window=left_scroll_frame, anchor="nw", width=680)
        left_canvas.configure(yscrollcommand=left_scrollbar.set)
        
        left_canvas.pack(side="left", fill="both", expand=True)
        left_scrollbar.pack(side="right", fill="y")
        
        # 右侧：日志区域
        right_frame = ttk.LabelFrame(main_paned, text=" 处理日志 ", padding=10)
        main_paned.add(right_frame, weight=2)
        
        # 填充左侧内容
        self.create_left_panel(left_scroll_frame)
        
        # 填充右侧内容
        self.create_right_panel(right_frame)
        
        # 底部状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, 
                              relief=tk.SUNKEN, padding=5)
        status_bar.pack(side='bottom', fill='x')
    
    def create_left_panel(self, parent):
        """创建左侧面板"""
        # 标题
        title_frame = ttk.Frame(parent)
        title_frame.pack(fill='x', pady=(0, 10))
        
        ttk.Label(title_frame, text="📊 财务底稿工具箱", 
                 font=('微软雅黑', 18, 'bold'),
                 foreground=self.colors['primary']).pack()
        ttk.Label(title_frame, text="三步完成底稿自动化处理",
                 font=('微软雅黑', 9), foreground='gray').pack()
        
        # 数据流向图
        self.create_flow_diagram(parent)
        
        # 步骤1：报表取数与核对（可折叠）
        self.setup_step1(parent)
        
        # 步骤2：搬运底稿数据（可折叠）
        self.setup_step2(parent)
        
        # 步骤3：底稿自动化（可折叠）
        self.setup_step3(parent)
    
    def create_right_panel(self, parent):
        """创建右侧面板（日志区域）"""
        # 工具按钮
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill='x', pady=(0, 5))
        
        ttk.Button(btn_frame, text="💾 保存配置", command=self.save_config).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="📂 加载配置", command=self.load_config).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="🗑️ 清空", command=self.clear_log).pack(side='left', padx=2)
        
        self.topmost_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(btn_frame, text="置顶", variable=self.topmost_var,
                       command=self.toggle_topmost).pack(side='right')
        
        # 日志文本框
        self.log_text = scrolledtext.ScrolledText(parent, 
                                                  font=('Consolas', 9),
                                                  wrap=tk.WORD)
        self.log_text.pack(fill='both', expand=True)
        
        # 初始日志
        self.log("财务底稿工具箱 v4.0 已启动")
        self.log("请点击左侧步骤的 ▼ 展开配置")
    
    def create_flow_diagram(self, parent):
        """创建简洁的数据流向图"""
        flow_frame = ttk.LabelFrame(parent, text="数据流向", padding=8)
        flow_frame.pack(fill='x', pady=5)
        
        flow_text = ("📋基础取数原则表 + 📁各公司报表文件夹\n"
                    "                    ↓\n"
                    "           ┌─────────────────┐\n"
                    "           │   步骤1: 取数   │\n"
                    "           │   报表数据      │\n"
                    "           └────────┬────────┘\n"
                    "                    ↓\n"
                    "           📄 报表取数结果.xlsx\n"
                    "                    ↓\n"
                    "           ┌─────────────────┐\n"
                    "           │   步骤2: 清洗   │\n"
                    "           │   科目余额表    │\n"
                    "           └────────┬────────┘\n"
                    "                    ↓\n"
                    "           📁 一级科目余额表\n"
                    "           📄 清洗后_*.xlsx\n"
                    "                    ↓\n"
                    "           ┌─────────────────┐\n"
                    "           │   步骤3: 搬运   │\n"
                    "           │   明细至底稿    │\n"
                    "           └────────┬────────┘\n"
                    "                    ↓\n"
                    "           ✅ 已填充底稿")
        
        flow_label = ttk.Label(flow_frame, text=flow_text, 
                              font=('Consolas', 8), 
                              justify='center',
                              foreground='#555')
        flow_label.pack()
    
    def setup_step1(self, parent):
        """步骤1：报表取数（可折叠）"""
        step_frame = CollapsibleFrame(parent, "步骤1: 报表取数", 
                                      expanded=True)
        step_frame.pack(fill='x', pady=5)
        
        content = step_frame.get_content_frame()
        
        # 描述
        ttk.Label(content, text="📋 从各公司财务报表提取数据并清洗",
                 font=('微软雅黑', 9), foreground='#666').pack(anchor='w', pady=(0, 5))
        
        # 基础取数原则表
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="基础取数原则表:", width=16).pack(side='left')
        self.step1_config_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step1_config_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_file(self.step1_config_var, "选择基础取数原则表")).pack(side='left')
        
        # 各公司报表文件夹（配置中需要，但UI中隐藏）
        self.step1_report_var = tk.StringVar()
        
        # 输出目录
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="输出目录:", width=16).pack(side='left')
        self.step1_output_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step1_output_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step1_output_var, "选择输出目录")).pack(side='left')
        
        # 执行按钮
        btn_frame = ttk.Frame(content)
        btn_frame.pack(fill='x', pady=8)
        
        tk.Button(btn_frame, text="🔍 执行步骤1",
                 bg=self.colors['primary'], fg='white',
                 font=('微软雅黑', 10, 'bold'), height=1,
                 command=self.run_step1).pack(side='left', padx=3)
        ttk.Button(btn_frame, text="📖 说明", width=6,
                  command=self.show_step1_help).pack(side='left', padx=3)
    
    def setup_step2(self, parent):
        """步骤2：清洗科目余额表（可折叠）"""
        step_frame = CollapsibleFrame(parent, "步骤2: 清洗科目余额表", 
                                      expanded=False)
        step_frame.pack(fill='x', pady=5)
        
        content = step_frame.get_content_frame()
        
        ttk.Label(content, text="🧹 清洗原始科目余额表，提取报表科目编码，匹配对照表",
                 font=('微软雅黑', 9), foreground='#666').pack(anchor='w', pady=(0, 5))
        
        # 原始余额表文件夹
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="余额表文件夹:", width=16).pack(side='left')
        self.step2_balance_folder_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step2_balance_folder_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step2_balance_folder_var, "选择原始科目余额表文件夹")).pack(side='left')
        
        # 对照表
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="对照表文件:", width=16).pack(side='left')
        self.step2_mapping_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step2_mapping_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_file(self.step2_mapping_var, "选择对照表")).pack(side='left')
        
        # 输出目录
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="输出目录:", width=16).pack(side='left')
        self.step2_output_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step2_output_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step2_output_var, "选择输出目录")).pack(side='left')
        
        # 执行按钮
        btn_frame = ttk.Frame(content)
        btn_frame.pack(fill='x', pady=8)
        
        tk.Button(btn_frame, text="🧹 执行步骤2",
                 bg=self.colors['success'], fg='white',
                 font=('微软雅黑', 10, 'bold'), height=1,
                 command=self.run_step2).pack(side='left', padx=3)
        ttk.Button(btn_frame, text="📖 说明", width=6,
                  command=self.show_step2_help).pack(side='left', padx=3)
    
    def setup_step3(self, parent):
        """步骤3：执行往来科目（可折叠）"""
        step_frame = CollapsibleFrame(parent, "步骤3: 执行往来科目", 
                                      expanded=False)
        step_frame.pack(fill='x', pady=5)
        
        content = step_frame.get_content_frame()
        
        ttk.Label(content, text="🚚 执行往来科目：搬运明细、分账龄、报表核对",
                 font=('微软雅黑', 9), foreground='#666').pack(anchor='w', pady=(0, 5))
        
        # 清洗后余额表文件夹
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="余额表文件夹:", width=16).pack(side='left')
        self.step3_balance_folder_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step3_balance_folder_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step3_balance_folder_var, "选择清洗后余额表文件夹")).pack(side='left')
        ttk.Button(row, text="自动", width=5,
                  command=self.auto_get_step2_output_folder).pack(side='left', padx=2)
        
        # 底稿文件夹
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="底稿文件夹:", width=16).pack(side='left')
        self.step3_archive_folder_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step3_archive_folder_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step3_archive_folder_var, "选择底稿文件夹")).pack(side='left')
        
        # 关联方清单文件
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="关联方清单:", width=16).pack(side='left')
        self.step3_related_party_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step3_related_party_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_file(self.step3_related_party_var, "选择关联方清单Excel文件")).pack(side='left')
        
        # 报表取数文件
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="报表取数文件:", width=16).pack(side='left')
        self.step3_report_extract_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step3_report_extract_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_file(self.step3_report_extract_var, "选择报表取数结果文件")).pack(side='left')
        ttk.Button(row, text="自动", width=5,
                  command=self.auto_get_step1_report_file).pack(side='left', padx=2)
        
        # 往来科目配置说明
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="支持科目: 应收/应付/预收/预付/其他应收/其他应付/合同负债", 
                 foreground='gray', font=('微软雅黑', 8)).pack(side='left')
        
        # 执行按钮
        btn_frame = ttk.Frame(content)
        btn_frame.pack(fill='x', pady=8)
        
        tk.Button(btn_frame, text="🚚 执行搬运",
                 bg=self.colors['warning'], fg='white',
                 font=('微软雅黑', 10, 'bold'), height=1,
                 command=self.run_step3).pack(side='left', padx=3)
        tk.Button(btn_frame, text="📊 分账龄",
                 bg='#9C27B0', fg='white',
                 font=('微软雅黑', 10, 'bold'), height=1,
                 command=self.run_step3_aging).pack(side='left', padx=3)
        tk.Button(btn_frame, text="📋 报表核对",
                 bg='#2196F3', fg='white',
                 font=('微软雅黑', 10, 'bold'), height=1,
                 command=self.run_step3_reconciliation).pack(side='left', padx=3)
        ttk.Button(btn_frame, text="📖 说明", width=6,
                  command=self.show_step3_help).pack(side='left', padx=3)
    
    # ========== 工具方法 ==========
    
    def browse_file(self, var, title):
        file = filedialog.askopenfilename(title=title,
                                         filetypes=[("Excel文件", "*.xlsx *.xls")])
        if file:
            var.set(file)
            self.log(f"已选择: {Path(file).name}")
    
    def browse_folder(self, var, title):
        folder = filedialog.askdirectory(title=title)
        if folder:
            var.set(folder)
            self.log(f"已选择: {Path(folder).name}")
    
    def auto_get_step2_output_folder(self):
        """自动获取步骤2输出文件夹"""
        output = self.step2_output_var.get()
        if output:
            self.step3_balance_folder_var.set(output)
            self.log(f"已自动获取余额表文件夹: {output}")
        else:
            messagebox.showwarning("提示", "步骤2输出目录未设置")
    
    def auto_get_step1_report_file(self):
        """自动获取步骤1报表取数结果文件"""
        output = self.step1_output_var.get()
        if output:
            # 查找报表取数结果文件
            output_path = Path(output)
            report_file = output_path / "报表取数结果.xlsx"
            if report_file.exists():
                self.step3_report_extract_var.set(str(report_file))
                self.log(f"已自动获取报表取数文件: {report_file.name}")
            else:
                messagebox.showwarning("提示", "未找到报表取数结果.xlsx文件")
        else:
            messagebox.showwarning("提示", "步骤1输出目录未设置")
    

    
    def log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert('end', f"[{timestamp}] {message}\n")
        self.log_text.see('end')
        self.root.update_idletasks()
    
    def clear_log(self):
        self.log_text.delete('1.0', 'end')
    
    def toggle_topmost(self):
        self.root.attributes('-topmost', self.topmost_var.get())
    
    # ========== 配置管理 ==========
    
    def save_config(self):
        self.config_manager.set('step1_config_file', self.step1_config_var.get())
        self.config_manager.set('step1_report_folder', self.step1_report_var.get())
        self.config_manager.set('step1_output_folder', self.step1_output_var.get())
        self.config_manager.set('step2_balance_folder', self.step2_balance_folder_var.get())
        self.config_manager.set('step2_mapping_file', self.step2_mapping_var.get())
        self.config_manager.set('step2_output_folder', self.step2_output_var.get())
        self.config_manager.set('step3_balance_folder', self.step3_balance_folder_var.get())
        self.config_manager.set('step3_archive_folder', self.step3_archive_folder_var.get())
        self.config_manager.set('step3_related_party_file', self.step3_related_party_var.get())
        self.config_manager.set('step3_report_extract_file', self.step3_report_extract_var.get())
        
        if self.config_manager.save():
            self.log("✓ 配置已保存")
            messagebox.showinfo("成功", "配置已保存")
        else:
            messagebox.showerror("错误", "配置保存失败")
    
    def load_config(self):
        if self.config_manager.load():
            self.step1_config_var.set(self.config_manager.get('step1_config_file'))
            self.step1_report_var.set(self.config_manager.get('step1_report_folder'))
            self.step1_output_var.set(self.config_manager.get('step1_output_folder'))
            self.step2_balance_folder_var.set(self.config_manager.get('step2_balance_folder'))
            self.step2_mapping_var.set(self.config_manager.get('step2_mapping_file'))
            self.step2_output_var.set(self.config_manager.get('step2_output_folder'))
            self.step3_balance_folder_var.set(self.config_manager.get('step3_balance_folder'))
            self.step3_archive_folder_var.set(self.config_manager.get('step3_archive_folder'))
            self.step3_related_party_var.set(self.config_manager.get('step3_related_party_file'))
            self.step3_report_extract_var.set(self.config_manager.get('step3_report_extract_file'))
            # 旧配置项兼容
            if not self.step2_balance_folder_var.get() and self.config_manager.get('step2_cleaned_balance_folder'):
                self.step2_balance_folder_var.set(self.config_manager.get('step2_cleaned_balance_folder'))
            if not self.step3_archive_folder_var.get() and self.config_manager.get('step3_archive_folder'):
                self.step3_archive_folder_var.set(self.config_manager.get('step3_archive_folder'))
            # 旧配置兼容：step3_balance_file -> step3_balance_folder
            if not self.step3_balance_folder_var.get() and self.config_manager.get('step3_balance_file'):
                old_file = self.config_manager.get('step3_balance_file')
                self.step3_balance_folder_var.set(str(Path(old_file).parent))
            self.log("✓ 配置已加载")
        else:
            self.log("未找到配置文件")
    
    # ========== 执行方法 ==========
    
    def run_step1(self):
        """步骤1：报表取数 - 直接执行"""
        config_file = self.step1_config_var.get()
        report_folder = self.step1_report_var.get()
        output_folder = self.step1_output_var.get()
        
        if not config_file:
            messagebox.showerror("错误", "请选择基础取数原则表")
            return
        
        if not output_folder:
            output_folder = str(Path(report_folder) / "清洗后")
            self.step1_output_var.set(output_folder)
        
        # 确保输出目录存在
        Path(output_folder).mkdir(parents=True, exist_ok=True)
        
        self.log("=" * 50)
        self.log("步骤1: 报表取数")
        self.log(f"输出目录: {output_folder}")
        
        # 在后台线程执行，避免阻塞GUI
        def do_step1():
            try:
                import sys
                sys.path.insert(0, str(Path(__file__).parent.parent.parent))
                from 报表取数与核对.scripts.report_extractor import ReportExtractor
                
                # 1. 报表取数
                self.root.after(0, lambda: self.log("📊 正在读取基础配置并提取报表数据..."))
                extractor = ReportExtractor()
                report_df, stats = extractor.extract_all(Path(config_file))
                
                self.root.after(0, lambda: self.log(f"  ✓ 找到 {stats['total_companies']} 个公司配置"))
                self.root.after(0, lambda: self.log(f"  ✓ 成功提取: {stats['success']} 个"))
                if stats['failed'] > 0:
                    self.root.after(0, lambda: self.log(f"  ✗ 失败: {stats['failed']} 个"))
                    for failed in stats['failed_list']:
                        self.root.after(0, lambda f=failed: self.log(f"     - {f['name']}: {f['reason']}"))
                
                if report_df.empty:
                    self.root.after(0, lambda: messagebox.showerror("错误", "没有成功提取到任何报表数据"))
                    return
                
                self.root.after(0, lambda: self.log(f"✓ 报表取数完成，共 {len(report_df)} 条记录"))
                
                # 2. 保存报表取数结果
                report_output_file = Path(output_folder) / "报表取数结果.xlsx"
                report_df.to_excel(report_output_file, index=False)
                self.root.after(0, lambda: self.log(f"✓ 报表取数结果已保存: {report_output_file.name}"))
                
                self.root.after(0, lambda: self.log("=" * 50))
                self.root.after(0, lambda: self.log("✅ 步骤1执行完成！"))
                self.root.after(0, lambda: messagebox.showinfo("成功", f"步骤1执行完成！\n输出目录: {output_folder}"))
                
            except Exception as e:
                import traceback
                error_msg = str(e)
                self.root.after(0, lambda: self.log(f"✗ 执行失败: {error_msg}"))
                self.root.after(0, lambda: self.log(traceback.format_exc()))
                self.root.after(0, lambda: messagebox.showerror("错误", f"执行失败: {error_msg}"))
        
        # 启动后台线程
        threading.Thread(target=do_step1, daemon=True).start()
    
    def run_step2(self):
        """步骤2：清洗科目余额表"""
        balance_folder = self.step2_balance_folder_var.get()
        mapping_file = self.step2_mapping_var.get()
        output_folder = self.step2_output_var.get()
        
        if not balance_folder:
            messagebox.showerror("错误", "请选择原始科目余额表文件夹")
            return
        if not mapping_file:
            messagebox.showerror("错误", "请选择对照表文件")
            return
        
        # 设置默认输出目录
        if not output_folder:
            output_folder = str(Path(balance_folder) / "一级科目余额表")
            self.step2_output_var.set(output_folder)
        
        # 确保输出目录存在
        Path(output_folder).mkdir(parents=True, exist_ok=True)
        
        self.log("=" * 50)
        self.log("步骤2: 清洗科目余额表")
        self.log(f"余额表文件夹: {balance_folder}")
        self.log(f"输出目录: {output_folder}")
        
        def do_step2():
            try:
                import sys
                sys.path.insert(0, str(Path(__file__).parent.parent.parent))
                from 科目余额表清洗.scripts.balance_cleaner import (
                    process_balance_folder, group_by_subject
                )
                
                # 1. 读取对照表
                self.root.after(0, lambda: self.log("📋 正在读取对照表..."))
                mapping_df = pd.read_excel(mapping_file, header=0, index_col=None)
                self.root.after(0, lambda: self.log(f"  ✓ 对照表已读取: {len(mapping_df)} 条记录"))
                
                # 2. 批量清洗科目余额表
                self.root.after(0, lambda: self.log("🧹 开始清洗科目余额表..."))
                result_df, output_dir = process_balance_folder(
                    folder_path=balance_folder,
                    mapping_df=mapping_df,
                    output_dir=output_folder,
                    auto_fix=True
                )
                
                if result_df.empty:
                    self.root.after(0, lambda: messagebox.showerror("错误", "没有找到有效的科目余额表文件"))
                    return
                
                self.root.after(0, lambda: self.log(f"✓ 清洗完成，共 {len(result_df)} 条记录"))
                
                # 3. 一级科目汇总
                self.root.after(0, lambda: self.log("📊 正在进行一级科目汇总..."))
                summary_df = group_by_subject(result_df)
                
                summary_file = Path(output_folder) / "汇总结果.xlsx"
                summary_df.to_excel(summary_file, index=False, engine='openpyxl')
                self.root.after(0, lambda: self.log(f"✓ 汇总结果已保存: {summary_file.name} ({len(summary_df)} 条)"))
                
                self.root.after(0, lambda: self.log("=" * 50))
                self.root.after(0, lambda: self.log("✅ 步骤2执行完成！"))
                self.root.after(0, lambda: messagebox.showinfo("成功", f"步骤2执行完成！\n输出目录: {output_folder}"))
                
            except Exception as e:
                import traceback
                error_msg = str(e)
                self.root.after(0, lambda: self.log(f"✗ 执行失败: {error_msg}"))
                self.root.after(0, lambda: self.log(traceback.format_exc()))
                self.root.after(0, lambda: messagebox.showerror("错误", f"执行失败: {error_msg}"))
        
        threading.Thread(target=do_step2, daemon=True).start()
    
    # 简化版步骤3实现 - 直接根据底稿文件名取数
    
    def run_step3(self):
        """步骤3：搬运明细账至底稿（智能匹配余额表）"""
        balance_folder = self.step3_balance_folder_var.get()
        archive_folder = self.step3_archive_folder_var.get()
    
        if not balance_folder:
            messagebox.showerror("错误", "请选择清洗后余额表文件夹")
            return
        if not archive_folder:
            messagebox.showerror("错误", "请选择底稿文件夹")
            return
    
        self.log("=" * 50)
        self.log("步骤3: 执行往来科目")
        self.log(f"余额表文件夹: {balance_folder}")
        self.log(f"底稿文件夹: {archive_folder}")
    
        def find_balance_file(balance_folder_path, company_name):
            """根据公司名查找匹配的余额表文件"""
            for ext in ['*.xlsx', '*.xls']:
                for bf in balance_folder_path.glob(ext):
                    if bf.name.startswith('~$') or '汇总' in bf.name:
                        continue
                    # 从文件名提取公司名（去掉"清洗后_"前缀）
                    file_company = bf.stem.replace('清洗后_', '').replace('_清洗后', '')
                    # 模糊匹配
                    if company_name in file_company or file_company in company_name:
                        return bf
            return None
        
        def find_balance_file(balance_folder_path, company_name):
            """根据公司名查找匹配的余额表文件"""
            for ext in ['*.xlsx', '*.xls']:
                for bf in balance_folder_path.glob(ext):
                    if bf.name.startswith('~$') or '汇总' in bf.name:
                        continue
                    file_company = bf.stem.replace('清洗后_', '').replace('_清洗后', '')
                    if company_name in file_company or file_company in company_name:
                        return bf
            return None
        
        def do_step3():
            try:
                import pandas as pd
                from datetime import datetime
                from openpyxl import load_workbook
                from openpyxl.utils import range_boundaries
            
                balance_folder_path = Path(balance_folder)
                folder_path = Path(archive_folder)
                
                all_archive_files = []
                for ext in ['*.xlsx', '*.xls', '*.xlsm']:
                    all_archive_files.extend(folder_path.rglob(ext))
                
                all_archive_files = [f for f in all_archive_files if not f.name.startswith('~$')]
                
                if not all_archive_files:
                    self.root.after(0, lambda: messagebox.showerror("错误", "底稿文件夹中没有找到有效的Excel文件"))
                    return
                
                company_archives = {}
                for af in all_archive_files:
                    rel_path = af.relative_to(folder_path)
                    parts = rel_path.parts
                    
                    if len(parts) >= 2:
                        company_name = parts[0]
                        if company_name not in company_archives:
                            company_archives[company_name] = []
                        company_archives[company_name].append(af)
                    else:
                        company_name = "_根目录_"
                        if company_name not in company_archives:
                            company_archives[company_name] = []
                        company_archives[company_name].append(af)
                
                self.root.after(0, lambda: self.log(f"\n📁 发现 {len(company_archives)} 个公司:"))
                for company in company_archives:
                    self.root.after(0, lambda c=company, n=len(company_archives[company]): 
                        self.log(f"  - {c}: {n} 个底稿文件"))
            
                INTERCOURSE_SUBJECT_CONFIG = {
                    '应收账款': {'keywords': ['应收', '应收账款'], 'aliases': ['应收账款', '应收款项']},
                    '预付账款': {'keywords': ['预付', '预付账款', '预付款'], 'aliases': ['预付账款', '预付款项']},
                    '其他应收款': {'keywords': ['其他应收', '其他应收款'], 'aliases': ['其他应收款', '其他应收']},
                    '应付账款': {'keywords': ['应付', '应付账款', '应付款'], 'aliases': ['应付账款', '应付款项']},
                    '预收账款': {'keywords': ['预收', '预收账款'], 'aliases': ['预收账款']},
                    '合同负债': {'keywords': ['合同负债'], 'aliases': ['合同负债']},
                    '其他应付款': {'keywords': ['其他应付', '其他应付款'], 'aliases': ['其他应付款', '其他应付']},
                }
            
                def has_bennian(sheet_name):
                    return '本年' in sheet_name
                
                def has_shangnian(sheet_name):
                    return '上年' in sheet_name
                
                def has_mingxi(sheet_name):
                    return '明细' in sheet_name
            
                HEADER_KEYWORDS = {
                    'account_col': ['账户名称', '往来单位', '客户名称', '供应商', '单位名称'],
                    'account_code2_col': ['账户代码2', '科目代码2', '辅助核算代码', '客户代码'],
                    'opening_balance_col': ['期初余额', '期初数', '年初余额'],
                    'debit_amount_col': ['借方金额', '借方发生额', '借方', '本期增加'],
                    'credit_amount_col': ['贷方金额', '贷方发生额', '贷方', '本期减少'],
                    'closing_balance_col': ['期末余额', '期末数', '年末余额'],
                    'seq_col': ['序号', 'No', '编号', '行号'],
                }
            
                INVALID_KEYWORDS = ['合计', '小计', '序号', '账户名称', '项目名称', '编制', '复核', '日期', '总计']
            
                results = []
                transfer_records = []
                total_files = sum(len(files) for files in company_archives.values())
                processed_count = 0
                
                for company_name, archive_files in company_archives.items():
                    if company_name == "_根目录_":
                        self.root.after(0, lambda: self.log(f"\n📂 处理根目录下的底稿文件:"))
                    else:
                        self.root.after(0, lambda c=company_name: self.log(f"\n📂 处理公司: {c}"))
                    
                    self.root.after(0, lambda: self.log("📊 正在查找匹配的余额表文件..."))
                    balance_file = find_balance_file(balance_folder_path, company_name)
                    
                    if not balance_file:
                        self.root.after(0, lambda c=company_name: self.log(f"  ⚠ 未找到与'{c}'匹配的余额表文件，跳过该公司"))
                        for af in archive_files:
                            results.append({'file': af.name, 'status': 'skipped', 'reason': f'未找到公司"{company_name}"的余额表'})
                        continue
                    
                    self.root.after(0, lambda f=balance_file.name: self.log(f"  ✓ 匹配到余额表: {f}"))
                    
                    try:
                        balance_df = pd.read_excel(balance_file, header=0, index_col=None)
                        self.root.after(0, lambda n=len(balance_df): self.log(f"  ✓ 已加载余额表: {n} 条记录"))
                    except Exception as e:
                        self.root.after(0, lambda c=company_name, err=str(e): self.log(f"  ✗ 读取'{c}'的余额表失败: {err}"))
                        for af in archive_files:
                            results.append({'file': af.name, 'status': 'error', 'reason': f'读取余额表失败: {e}'})
                        continue
                    
                    for archive_path in archive_files:
                        processed_count += 1
                        filename = archive_path.name
                        
                        self.root.after(0, lambda f=filename, pc=processed_count, tf=total_files: 
                            self.log(f"  处理 ({pc}/{tf}): {f}"))
                        
                        col_report = None
                        col_account = None
                        col_code2 = None
                        col_opening = None
                        col_debit = None
                        col_credit = None
                        col_closing = None
                        
                        self.root.after(0, lambda: self.log(f"    开始查找余额表列，共 {len(balance_df.columns)} 列"))
                        
                        for col in balance_df.columns:
                            col_str = str(col).strip()
                            col_lower = col_str.lower().replace(' ', '').replace('_', '')
                            
                            if '报表科目名称' in col_str:
                                col_report = col
                                self.root.after(0, lambda c=col: self.log(f"      找到报表科目名称列: '{c}'"))
                            
                            if col_account is None:
                                if '账户名称' in col_str:
                                    col_account = col
                                    self.root.after(0, lambda c=col: self.log(f"      找到账户名称列(1): '{c}'"))
                                elif '客户' in col_str and '名称' in col_str:
                                    col_account = col
                                    self.root.after(0, lambda c=col: self.log(f"      找到账户名称列(2): '{c}'"))
                                elif col_str == '往来单位':
                                    col_account = col
                                    self.root.after(0, lambda c=col: self.log(f"      找到账户名称列(3): '{c}'"))
                                elif '单位' in col_str and '名称' in col_str and '科目' not in col_str:
                                    col_account = col
                                    self.root.after(0, lambda c=col: self.log(f"      找到账户名称列(4): '{c}'"))
                            
                            if '账户代码2' in col_str or ('代码2' in col_str and '科目' not in col_str):
                                col_code2 = col
                            
                            if '期初余额' in col_str or col_lower in ['期初数', '年初余额']:
                                col_opening = col
                            
                            if '借方金额' in col_str or '借方发生额' in col_str or col_lower == '借方':
                                col_debit = col
                            
                            if '贷方金额' in col_str or '贷方发生额' in col_str or col_lower == '贷方':
                                col_credit = col
                            
                            if '期末余额' in col_str or col_lower in ['期末数', '年末余额']:
                                col_closing = col
                        
                        self.root.after(0, lambda cols=list(balance_df.columns): self.log(f"    所有列名: {cols}"))
                        self.root.after(0, lambda r=col_report, a=col_account: self.log(f"    列查找结果: 报表科目={r}, 账户名称={a}"))
                        
                        subject_name = None
                        for name, cfg in INTERCOURSE_SUBJECT_CONFIG.items():
                            for keyword in cfg['keywords']:
                                if keyword in filename:
                                    subject_name = name
                                    break
                            if subject_name:
                                break
                        
                        if not subject_name:
                            results.append({'file': filename, 'status': 'skipped', 'reason': '无法识别科目类型'})
                            continue
                        
                        try:
                            wb = load_workbook(archive_path, data_only=False, read_only=True)
                            self.root.after(0, lambda sheets=wb.sheetnames: self.log(f"    工作表列表: {sheets}"))
                            
                            detail_current = None
                            
                            for sheet_name in wb.sheetnames:
                                if has_bennian(sheet_name) and not has_shangnian(sheet_name):
                                    detail_current = sheet_name
                                    self.root.after(0, lambda s=sheet_name: self.log(f"    匹配到本年表: '{s}'"))
                                    break
                            
                            if not detail_current:
                                for sheet_name in wb.sheetnames:
                                    if has_mingxi(sheet_name) and not has_shangnian(sheet_name):
                                        detail_current = sheet_name
                                        self.root.after(0, lambda s=sheet_name: self.log(f"    备选匹配到明细表: '{s}'"))
                                        break
                            
                            wb.close()
                        
                            if not detail_current:
                                results.append({'file': filename, 'status': 'skipped', 'reason': '缺少明细表-本年工作表'})
                                continue
                        except Exception as e:
                            results.append({'file': filename, 'status': 'skipped', 'reason': f'读取底稿结构失败: {e}'})
                            continue
                        
                        try:
                            if not col_report:
                                results.append({'file': filename, 'status': 'error', 'reason': f'找不到报表科目名称列'})
                                continue
                            if not col_account:
                                results.append({'file': filename, 'status': 'error', 'reason': f'找不到账户名称列'})
                                continue
                            
                            aliases = INTERCOURSE_SUBJECT_CONFIG[subject_name]['aliases']
                            self.root.after(0, lambda s=subject_name, a=aliases: self.log(f"    查找科目: {s}, 别名: {a}"))
                            
                            df = balance_df[balance_df[col_report].isin(aliases)].copy()
                            self.root.after(0, lambda n=len(df): self.log(f"    科目筛选后: {n} 条记录"))
                        
                            if df.empty:
                                results.append({'file': filename, 'status': 'skipped', 'reason': '没有符合条件的明细数据'})
                                continue
                        
                            df[col_account] = df[col_account].astype(str).str.strip()
                            df = df[df[col_account].notna() & (df[col_account] != '') & (df[col_account] != 'nan')]
                        
                            for keyword in INVALID_KEYWORDS:
                                df = df[~df[col_account].str.contains(keyword, na=False)]
                        
                            if df.empty:
                                results.append({'file': filename, 'status': 'skipped', 'reason': '过滤后没有有效数据'})
                                continue
                        
                            result_data = pd.DataFrame({
                                '账户名称': df[col_account],
                                '账户代码2': df[col_code2].fillna('').astype(str).str.strip() if col_code2 else '',
                                '期初余额': pd.to_numeric(df[col_opening], errors='coerce').fillna(0) if col_opening else 0,
                                '借方金额': pd.to_numeric(df[col_debit], errors='coerce').fillna(0) if col_debit else 0,
                                '贷方金额': pd.to_numeric(df[col_credit], errors='coerce').fillna(0) if col_credit else 0,
                                '期末余额': pd.to_numeric(df[col_closing], errors='coerce').fillna(0) if col_closing else 0,
                            }).reset_index(drop=True)
                        
                            result_data = result_data.groupby(['账户名称', '账户代码2'], as_index=False).agg({
                                '期初余额': 'sum', '借方金额': 'sum', '贷方金额': 'sum', '期末余额': 'sum'
                            })
                        
                        except Exception as e:
                            results.append({'file': filename, 'status': 'error', 'reason': f'筛选数据失败: {e}'})
                            continue
                        
                        try:
                            wb = load_workbook(archive_path)
                            ws = wb[detail_current]
                        
                            max_scan_rows = min(15, ws.max_row)
                            header_row = None
                            col_map = {}
                        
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
                            
                                core_columns = ['account_col', 'opening_balance_col', 'debit_amount_col', 
                                              'credit_amount_col', 'closing_balance_col']
                                if all(col in found_cols for col in core_columns):
                                    if 'account_code2_col' not in found_cols:
                                        found_cols['account_code2_col'] = found_cols.get('account_col', 2) + 1
                                    if 'seq_col' not in found_cols:
                                        found_cols['seq_col'] = 1
                                    header_row = row_idx
                                    col_map = found_cols
                                    break
                        
                            if not header_row:
                                header_row = 9
                                col_map = {}
                                
                                for col_idx in range(1, ws.max_column + 1):
                                    cell_value = ws.cell(row=header_row, column=col_idx).value
                                    if not cell_value:
                                        continue
                                    cell_str = str(cell_value).strip().replace(' ', '').replace('\n', '').replace('\t', '')
                                    
                                    for col_key, keywords in HEADER_KEYWORDS.items():
                                        if col_key in col_map:
                                            continue
                                        if any(keyword in cell_str for keyword in keywords):
                                            col_map[col_key] = col_idx
                                            break
                                
                                defaults = {
                                    'seq_col': 1,
                                    'account_col': 2,
                                    'account_code2_col': 3,
                                    'opening_balance_col': 6,
                                    'debit_amount_col': 7,
                                    'credit_amount_col': 8,
                                    'closing_balance_col': 9
                                }
                                for col_key, default_val in defaults.items():
                                    if col_key not in col_map:
                                        col_map[col_key] = default_val
                                
                                self.root.after(0, lambda hr=header_row, cm=col_map: 
                                    self.log(f"    未识别表头，使用第{hr}行，列映射: {cm}"))
                            else:
                                self.root.after(0, lambda hr=header_row, cm=col_map: 
                                    self.log(f"    识别表头在第{hr}行, 列映射: {cm}"))
                        
                            merged_ranges = list(ws.merged_cells.ranges)
                            for merged_range in merged_ranges:
                                min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
                                if min_row > header_row:
                                    ws.unmerge_cells(str(merged_range))
                                    top_left_value = ws.cell(row=min_row, column=min_col).value
                                    for row in range(min_row, max_row + 1):
                                        for col in range(min_col, max_col + 1):
                                            if ws.cell(row=row, column=col).value is None:
                                                ws.cell(row=row, column=col).value = top_left_value
                            
                            self.root.after(0, lambda hr=header_row: self.log(f"    清除旧数据（从第{hr+1}行开始）"))
                            for row_idx in range(header_row + 1, ws.max_row + 1):
                                for col_key in ['seq_col', 'account_col', 'account_code2_col', 
                                               'opening_balance_col', 'debit_amount_col', 
                                               'credit_amount_col', 'closing_balance_col']:
                                    if col_key in col_map:
                                        ws.cell(row=row_idx, column=col_map[col_key]).value = None
                        
                            self.root.after(0, lambda n=len(result_data): self.log(f"    写入 {n} 条新数据"))
                            start_row = header_row + 1
                            for idx, row_data in result_data.iterrows():
                                row_num = start_row + idx
                                ws.cell(row=row_num, column=col_map['seq_col']).value = idx + 1
                                ws.cell(row=row_num, column=col_map['account_col']).value = row_data['账户名称']
                                if 'account_code2_col' in col_map:
                                    ws.cell(row=row_num, column=col_map['account_code2_col']).value = row_data['账户代码2']
                                ws.cell(row=row_num, column=col_map['opening_balance_col']).value = row_data['期初余额']
                                ws.cell(row=row_num, column=col_map['debit_amount_col']).value = row_data['借方金额']
                                ws.cell(row=row_num, column=col_map['credit_amount_col']).value = row_data['贷方金额']
                                ws.cell(row=row_num, column=col_map['closing_balance_col']).value = row_data['期末余额']
                            
                            related_party_file = self.step3_related_party_var.get()
                            if related_party_file and Path(related_party_file).exists():
                                self._match_related_party(ws, header_row, start_row, len(result_data), 
                                                          related_party_file, filename)
                        
                            wb.save(archive_path)
                            wb.close()
                        
                            record = {
                                'subject_name': subject_name,
                                'archive_name': filename,
                                'record_count': len(result_data),
                                'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                            }
                            transfer_records.append(record)
                        
                            results.append({
                                'file': filename,
                                'status': 'success',
                                'subject': subject_name,
                                'records': len(result_data)
                            })
                        
                        except Exception as e:
                            results.append({'file': filename, 'status': 'error', 'reason': f'写入底稿失败: {e}'})
                
                if transfer_records:
                    report_df = pd.DataFrame(transfer_records)
                    timestamp_str = datetime.now().strftime('%Y%m%d_%H%M%S')
                    report_path = folder_path / f'搬运清单_{timestamp_str}.xlsx'
                    report_df.to_excel(report_path, index=False)
                
                # 显示结果
                success_count = sum(1 for r in results if r['status'] == 'success')
                skipped_count = sum(1 for r in results if r['status'] == 'skipped')
                failed_count = len(results) - success_count - skipped_count
                
                self.root.after(0, lambda: self.log(f"✓ 处理完成: 总计 {len(results)} 个文件"))
                self.root.after(0, lambda: self.log(f"  - 成功: {success_count}"))
                self.root.after(0, lambda: self.log(f"  - 跳过: {skipped_count}"))
                if failed_count > 0:
                    self.root.after(0, lambda: self.log(f"  - 失败: {failed_count}"))
                
                for r in results:
                    if r['status'] == 'success':
                        self.root.after(0, lambda r=r: self.log(f"  ✓ {r['file']}: {r.get('subject', '')} ({r.get('records', 0)}条)"))
                    elif r['status'] == 'skipped':
                        self.root.after(0, lambda r=r: self.log(f"  ○ {r['file']}: {r.get('reason', '跳过')}"))
                    elif r['status'] == 'error':
                        self.root.after(0, lambda r=r: self.log(f"  ✗ {r['file']}: {r.get('reason', '失败')}"))
                
                self.root.after(0, lambda: self.log("=" * 50))
                self.root.after(0, lambda: self.log("✅ 步骤3执行完成！"))
                self.root.after(0, lambda: messagebox.showinfo("成功", f"步骤3执行完成！\\n成功: {success_count}, 跳过: {skipped_count}"))
                
            except Exception as e:
                import traceback
                error_msg = str(e)
                self.root.after(0, lambda: self.log(f"✗ 执行失败: {error_msg}"))
                self.root.after(0, lambda: self.log(traceback.format_exc()))
                self.root.after(0, lambda: messagebox.showerror("错误", f"执行失败: {error_msg}"))
        
        threading.Thread(target=do_step3, daemon=True).start()

    def _match_related_party(self, ws, header_row, start_row, data_count, related_party_file_path, archive_filename):
        """匹配关联方清单"""
        try:
            related_party_file = Path(related_party_file_path)
            
            if not related_party_file.exists():
                self.root.after(0, lambda: self.log(f"    关联方清单文件不存在"))
                return
            
            self.root.after(0, lambda f=related_party_file.name: self.log(f"    加载关联方清单: {f}"))
            
            # 读取关联方清单
            rp_df = pd.read_excel(related_party_file, header=0)
            self.root.after(0, lambda cols=list(rp_df.columns): self.log(f"    关联方清单列: {cols}"))
            
            # 查找单位名称列和关联方性质列（使用Unicode转义）
            # 单位名称=\u5355\u4f4d\u540d\u79f0, 公司名称=\u516c\u53f8\u540d\u79f0, 客户名称=\u5ba2\u6237\u540d\u79f0
            # 性质=\u6027\u8d28, 类型=\u7c7b\u578b, 关联方=\u5173\u8054\u65b9
            name_col = None
            type_col = None
            for col in rp_df.columns:
                col_str = str(col)
                # 匹配名称列
                if ('\u5355\u4f4d\u540d\u79f0' in col_str or  # 单位名称
                    '\u516c\u53f8\u540d\u79f0' in col_str or  # 公司名称
                    '\u5ba2\u6237\u540d\u79f0' in col_str or  # 客户名称
                    '\u4f9b\u5e94\u5546' in col_str or        # 供应商
                    '\u540d\u79f0' in col_str):               # 名称
                    name_col = col
                # 匹配性质列
                if ('\u6027\u8d28' in col_str or             # 性质
                    '\u7c7b\u578b' in col_str or             # 类型
                    '\u5173\u8054\u65b9' in col_str):        # 关联方
                    type_col = col
            
            self.root.after(0, lambda n=name_col, t=type_col: self.log(f"    识别列: 名称列={n}, 性质列={t}"))
            
            if not name_col:
                self.root.after(0, lambda: self.log(f"    关联方清单缺少单位名称列，跳过"))
                return
            
            # 构建关联方字典
            related_party_dict = {}
            for _, row in rp_df.iterrows():
                name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ''
                if name and name != 'nan' and name != 'None':
                    rp_type = str(row[type_col]).strip() if type_col and pd.notna(row[type_col]) else '关联方'
                    related_party_dict[name] = rp_type
            
            self.root.after(0, lambda n=len(related_party_dict): self.log(f"    关联方清单: {n} 条记录"))
            
            # 查找"账户名称"列（使用Unicode转义避免编码问题）
            # 账户名称=\u8d26\u6237\u540d\u79f0, 客户名称=\u5ba2\u6237\u540d\u79f0, 单位名称=\u5355\u4f4d\u540d\u79f0
            account_col_idx = None
            for col_idx in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=header_row, column=col_idx).value
                if cell_value:
                    val_str = str(cell_value).strip()
                    if (val_str == '\u8d26\u6237\u540d\u79f0' or  # 账户名称
                        val_str == '\u5ba2\u6237\u540d\u79f0' or  # 客户名称
                        val_str == '\u5355\u4f4d\u540d\u79f0' or  # 单位名称
                        val_str == '\u5f80\u6765\u5355\u4f4d'):  # 往来单位
                        account_col_idx = col_idx
                        break
            
            if not account_col_idx:
                self.root.after(0, lambda: self.log(f"    未找到账户名称列，跳过关联方匹配"))
                return
            
            self.root.after(0, lambda c=account_col_idx: self.log(f"    账户名称列: 第{c}列"))
            
            # 查找或创建"关联方性质"列（在数据区域右侧）
            # 关联方=\u5173\u8054\u65b9, 性质=\u6027\u8d28
            rp_col_idx = None
            for col_idx in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=header_row, column=col_idx).value
                if cell_value:
                    val_str = str(cell_value)
                    if '\u5173\u8054\u65b9' in val_str or '\u6027\u8d28' in val_str:
                        rp_col_idx = col_idx
                        break
            
            if not rp_col_idx:
                # 在数据区域最右侧创建（找到有表头的最后一列）
                last_col_with_header = 0
                for col_idx in range(1, ws.max_column + 1):
                    if ws.cell(row=header_row, column=col_idx).value:
                        last_col_with_header = col_idx
                
                rp_col_idx = last_col_with_header + 1
                ws.cell(row=header_row, column=rp_col_idx).value = '关联方性质'
                self.root.after(0, lambda c=rp_col_idx: self.log(f"    创建'关联方性质'列: 第{c}列"))
            else:
                self.root.after(0, lambda c=rp_col_idx: self.log(f"    使用现有'关联方性质'列: 第{c}列"))
            
            # 匹配并填充关联方性质
            matched_count = 0
            non_matched_count = 0
            
            for row_idx in range(start_row, start_row + data_count):
                account_name = ws.cell(row=row_idx, column=account_col_idx).value
                if not account_name:
                    continue
                
                account_name_str = str(account_name).strip()
                
                # 跳过合计行
                if account_name_str in ['合计', '小计', '总计']:
                    continue
                
                # 精确匹配
                if account_name_str in related_party_dict:
                    ws.cell(row=row_idx, column=rp_col_idx).value = related_party_dict[account_name_str]
                    matched_count += 1
                else:
                    # 模糊匹配：关联方名称包含在账户名称中，或反之
                    found = False
                    for rp_name, rp_type in related_party_dict.items():
                        if rp_name in account_name_str or account_name_str in rp_name:
                            ws.cell(row=row_idx, column=rp_col_idx).value = rp_type
                            matched_count += 1
                            found = True
                            break
                    
                    if not found:
                        ws.cell(row=row_idx, column=rp_col_idx).value = '非关联方'
                        non_matched_count += 1
            
            self.root.after(0, lambda m=matched_count, n=non_matched_count: 
                self.log(f"    关联方匹配: {m} 条匹配, {n} 条非关联方"))
            
        except Exception as e:
            import traceback
            self.root.after(0, lambda err=str(e): self.log(f"    关联方匹配出错: {err}"))
            self.root.after(0, lambda: self.log(traceback.format_exc()))

    def run_step3_aging(self):
        """步骤3：分账龄分析"""
        archive_folder = self.step3_archive_folder_var.get()
        
        if not archive_folder:
            messagebox.showerror("错误", "请选择底稿文件夹")
            return
        
        self.log("=" * 50)
        self.log("步骤3: 分账龄分析")
        self.log(f"底稿文件夹: {archive_folder}")
        
        def do_aging():
            try:
                import sys
                sys.path.insert(0, str(Path(__file__).parent.parent.parent))
                from 往来账龄分析.scripts.aging_analyzer import AgingAnalyzerEngine
                
                engine = AgingAnalyzerEngine(log_callback=lambda msg, level: 
                    self.root.after(0, lambda m=msg: self.log(f"  {m}")))
                
                folder_path = Path(archive_folder)
                
                # 扫描并处理
                sources = engine.scan_and_pair_files(folder_path)
                
                if not sources:
                    self.root.after(0, lambda: messagebox.showwarning("提示", "未找到可处理的底稿文件"))
                    return
                
                self.root.after(0, lambda n=len(sources): self.log(f"发现 {n} 个科目待处理"))
                
                success_count = 0
                failed_count = 0
                
                for idx, (unique_key, source) in enumerate(sources.items(), 1):
                    display_name = f"{source.company_name}/{source.subject_name}" if source.company_name else source.subject_name
                    self.root.after(0, lambda d=display_name: self.log(f"处理 ({idx}/{len(sources)}): {d}"))
                    
                    success = engine.process_single_subject(source)
                    
                    if success:
                        success_count += 1
                        # 添加合计行
                        self._add_total_row(source)
                    else:
                        failed_count += 1
                
                self.root.after(0, lambda: self.log("=" * 50))
                self.root.after(0, lambda: self.log(f"✅ 分账龄完成！成功: {success_count}, 失败: {failed_count}"))
                self.root.after(0, lambda: messagebox.showinfo("完成", f"分账龄分析完成！\n成功: {success_count}\n失败: {failed_count}"))
                
            except Exception as e:
                import traceback
                error_msg = str(e)
                self.root.after(0, lambda: self.log(f"✗ 分账龄失败: {error_msg}"))
                self.root.after(0, lambda: self.log(traceback.format_exc()))
                self.root.after(0, lambda: messagebox.showerror("错误", f"分账龄失败: {error_msg}"))
        
        threading.Thread(target=do_aging, daemon=True).start()

    def _add_total_row(self, source):
        """在明细表-本年最后添加合计行"""
        try:
            from openpyxl import load_workbook
            from openpyxl.styles import Font
            
            file_path = source.file_path
            sheet_name = source.current_year_sheet
            
            wb = load_workbook(file_path)
            ws = wb[sheet_name]
            
            # 查找表头行（假设已经知道表头行位置）
            header_row = None
            for row_idx in range(1, min(20, ws.max_row + 1)):
                for col_idx in range(1, min(15, ws.max_column + 1)):
                    if ws.cell(row=row_idx, column=col_idx).value == '账户名称':
                        header_row = row_idx
                        break
                if header_row:
                    break
            
            if not header_row:
                wb.close()
                return
            
            # 查找关键列
            col_indices = {}
            for col_idx in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=header_row, column=col_idx).value
                if not cell_value:
                    continue
                val_str = str(cell_value).strip()
                if val_str == '账户名称':
                    col_indices['account'] = col_idx
                elif '期初余额' in val_str:
                    col_indices['opening'] = col_idx
                elif '借方金额' in val_str or '借方发生额' in val_str:
                    col_indices['debit'] = col_idx
                elif '贷方金额' in val_str or '贷方发生额' in val_str:
                    col_indices['credit'] = col_idx
                elif '期末余额' in val_str:
                    col_indices['closing'] = col_idx
                # 账龄列
                elif '1年以内' in val_str:
                    col_indices['age_1y'] = col_idx
                elif '1-2年' in val_str:
                    col_indices['age_1_2y'] = col_idx
                elif '2-3年' in val_str:
                    col_indices['age_2_3y'] = col_idx
                elif '3年以上' in val_str or '3-4年' in val_str:
                    col_indices['age_3y_plus'] = col_idx
            
            # 找到数据最后一行（排除已有的合计行）
            last_data_row = None
            for row_idx in range(header_row + 1, ws.max_row + 1):
                account_val = ws.cell(row=row_idx, column=col_indices.get('account', 1)).value
                if account_val and str(account_val).strip() not in ['合计', '小计', '总计']:
                    last_data_row = row_idx
            
            if not last_data_row:
                wb.close()
                return
            
            # 在数据行后插入或更新合计行
            total_row = last_data_row + 1
            
            # 如果下一行已经是合计行，清除它
            if ws.cell(row=total_row, column=col_indices.get('account', 1)).value == '合计':
                # 清除旧合计行
                for col_idx in range(1, ws.max_column + 1):
                    ws.cell(row=total_row, column=col_idx).value = None
            
            # 写入合计行
            ws.cell(row=total_row, column=col_indices.get('account', 1)).value = '合计'
            ws.cell(row=total_row, column=col_indices.get('account', 1)).font = Font(bold=True)
            
            # 对数值列添加SUM公式
            data_start = header_row + 1
            data_end = last_data_row
            
            for col_name, col_idx in col_indices.items():
                if col_name != 'account':
                    ws.cell(row=total_row, column=col_idx).value = f"=SUM({ws.cell(row=data_start, column=col_idx).column_letter}{data_start}:{ws.cell(row=data_end, column=col_idx).column_letter}{data_end})"
                    ws.cell(row=total_row, column=col_idx).font = Font(bold=True)
            
            wb.save(file_path)
            wb.close()
            self.root.after(0, lambda: self.log(f"    已添加合计行: 第{total_row}行"))
            
        except Exception as e:
            self.root.after(0, lambda err=str(e): self.log(f"    添加合计行失败: {err}"))

    def run_step3_reconciliation(self):
        """步骤3：报表取数核对（使用未审报表取数skill）"""
        report_file = self.step3_report_extract_var.get()
        archive_folder = self.step3_archive_folder_var.get()
        
        if not report_file:
            messagebox.showerror("错误", "请选择报表取数结果文件")
            return
        if not archive_folder:
            messagebox.showerror("错误", "请选择底稿文件夹")
            return
        
        self.log("=" * 50)
        self.log("步骤3: 报表取数核对")
        self.log(f"报表取数文件: {Path(report_file).name}")
        self.log(f"底稿文件夹: {archive_folder}")
        
        def do_reconciliation():
            try:
                # 导入未审报表取数skill
                import sys
                skills_dir = Path(__file__).parent.parent.parent
                sys.path.insert(0, str(skills_dir))
                from 未审报表取数.scripts.reconciliation import run_reconciliation
                
                # 定义日志回调
                def log_handler(msg):
                    self.root.after(0, lambda: self.log(f"  {msg}"))
                
                # 定义进度回调
                def progress_handler(current, total, filename):
                    self.root.after(0, lambda: self.log(f"  处理 ({current}/{total}): {filename}"))
                
                # 执行核对
                result = run_reconciliation(
                    report_file=report_file,
                    archive_folder=archive_folder,
                    log_callback=log_handler,
                    progress_callback=progress_handler
                )
                
                # 显示结果
                self.root.after(0, lambda: self.log("=" * 50))
                self.root.after(0, lambda: self.log(
                    f"报表核对完成！成功: {result['success']}, 跳过: {result['skipped']}, 失败: {result['failed']}"))
                self.root.after(0, lambda: messagebox.showinfo("完成", 
                    f"报表核对完成！\\n成功: {result['success']}\\n跳过: {result['skipped']}\\n失败: {result['failed']}"))
                
            except Exception as e:
                import traceback
                error_msg = str(e)
                self.root.after(0, lambda: self.log(f"报表核对失败: {error_msg}"))
                self.root.after(0, lambda: self.log(traceback.format_exc()))
                self.root.after(0, lambda: messagebox.showerror("错误", f"报表核对失败: {error_msg}"))
        
        threading.Thread(target=do_reconciliation, daemon=True).start()


    def show_step1_help(self):
        help_text = """步骤1: 报表取数

【输入】
1. 基础取数原则表 - 配置各公司报表取数规则
2. 输出目录 - 报表取数结果保存位置

【基础取数原则表格式】
路径信息 | 报表名称 | 报表工作表名称 | 公司全称 | 报表科目开始位置 | 报表科目结束位置 | 报表科目金额开始位置 | 报表科目金额结束位置

示例：
E:\\数据 | 1-讯汇.xlsx | 25A | 江苏讯汇科技 | A4 | A141 | B4 | B141

【数据清洗规则】
• 去除序号前缀：一、二、三、1. 2. 3. 等
• 去除括号内容：(xxx)、（xxx）
• 去除加减前缀：+、-、加、减
• 去除所有标点符号
• 删除金额为0的行

【输出】
• 报表取数结果.xlsx - 各公司清洗后的报表数据"""
        messagebox.showinfo("步骤1 说明", help_text)
    
    def show_step2_help(self):
        help_text = """步骤2: 清洗科目余额表

【输入】
1. 余额表文件夹 - 包含原始科目余额表Excel文件
2. 对照表文件 - 科目编码与报表科目名称对照表

【对照表格式要求】
必须包含以下列：
• 报表科目编码 - 4位编码，如1001、2202等
• 报表科目名称 - 对应的标准科目名称
• 财务报表取数列 - 取数来源（期末余额/借方发生额/贷方发生额）

【处理流程】
1. 读取所有科目余额表文件
2. 标准化列名（基于索引位置修改）
3. 提取报表科目编码（前4位）
4. 匹配对照表填充报表科目名称
5. 检查未匹配项，弹窗让用户手动修复
6. 添加公司名称列
7. 保存清洗后的文件
8. 一级科目汇总并保存

【输出】
• 清洗后_*.xlsx - 各公司清洗后的科目余额表
• 汇总结果.xlsx - 按报表科目名称汇总的结果
• 企业会计准则科目与报表项目对照表_更新.xlsx - 包含用户新增映射的对照表"""
        messagebox.showinfo("步骤2 说明", help_text)
    
    def show_step3_help(self):
        help_text = """步骤3: 执行往来科目

【功能说明】
直接根据底稿文件名识别往来科目，从余额表取数写入底稿
支持关联方匹配、分账龄分析和报表取数核对

【输入】
1. 余额表文件夹 - 步骤2输出的余额表文件夹（包含清洗后_*.xlsx）
2. 底稿文件夹 - 包含往来科目底稿的文件夹（会自动遍历子文件夹）
3. 关联方清单文件（可选）- 关联方清单Excel文件
4. 报表取数文件（可选）- 步骤1输出的报表取数结果.xlsx

【智能匹配】
系统根据底稿文件名自动匹配对应的余额表文件：
- 底稿文件名格式：公司名-科目名.xlsx
- 余额表文件名格式：清洗后_公司名.xlsx
- 支持精确匹配和模糊匹配

【支持的往来科目】
• 应收账款、预付账款、其他应收款（资产类）
• 应付账款、预收账款、合同负债、其他应付款（负债类）

【底稿文件名识别】
系统根据底稿文件名中的关键字识别科目类型：
- "应收" -> 应收账款
- "预付" -> 预付账款
- "其他应收" -> 其他应收款
- "应付" -> 应付账款
- "预收" -> 预收账款
- "合同负债" -> 合同负债
- "其他应付" -> 其他应付款

【底稿要求】
底稿文件需包含以下工作表：
• 审定表
• 明细表-本年（数据将写入此表）
• 明细表-上年（可选，用于账龄分析）

【功能按钮】
1. 🚚 执行搬运 - 将余额表数据搬运至底稿明细表-本年
2. 📊 分账龄 - 使用FIFO方法计算账龄分布
3. 📋 报表核对 - 将报表取数与底稿明细进行核对

【分账龄功能】
点击"分账龄"按钮，系统会：
1. 扫描底稿文件夹中的往来科目
2. 读取明细表-上年和明细表-本年的数据
3. 使用FIFO方法计算账龄分布
   - 资产类：6档（1年以内、1-2年、2-3年、3-4年、4-5年、5年以上）
   - 负债类：4档（1年以内、1-2年、2-3年、3年以上）
4. 在明细表-本年添加账龄列
5. 在数据最后添加合计行

【报表核对功能】
点击"📋 报表核对"按钮，系统会：
1. 读取报表取数结果文件
2. 扫描底稿文件夹
3. 根据文件名匹配公司和科目
4. 在审定表数据区域右侧写入核对数据：
   - 第1行: "报表未审数"（标题）和"差异"（标题）
   - 第2行: 报表金额和差异值
5. 差异值 = 报表金额 - 明细表期末余额合计
6. 差异不为0时高亮显示（黄色背景）
7. 位置在现有数据区域右侧，确保在打印区域外

【关联方清单格式】
Excel文件，需包含以下列：
• 单位名称/公司名称/客户名称 - 往来单位名称
• 性质/类型/关联方 - 关联方性质（如"控股股东","子公司"等）

匹配不到的单位将自动标记为"非关联方"

【输出】
• 已填充数据的底稿文件（直接修改原文件）
• 搬运清单_YYYYMMDD_HHMMSS.xlsx（保存到底稿文件夹）
• 关联方性质列（写入明细表-本年）
• 账龄分布列（分账龄后写入）
• 合计行（分账龄后自动添加）
• 报表核对数据（写入审定表M/N列）"""
        messagebox.showinfo("步骤3 说明", help_text)


def run_toolkit_gui():
    root = tk.Tk()
    app = ToolkitGUI(root)
    root.mainloop()


if __name__ == "__main__":
    run_toolkit_gui()
