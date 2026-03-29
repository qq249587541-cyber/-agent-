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
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path
from datetime import datetime

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class ConfigManager:
    """配置管理器"""
    CONFIG_FILE = Path.home() / '.kimi' / 'financial_toolkit_config.json'
    
    def __init__(self):
        self.config = {
            'step1_config_file': '',
            'step1_report_folder': '',
            'step1_raw_balance_file': '',
            'step1_output_folder': '',
            'step2_cleaned_balance_folder': '',
            'step2_mapping_file': '',
            'step2_archive_folder': '',
            'step2_related_party_file': '',
            'step3_archive_folder': '',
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
        
        flow_text = ("📋基础取数原则表 + 📁各公司报表文件夹 + 📄原始余额表\n"
                    "                    ↓\n"
                    "           ┌─────────────────┐\n"
                    "           │   步骤1: 取数   │\n"
                    "           │   清洗、核对    │\n"
                    "           └────────┬────────┘\n"
                    "                    ↓\n"
                    "           📁 清洗后余额表\n"
                    "                    ↓\n"
                    "           ┌─────────────────┐\n"
                    "           │   步骤2: 搬运   │\n"
                    "           └────────┬────────┘\n"
                    "                    ↓\n"
                    "           📁 已搬运底稿\n"
                    "                    ↓\n"
                    "           ┌─────────────────┐\n"
                    "           │   步骤3: 自动化 │\n"
                    "           └────────┬────────┘\n"
                    "                    ↓\n"
                    "           ✅ 完成底稿")
        
        flow_label = ttk.Label(flow_frame, text=flow_text, 
                              font=('Consolas', 8), 
                              justify='center',
                              foreground='#555')
        flow_label.pack()
    
    def setup_step1(self, parent):
        """步骤1：报表取数与核对（可折叠）"""
        step_frame = CollapsibleFrame(parent, "步骤1: 报表取数与核对 + 余额表清洗", 
                                      expanded=True)
        step_frame.pack(fill='x', pady=5)
        
        content = step_frame.get_content_frame()
        
        # 描述
        ttk.Label(content, text="📋 从各公司报表取数，清洗并核对原始余额表",
                 font=('微软雅黑', 9), foreground='#666').pack(anchor='w', pady=(0, 5))
        
        # 基础取数原则表
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="基础取数原则表:", width=16).pack(side='left')
        self.step1_config_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step1_config_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_file(self.step1_config_var, "选择基础取数原则表")).pack(side='left')
        
        # 各公司报表文件夹
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="各公司报表文件夹:", width=16).pack(side='left')
        self.step1_report_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step1_report_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step1_report_var, "选择各公司报表文件夹")).pack(side='left')
        
        # 原始科目余额表
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="原始科目余额表:", width=16).pack(side='left')
        self.step1_raw_balance_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step1_raw_balance_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_file(self.step1_raw_balance_var, "选择原始科目余额表")).pack(side='left')
        
        # 输出目录
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="清洗后输出目录:", width=16).pack(side='left')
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
        """步骤2：搬运底稿数据（可折叠）"""
        step_frame = CollapsibleFrame(parent, "步骤2: 搬运底稿数据", 
                                      expanded=False)
        step_frame.pack(fill='x', pady=5)
        
        content = step_frame.get_content_frame()
        
        ttk.Label(content, text="🚚 将清洗后的余额表数据搬运到对应底稿",
                 font=('微软雅黑', 9), foreground='#666').pack(anchor='w', pady=(0, 5))
        
        # 清洗后余额表目录
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="清洗后余额表目录:", width=16).pack(side='left')
        self.step2_cleaned_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step2_cleaned_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step2_cleaned_var, "选择清洗后余额表目录")).pack(side='left')
        ttk.Button(row, text="自动", width=5,
                  command=self.auto_get_step1_output).pack(side='left', padx=2)
        
        # 对照表
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="对照表文件:", width=16).pack(side='left')
        self.step2_mapping_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step2_mapping_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_file(self.step2_mapping_var, "选择对照表")).pack(side='left')
        
        # 底稿文件夹
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="底稿文件夹:", width=16).pack(side='left')
        self.step2_archive_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step2_archive_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step2_archive_var, "选择底稿文件夹")).pack(side='left')
        
        # 关联方清单（可选）
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="关联方清单:", width=16).pack(side='left')
        self.step2_related_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step2_related_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_file(self.step2_related_var, "选择关联方清单")).pack(side='left')
        ttk.Label(row, text="(可选)", foreground='gray').pack(side='left', padx=3)
        
        # 执行按钮
        btn_frame = ttk.Frame(content)
        btn_frame.pack(fill='x', pady=8)
        
        tk.Button(btn_frame, text="🚚 执行步骤2",
                 bg=self.colors['success'], fg='white',
                 font=('微软雅黑', 10, 'bold'), height=1,
                 command=self.run_step2).pack(side='left', padx=3)
        ttk.Button(btn_frame, text="📖 说明", width=6,
                  command=self.show_step2_help).pack(side='left', padx=3)
    
    def setup_step3(self, parent):
        """步骤3：底稿自动化（可折叠）"""
        step_frame = CollapsibleFrame(parent, "步骤3: 底稿自动化", 
                                      expanded=False)
        step_frame.pack(fill='x', pady=5)
        
        content = step_frame.get_content_frame()
        
        ttk.Label(content, text="⚡ 对搬运后的底稿进行自动化处理",
                 font=('微软雅黑', 9), foreground='#666').pack(anchor='w', pady=(0, 5))
        
        # 功能选择
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="功能选择:", width=16).pack(side='left')
        self.step3_func_var = tk.StringVar(value="aging")
        ttk.Radiobutton(row, text="账龄分析", variable=self.step3_func_var, value="aging").pack(side='left', padx=5)
        ttk.Radiobutton(row, text="(更多功能开发中...)", variable=self.step3_func_var, value="other", state='disabled').pack(side='left')
        
        # 已搬运底稿文件夹
        row = ttk.Frame(content)
        row.pack(fill='x', pady=2)
        ttk.Label(row, text="已搬运底稿文件夹:", width=16).pack(side='left')
        self.step3_archive_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.step3_archive_var).pack(side='left', fill='x', expand=True, padx=3)
        ttk.Button(row, text="浏览", width=6,
                  command=lambda: self.browse_folder(self.step3_archive_var, "选择已搬运底稿文件夹")).pack(side='left')
        ttk.Button(row, text="自动", width=5,
                  command=self.auto_get_step2_output).pack(side='left', padx=2)
        
        # 执行按钮
        btn_frame = ttk.Frame(content)
        btn_frame.pack(fill='x', pady=8)
        
        tk.Button(btn_frame, text="⚡ 执行步骤3",
                 bg=self.colors['warning'], fg='white',
                 font=('微软雅黑', 10, 'bold'), height=1,
                 command=self.run_step3).pack(side='left', padx=3)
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
    
    def auto_get_step1_output(self):
        output = self.step1_output_var.get()
        if output:
            self.step2_cleaned_var.set(output)
            self.log(f"已自动获取步骤1输出: {output}")
        else:
            messagebox.showwarning("提示", "步骤1输出目录未设置")
    
    def auto_get_step2_output(self):
        archive = self.step2_archive_var.get()
        if archive:
            self.step3_archive_var.set(archive)
            self.log(f"已自动获取步骤2底稿: {archive}")
        else:
            messagebox.showwarning("提示", "步骤2底稿文件夹未设置")
    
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
        self.config_manager.set('step1_raw_balance_file', self.step1_raw_balance_var.get())
        self.config_manager.set('step1_output_folder', self.step1_output_var.get())
        self.config_manager.set('step2_cleaned_balance_folder', self.step2_cleaned_var.get())
        self.config_manager.set('step2_mapping_file', self.step2_mapping_var.get())
        self.config_manager.set('step2_archive_folder', self.step2_archive_var.get())
        self.config_manager.set('step2_related_party_file', self.step2_related_var.get())
        self.config_manager.set('step3_archive_folder', self.step3_archive_var.get())
        
        if self.config_manager.save():
            self.log("✓ 配置已保存")
            messagebox.showinfo("成功", "配置已保存")
        else:
            messagebox.showerror("错误", "配置保存失败")
    
    def load_config(self):
        if self.config_manager.load():
            self.step1_config_var.set(self.config_manager.get('step1_config_file'))
            self.step1_report_var.set(self.config_manager.get('step1_report_folder'))
            self.step1_raw_balance_var.set(self.config_manager.get('step1_raw_balance_file'))
            self.step1_output_var.set(self.config_manager.get('step1_output_folder'))
            self.step2_cleaned_var.set(self.config_manager.get('step2_cleaned_balance_folder'))
            self.step2_mapping_var.set(self.config_manager.get('step2_mapping_file'))
            self.step2_archive_var.set(self.config_manager.get('step2_archive_folder'))
            self.step2_related_var.set(self.config_manager.get('step2_related_party_file'))
            self.step3_archive_var.set(self.config_manager.get('step3_archive_folder'))
            self.log("✓ 配置已加载")
        else:
            self.log("未找到配置文件")
    
    # ========== 执行方法 ==========
    
    def run_step1(self):
        config_file = self.step1_config_var.get()
        report_folder = self.step1_report_var.get()
        raw_balance = self.step1_raw_balance_var.get()
        output_folder = self.step1_output_var.get()
        
        if not all([config_file, report_folder, raw_balance]):
            messagebox.showerror("错误", "请填写步骤1的所有必需项")
            return
        
        if not output_folder:
            output_folder = str(Path(report_folder) / "清洗后")
            self.step1_output_var.set(output_folder)
        
        self.log("=" * 50)
        self.log("步骤1: 报表取数 + 清洗 + 核对")
        
        try:
            import sys
            sys.path.insert(0, str(Path(__file__).parent.parent.parent))
            from 报表取数与核对.scripts.report_gui import ReportCheckApp
            
            report_window = tk.Toplevel(self.root)
            report_window.title("报表取数与核对 - 步骤1")
            report_window.geometry("850x700")
            
            ReportCheckApp(report_window)
            self.log("✓ 已打开报表取数窗口")
            
        except Exception as e:
            messagebox.showerror("错误", f"启动失败: {str(e)}")
    
    def run_step2(self):
        if not all([self.step2_cleaned_var.get(), self.step2_mapping_var.get(), self.step2_archive_var.get()]):
            messagebox.showerror("错误", "请填写步骤2的所有必需项")
            return
        self.log("步骤2: 搬运底稿数据")
        messagebox.showinfo("提示", "步骤2功能开发中")
    
    def run_step3(self):
        if not self.step3_archive_var.get():
            messagebox.showerror("错误", "请选择已搬运底稿文件夹")
            return
        self.log("步骤3: 账龄分析")
        messagebox.showinfo("提示", "步骤3功能开发中")
    
    # ========== 帮助方法 ==========
    
    def show_step1_help(self):
        help_text = """步骤1: 报表取数与核对 + 余额表清洗

【输入】
1. 基础取数原则表 - 配置各公司报表取数规则
2. 各公司报表文件夹 - 存放各公司报表的根文件夹
3. 原始科目余额表 - 需要清洗的原始余额表
4. 清洗后输出目录 - 可选，默认在报表文件夹下创建"清洗后"

【基础取数原则表格式】
公司名称 | 报表路径 | 报表文件名 | 工作表名称 | 数据起始行 | 数据起始列

【输出】
• 清洗后的科目余额表
• 核对结果报告"""
        messagebox.showinfo("步骤1 说明", help_text)
    
    def show_step2_help(self):
        help_text = """步骤2: 搬运底稿数据

【输入】
1. 清洗后余额表目录 - 步骤1的输出
2. 对照表文件 - 科目编码对照表
3. 底稿文件夹 - 需要填充的底稿
4. 关联方清单(可选)

【输出】
• 填充数据后的底稿文件"""
        messagebox.showinfo("步骤2 说明", help_text)
    
    def show_step3_help(self):
        help_text = """步骤3: 底稿自动化

【当前功能】
• 账龄分析 - FIFO方法计算往来科目账龄

【输入】
1. 已搬运底稿文件夹 - 步骤2的输出

【计划功能】
• 自动抽凭
• 异常检测"""
        messagebox.showinfo("步骤3 说明", help_text)


def run_toolkit_gui():
    root = tk.Tk()
    app = ToolkitGUI(root)
    root.mainloop()


if __name__ == "__main__":
    run_toolkit_gui()
