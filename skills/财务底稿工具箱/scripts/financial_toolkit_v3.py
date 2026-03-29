# -*- coding: utf-8 -*-
"""
财务底稿工具箱 v3.0 - 清晰数据流向设计

数据流向：
步骤1: 报表取数与核对 + 余额表清洗
   ├── 输入: 各公司报表文件夹 + 原始科目余额表
   ├── 处理: 取数、清洗、核对
   └── 输出: 清洗后余额表(自动保存到指定目录)
   
步骤2: 搬运底稿数据
   ├── 输入: 步骤1的清洗后余额表 + 对照表 + 底稿文件夹
   ├── 处理: 匹配、筛选、搬运
   └── 输出: 填充后的底稿
   
步骤3: 底稿自动化
   ├── 输入: 步骤2处理后的底稿
   ├── 处理: 账龄分析等
   └── 输出: 自动化处理后的底稿
"""
import json
import logging
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path
from datetime import datetime
import threading

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class ConfigManager:
    """配置管理器"""
    CONFIG_FILE = Path.home() / '.kimi' / 'financial_toolkit_config.json'
    
    def __init__(self):
        self.config = {
            # 步骤1: 报表取数与核对 + 清洗
            'step1_report_folder': '',      # 各公司报表存放文件夹
            'step1_raw_balance_file': '',   # 原始科目余额表
            'step1_output_folder': '',      # 清洗后输出目录
            
            # 步骤2: 搬运底稿
            'step2_cleaned_balance_folder': '',  # 清洗后余额表目录
            'step2_mapping_file': '',       # 对照表
            'step2_archive_folder': '',     # 底稿文件夹
            'step2_related_party_file': '', # 关联方清单
            
            # 步骤3: 底稿自动化
            'step3_archive_folder': '',     # 已搬运的底稿文件夹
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


class ToolkitGUI:
    """财务底稿工具箱 GUI - v3.0"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("财务底稿工具箱 v3.0")
        self.root.geometry("1000x900")
        self.root.minsize(950, 850)
        self.root.attributes('-topmost', True)
        
        self.config_manager = ConfigManager()
        
        # 颜色主题
        self.colors = {
            'primary': '#2196F3',
            'success': '#4CAF50',
            'warning': '#FF9800',
            'danger': '#f44336',
            'bg': '#f5f5f5',
            'step1': '#E3F2FD',
            'step2': '#E8F5E9',
            'step3': '#FFF3E0',
            'arrow': '#9E9E9E',
        }
        
        self.center_window()
        self.setup_ui()
        self.load_config()
    
    def center_window(self):
        self.root.update_idletasks()
        width = 1000
        height = 900
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def setup_ui(self):
        """设置UI界面"""
        # 主容器带滚动条
        main_canvas = tk.Canvas(self.root, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.root, orient="vertical", command=main_canvas.yview)
        scroll_frame = ttk.Frame(main_canvas)
        
        scroll_frame.bind("<Configure>", lambda e: main_canvas.configure(scrollregion=main_canvas.bbox("all")))
        main_canvas.create_window((0, 0), window=scroll_frame, anchor="nw", width=980)
        main_canvas.configure(yscrollcommand=scrollbar.set)
        
        main_canvas.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        scrollbar.pack(side="right", fill="y")
        
        # 标题
        self.create_title(scroll_frame)
        
        # 数据流向说明图
        self.create_flow_diagram(scroll_frame)
        
        # 三个步骤区域
        self.setup_step1(scroll_frame)
        self.add_arrow(scroll_frame, "步骤1输出 → 步骤2输入")
        self.setup_step2(scroll_frame)
        self.add_arrow(scroll_frame, "步骤2输出 → 步骤3输入")
        self.setup_step3(scroll_frame)
        
        # 日志区域
        self.setup_log_area(scroll_frame)
        
        # 底部状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, padding=5)
        status_bar.pack(side='bottom', fill='x')
    
    def create_title(self, parent):
        """创建标题"""
        title_frame = ttk.Frame(parent)
        title_frame.pack(fill='x', pady=(0, 10))
        
        ttk.Label(title_frame, text="📊 财务底稿工具箱", 
                 font=('微软雅黑', 20, 'bold'),
                 foreground=self.colors['primary']).pack()
        ttk.Label(title_frame, text="三步完成底稿自动化：取数核对 → 搬运数据 → 自动化处理",
                 font=('微软雅黑', 10), foreground='gray').pack()
    
    def create_flow_diagram(self, parent):
        """创建数据流向图"""
        flow_frame = ttk.LabelFrame(parent, text="数据流向", padding=10)
        flow_frame.pack(fill='x', pady=10)
        
        flow_text = """
        📁 各公司报表文件夹        📄 原始科目余额表
                  ↓                           ↓
                  └──────────┬────────────────┘
                             ↓
                    ┌─────────────────┐
                    │   步骤1: 报表   │  ← 取数、清洗、核对
                    │   取数与核对    │
                    └────────┬────────┘
                             ↓
                    📁 清洗后余额表输出目录
                             ↓
                    ┌─────────────────┐
                    │   步骤2: 搬运   │  ← 匹配对照表、搬运数据
                    │   底稿数据      │
                    └────────┬────────┘
                             ↓
                    📁 已填充数据的底稿
                             ↓
                    ┌─────────────────┐
                    │   步骤3: 底稿   │  ← 账龄分析
                    │   自动化        │
                    └────────┬────────┘
                             ↓
                    ✅ 自动化处理完成的底稿
        """
        
        flow_label = ttk.Label(flow_frame, text=flow_text, 
                              font=('Consolas', 9), 
                              justify='left',
                              foreground='#555')
        flow_label.pack()
    
    def add_arrow(self, parent, text):
        """添加步骤间箭头"""
        arrow_frame = ttk.Frame(parent)
        arrow_frame.pack(fill='x', pady=5, padx=20)
        
        ttk.Label(arrow_frame, text=text, 
                 font=('微软雅黑', 9, 'bold'),
                 foreground=self.colors['arrow'],
                 background='#f0f0f0',
                 padding=5).pack(fill='x')
    
    def setup_step1(self, parent):
        """步骤1: 报表取数与核对 + 余额表清洗"""
        step_frame = tk.LabelFrame(parent, text=" 步骤1: 报表取数与核对 + 余额表清洗 ",
                                    bg=self.colors['step1'], padx=15, pady=15)
        step_frame.pack(fill='x', pady=10)
        
        # 说明
        desc = ttk.Label(step_frame, text="📋 从各公司报表取数，清洗原始余额表，并核对数据一致性",
                        font=('微软雅黑', 9), foreground='#333')
        desc.pack(anchor='w', pady=(0, 10))
        
        # 输入区域
        input_frame = ttk.LabelFrame(step_frame, text="输入", padding=10)
        input_frame.pack(fill='x', pady=5)
        
        # 各公司报表文件夹
        row1 = ttk.Frame(input_frame)
        row1.pack(fill='x', pady=3)
        ttk.Label(row1, text="各公司报表文件夹:", width=18).pack(side='left')
        self.step1_report_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.step1_report_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row1, text="浏览", width=8,
                  command=lambda: self.browse_folder(self.step1_report_var, "选择各公司报表存放文件夹")).pack(side='left')
        
        # 原始科目余额表
        row2 = ttk.Frame(input_frame)
        row2.pack(fill='x', pady=3)
        ttk.Label(row2, text="原始科目余额表:", width=18).pack(side='left')
        self.step1_raw_balance_var = tk.StringVar()
        ttk.Entry(row2, textvariable=self.step1_raw_balance_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row2, text="浏览", width=8,
                  command=lambda: self.browse_file(self.step1_raw_balance_var, "选择原始科目余额表")).pack(side='left')
        
        # 输出区域
        output_frame = ttk.LabelFrame(step_frame, text="输出", padding=10)
        output_frame.pack(fill='x', pady=5)
        
        row3 = ttk.Frame(output_frame)
        row3.pack(fill='x', pady=3)
        ttk.Label(row3, text="清洗后输出目录:", width=18).pack(side='left')
        self.step1_output_var = tk.StringVar()
        ttk.Entry(row3, textvariable=self.step1_output_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row3, text="浏览", width=8,
                  command=lambda: self.browse_folder(self.step1_output_var, "选择清洗后输出目录")).pack(side='left')
        ttk.Label(row3, text="(默认: 报表文件夹/清洗后)", foreground='gray').pack(side='left', padx=5)
        
        # 执行按钮
        btn_frame = ttk.Frame(step_frame)
        btn_frame.pack(fill='x', pady=10)
        
        tk.Button(btn_frame, text="🔍 执行步骤1: 取数+清洗+核对",
                 bg=self.colors['primary'], fg='white',
                 font=('微软雅黑', 11, 'bold'), height=2,
                 command=self.run_step1).pack(side='left', padx=5)
        
        ttk.Button(btn_frame, text="📖 使用说明", command=self.show_step1_help).pack(side='left', padx=5)
    
    def setup_step2(self, parent):
        """步骤2: 搬运底稿数据"""
        step_frame = tk.LabelFrame(parent, text=" 步骤2: 搬运底稿数据 ",
                                    bg=self.colors['step2'], padx=15, pady=15)
        step_frame.pack(fill='x', pady=10)
        
        desc = ttk.Label(step_frame, text="🚚 将清洗后的余额表数据搬运到对应底稿文件中",
                        font=('微软雅黑', 9), foreground='#333')
        desc.pack(anchor='w', pady=(0, 10))
        
        # 输入区域
        input_frame = ttk.LabelFrame(step_frame, text="输入 (使用步骤1的输出)", padding=10)
        input_frame.pack(fill='x', pady=5)
        
        # 清洗后余额表目录
        row1 = ttk.Frame(input_frame)
        row1.pack(fill='x', pady=3)
        ttk.Label(row1, text="清洗后余额表目录:", width=18).pack(side='left')
        self.step2_cleaned_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.step2_cleaned_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row1, text="浏览", width=8,
                  command=lambda: self.browse_folder(self.step2_cleaned_var, "选择清洗后余额表目录")).pack(side='left')
        ttk.Button(row1, text="自动获取", width=10,
                  command=self.auto_get_step1_output).pack(side='left', padx=5)
        
        # 对照表
        row2 = ttk.Frame(input_frame)
        row2.pack(fill='x', pady=3)
        ttk.Label(row2, text="对照表文件:", width=18).pack(side='left')
        self.step2_mapping_var = tk.StringVar()
        ttk.Entry(row2, textvariable=self.step2_mapping_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row2, text="浏览", width=8,
                  command=lambda: self.browse_file(self.step2_mapping_var, "选择对照表")).pack(side='left')
        
        # 底稿文件夹
        row3 = ttk.Frame(input_frame)
        row3.pack(fill='x', pady=3)
        ttk.Label(row3, text="底稿文件夹:", width=18).pack(side='left')
        self.step2_archive_var = tk.StringVar()
        ttk.Entry(row3, textvariable=self.step2_archive_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row3, text="浏览", width=8,
                  command=lambda: self.browse_folder(self.step2_archive_var, "选择底稿文件夹")).pack(side='left')
        
        # 关联方清单（可选）
        row4 = ttk.Frame(input_frame)
        row4.pack(fill='x', pady=3)
        ttk.Label(row4, text="关联方清单:", width=18).pack(side='left')
        self.step2_related_var = tk.StringVar()
        ttk.Entry(row4, textvariable=self.step2_related_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row4, text="浏览", width=8,
                  command=lambda: self.browse_file(self.step2_related_var, "选择关联方清单")).pack(side='left')
        ttk.Label(row4, text="(可选)", foreground='gray').pack(side='left', padx=5)
        
        # 执行按钮
        btn_frame = ttk.Frame(step_frame)
        btn_frame.pack(fill='x', pady=10)
        
        tk.Button(btn_frame, text="🚚 执行步骤2: 搬运底稿数据",
                 bg=self.colors['success'], fg='white',
                 font=('微软雅黑', 11, 'bold'), height=2,
                 command=self.run_step2).pack(side='left', padx=5)
        
        ttk.Button(btn_frame, text="📖 使用说明", command=self.show_step2_help).pack(side='left', padx=5)
    
    def setup_step3(self, parent):
        """步骤3: 底稿自动化"""
        step_frame = tk.LabelFrame(parent, text=" 步骤3: 底稿自动化 ",
                                    bg=self.colors['step3'], padx=15, pady=15)
        step_frame.pack(fill='x', pady=10)
        
        desc = ttk.Label(step_frame, text="⚡ 对搬运后的底稿进行自动化处理（账龄分析等）",
                        font=('微软雅黑', 9), foreground='#333')
        desc.pack(anchor='w', pady=(0, 10))
        
        # 输入区域
        input_frame = ttk.LabelFrame(step_frame, text="输入 (使用步骤2的输出)", padding=10)
        input_frame.pack(fill='x', pady=5)
        
        # 功能选择
        func_frame = ttk.Frame(input_frame)
        func_frame.pack(fill='x', pady=3)
        ttk.Label(func_frame, text="选择功能:").pack(side='left')
        self.step3_func_var = tk.StringVar(value="aging")
        ttk.Radiobutton(func_frame, text="账龄分析", variable=self.step3_func_var, value="aging").pack(side='left', padx=10)
        ttk.Radiobutton(func_frame, text="(更多功能开发中...)", variable=self.step3_func_var, value="other", state='disabled').pack(side='left')
        
        # 已搬运底稿文件夹
        row1 = ttk.Frame(input_frame)
        row1.pack(fill='x', pady=3)
        ttk.Label(row1, text="已搬运底稿文件夹:", width=18).pack(side='left')
        self.step3_archive_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.step3_archive_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row1, text="浏览", width=8,
                  command=lambda: self.browse_folder(self.step3_archive_var, "选择已搬运底稿文件夹")).pack(side='left')
        ttk.Button(row1, text="自动获取", width=10,
                  command=self.auto_get_step2_output).pack(side='left', padx=5)
        
        # 执行按钮
        btn_frame = ttk.Frame(step_frame)
        btn_frame.pack(fill='x', pady=10)
        
        tk.Button(btn_frame, text="⚡ 执行步骤3: 账龄分析",
                 bg=self.colors['warning'], fg='white',
                 font=('微软雅黑', 11, 'bold'), height=2,
                 command=self.run_step3).pack(side='left', padx=5)
        
        ttk.Button(btn_frame, text="📖 使用说明", command=self.show_step3_help).pack(side='left', padx=5)
    
    def setup_log_area(self, parent):
        """日志区域"""
        log_frame = ttk.LabelFrame(parent, text="处理日志", padding=10)
        log_frame.pack(fill='both', expand=True, pady=10)
        
        # 按钮区域
        btn_frame = ttk.Frame(log_frame)
        btn_frame.pack(fill='x', pady=(0, 5))
        
        ttk.Button(btn_frame, text="💾 保存配置", command=self.save_config).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="📂 加载配置", command=self.load_config).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="🗑️ 清空日志", command=self.clear_log).pack(side='left', padx=2)
        
        self.topmost_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(btn_frame, text="窗口置顶", variable=self.topmost_var,
                       command=self.toggle_topmost).pack(side='right', padx=5)
        
        # 日志文本
        self.log_text = scrolledtext.ScrolledText(log_frame, height=12,
                                                  font=('Consolas', 9),
                                                  wrap=tk.WORD)
        self.log_text.pack(fill='both', expand=True)
    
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
        """自动获取步骤1的输出目录"""
        output = self.step1_output_var.get()
        if output:
            self.step2_cleaned_var.set(output)
            self.log(f"已自动设置: {output}")
        else:
            messagebox.showwarning("提示", "请先完成步骤1或手动选择目录")
    
    def auto_get_step2_output(self):
        """自动获取步骤2的输出（即底稿文件夹）"""
        archive = self.step2_archive_var.get()
        if archive:
            self.step3_archive_var.set(archive)
            self.log(f"已自动设置: {archive}")
        else:
            messagebox.showwarning("提示", "请先完成步骤2或手动选择目录")
    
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
        """执行步骤1"""
        report_folder = self.step1_report_var.get()
        raw_balance = self.step1_raw_balance_var.get()
        output_folder = self.step1_output_var.get()
        
        if not report_folder or not raw_balance:
            messagebox.showerror("错误", "请选择各公司报表文件夹和原始科目余额表")
            return
        
        # 设置默认输出目录
        if not output_folder:
            output_folder = str(Path(report_folder) / "清洗后")
            self.step1_output_var.set(output_folder)
        
        self.log("=" * 60)
        self.log("步骤1: 报表取数 + 余额表清洗 + 核对")
        self.log("=" * 60)
        
        # 打开报表取数窗口
        try:
            import sys
            sys.path.insert(0, str(Path(__file__).parent.parent.parent))
            from 报表取数与核对.scripts.report_gui import ReportCheckApp
            
            report_window = tk.Toplevel(self.root)
            report_window.title("报表取数与核对 - 步骤1")
            report_window.geometry("850x700")
            
            app = ReportCheckApp(report_window)
            # 预填充路径（如果报表取数模块支持）
            
            self.log("✓ 已打开报表取数窗口")
            self.status_var.set("步骤1窗口已打开")
            
        except Exception as e:
            messagebox.showerror("错误", f"启动失败: {str(e)}")
            self.log(f"✗ 启动失败: {str(e)}")
    
    def run_step2(self):
        """执行步骤2"""
        cleaned_folder = self.step2_cleaned_var.get()
        mapping_file = self.step2_mapping_var.get()
        archive_folder = self.step2_archive_var.get()
        
        if not all([cleaned_folder, mapping_file, archive_folder]):
            messagebox.showerror("错误", "请填写所有必需路径")
            return
        
        self.log("=" * 60)
        self.log("步骤2: 搬运底稿数据")
        self.log("=" * 60)
        messagebox.showinfo("提示", "步骤2功能正在集成中")
    
    def run_step3(self):
        """执行步骤3"""
        archive_folder = self.step3_archive_var.get()
        
        if not archive_folder:
            messagebox.showerror("错误", "请选择已搬运底稿文件夹")
            return
        
        self.log("=" * 60)
        self.log("步骤3: 账龄分析")
        self.log("=" * 60)
        messagebox.showinfo("提示", "步骤3功能正在集成中")
    
    # ========== 帮助方法 ==========
    
    def show_step1_help(self):
        help_text = """步骤1: 报表取数与核对 + 余额表清洗

【输入】
1. 各公司报表文件夹 - 存放各公司财务报表的文件夹
2. 原始科目余额表 - 需要清洗的原始余额表

【处理】
• 从各公司报表提取数据
• 清洗原始科目余额表（列名规范化、对照表匹配等）
• 报表数据与余额表核对

【输出】
• 清洗后的科目余额表（保存到输出目录）
• 核对结果报告

【数据流向】
清洗后的余额表 → 步骤2使用"""
        messagebox.showinfo("步骤1 使用说明", help_text)
    
    def show_step2_help(self):
        help_text = """步骤2: 搬运底稿数据

【输入】
1. 清洗后余额表目录 - 步骤1的输出目录
2. 对照表文件 - 科目编码对照表
3. 底稿文件夹 - 需要填充数据的底稿
4. 关联方清单(可选) - 用于关联方匹配

【处理】
• 读取清洗后的余额表
• 匹配对照表
• 筛选往来科目数据
• 搬运到底稿文件

【输出】
• 填充数据后的底稿文件
• 搬运清单报告

【数据流向】
已搬运的底稿 → 步骤3使用"""
        messagebox.showinfo("步骤2 使用说明", help_text)
    
    def show_step3_help(self):
        help_text = """步骤3: 底稿自动化

【输入】
1. 已搬运底稿文件夹 - 步骤2处理后的底稿

【当前功能】
• 账龄分析：使用FIFO方法计算往来科目账龄
  - 资产类：6档账龄
  - 负债类：4档账龄

【计划功能】
• 自动抽凭
• 异常检测
• 数据分析

【输出】
• 账龄分析完成的底稿"""
        messagebox.showinfo("步骤3 使用说明", help_text)


def run_toolkit_gui():
    root = tk.Tk()
    app = ToolkitGUI(root)
    root.mainloop()


if __name__ == "__main__":
    run_toolkit_gui()
