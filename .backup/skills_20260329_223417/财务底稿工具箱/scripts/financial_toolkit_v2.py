# -*- coding: utf-8 -*-
"""
财务底稿工具箱 v2.0 - 三步流程设计
步骤1: 报表取数与核对
步骤2: 搬运底稿数据
步骤3: 底稿自动化(账龄分析)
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

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class ConfigManager:
    """配置管理器"""
    CONFIG_FILE = Path.home() / '.kimi' / 'financial_toolkit_config.json'
    
    def __init__(self):
        self.config = {
            # 步骤1: 报表取数
            'step1_config_file': '',
            'step1_balance_file': '',
            # 步骤2: 搬运底稿
            'step2_balance_folder': '',
            'step2_mapping_file': '',
            'step2_archive_folder': '',
            'step2_related_party_file': '',
            # 步骤3: 账龄分析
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


class ToolkitGUI:
    """财务底稿工具箱 GUI - v2.0 三步流程"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("财务底稿工具箱 v2.0")
        self.root.geometry("950x850")
        self.root.minsize(900, 800)
        self.root.attributes('-topmost', True)
        
        # 配置管理
        self.config_manager = ConfigManager()
        
        # 颜色主题
        self.colors = {
            'primary': '#2196F3',
            'success': '#4CAF50',
            'warning': '#FF9800',
            'danger': '#f44336',
            'step1': '#E3F2FD',
            'step2': '#E8F5E9',
            'step3': '#FFF3E0',
        }
        
        self.center_window()
        self.setup_styles()
        self.setup_ui()
        self.load_config()
        
        # 线程池
        self.executor = ThreadPoolExecutor(max_workers=1)
    
    def center_window(self):
        self.root.update_idletasks()
        width = 950
        height = 850
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def setup_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        
        # 步骤标题样式
        style.configure('Step1.TLabelframe', background=self.colors['step1'])
        style.configure('Step2.TLabelframe', background=self.colors['step2'])
        style.configure('Step3.TLabelframe', background=self.colors['step3'])
    
    def setup_ui(self):
        """设置UI界面 - 三步流程"""
        # 主容器
        main_container = ttk.Frame(self.root, padding="10")
        main_container.pack(fill='both', expand=True)
        
        # 标题
        title_frame = ttk.Frame(main_container)
        title_frame.pack(fill='x', pady=(0, 15))
        
        ttk.Label(title_frame, text="📊 财务底稿工具箱", 
                 font=('微软雅黑', 18, 'bold'),
                 foreground=self.colors['primary']).pack()
        ttk.Label(title_frame, text="三步完成底稿自动化处理",
                 font=('微软雅黑', 10), foreground='gray').pack()
        
        # 创建Canvas实现滚动
        canvas = tk.Canvas(main_container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(main_container, orient="vertical", command=canvas.yview)
        scroll_frame = ttk.Frame(canvas)
        
        scroll_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scroll_frame, anchor="nw", width=910)
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # 步骤1: 报表取数与核对
        self.setup_step1(scroll_frame)
        
        # 步骤2: 搬运底稿数据
        self.setup_step2(scroll_frame)
        
        # 步骤3: 底稿自动化
        self.setup_step3(scroll_frame)
        
        # 日志区域
        self.setup_log_area(scroll_frame)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # 底部状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, 
                              relief=tk.SUNKEN, padding=5)
        status_bar.pack(side='bottom', fill='x')
    
    def setup_step1(self, parent):
        """步骤1: 报表取数与核对"""
        step_frame = ttk.LabelFrame(parent, text="步骤1: 报表取数与核对", 
                                   padding=15)
        step_frame.pack(fill='x', pady=10, padx=5)
        
        # 说明
        ttk.Label(step_frame, text="从各公司财务报表取数并与科目余额表核对",
                 font=('微软雅黑', 9), foreground='gray').pack(anchor='w', pady=(0, 10))
        
        # 配置表
        row1 = ttk.Frame(step_frame)
        row1.pack(fill='x', pady=5)
        ttk.Label(row1, text="基础配置表:", width=15).pack(side='left')
        self.step1_config_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.step1_config_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row1, text="浏览", command=lambda: self.browse_file(self.step1_config_var, "选择基础配置表")).pack(side='left')
        ttk.Label(row1, text="📋 各公司报表路径配置", foreground='gray').pack(side='left', padx=10)
        
        # 余额表
        row2 = ttk.Frame(step_frame)
        row2.pack(fill='x', pady=5)
        ttk.Label(row2, text="科目余额表:", width=15).pack(side='left')
        self.step1_balance_var = tk.StringVar()
        ttk.Entry(row2, textvariable=self.step1_balance_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row2, text="浏览", command=lambda: self.browse_file(self.step1_balance_var, "选择科目余额表")).pack(side='left')
        ttk.Label(row2, text="📊 清洗后的余额表", foreground='gray').pack(side='left', padx=10)
        
        # 执行按钮
        btn_frame = ttk.Frame(step_frame)
        btn_frame.pack(fill='x', pady=10)
        
        tk.Button(btn_frame, text="🔍 执行报表取数与核对",
                 bg=self.colors['primary'], fg='white',
                 font=('微软雅黑', 11), height=2,
                 command=self.run_step1).pack(side='left', padx=5)
        
        ttk.Button(btn_frame, text="📖 使用说明",
                  command=self.show_step1_help).pack(side='left', padx=5)
    
    def setup_step2(self, parent):
        """步骤2: 搬运底稿数据"""
        step_frame = ttk.LabelFrame(parent, text="步骤2: 搬运底稿数据",
                                   padding=15)
        step_frame.pack(fill='x', pady=10, padx=5)
        
        ttk.Label(step_frame, text="将科目余额表数据搬运到对应底稿文件中",
                 font=('微软雅黑', 9), foreground='gray').pack(anchor='w', pady=(0, 10))
        
        # 余额表文件夹
        row1 = ttk.Frame(step_frame)
        row1.pack(fill='x', pady=5)
        ttk.Label(row1, text="余额表文件夹:", width=15).pack(side='left')
        self.step2_balance_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.step2_balance_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row1, text="浏览", command=lambda: self.browse_folder(self.step2_balance_var, "选择余额表文件夹")).pack(side='left')
        
        # 对照表
        row2 = ttk.Frame(step_frame)
        row2.pack(fill='x', pady=5)
        ttk.Label(row2, text="对照表文件:", width=15).pack(side='left')
        self.step2_mapping_var = tk.StringVar()
        ttk.Entry(row2, textvariable=self.step2_mapping_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row2, text="浏览", command=lambda: self.browse_file(self.step2_mapping_var, "选择对照表")).pack(side='left')
        
        # 底稿文件夹
        row3 = ttk.Frame(step_frame)
        row3.pack(fill='x', pady=5)
        ttk.Label(row3, text="底稿文件夹:", width=15).pack(side='left')
        self.step2_archive_var = tk.StringVar()
        ttk.Entry(row3, textvariable=self.step2_archive_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row3, text="浏览", command=lambda: self.browse_folder(self.step2_archive_var, "选择底稿文件夹")).pack(side='left')
        
        # 关联方清单（可选）
        row4 = ttk.Frame(step_frame)
        row4.pack(fill='x', pady=5)
        ttk.Label(row4, text="关联方清单:", width=15).pack(side='left')
        self.step2_related_var = tk.StringVar()
        ttk.Entry(row4, textvariable=self.step2_related_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row4, text="浏览", command=lambda: self.browse_file(self.step2_related_var, "选择关联方清单")).pack(side='left')
        ttk.Label(row4, text="(可选)", foreground='gray').pack(side='left', padx=5)
        
        # 执行按钮
        btn_frame = ttk.Frame(step_frame)
        btn_frame.pack(fill='x', pady=10)
        
        tk.Button(btn_frame, text="🚚 执行搬运底稿数据",
                 bg=self.colors['success'], fg='white',
                 font=('微软雅黑', 11), height=2,
                 command=self.run_step2).pack(side='left', padx=5)
        
        ttk.Button(btn_frame, text="📖 使用说明",
                  command=self.show_step2_help).pack(side='left', padx=5)
    
    def setup_step3(self, parent):
        """步骤3: 底稿自动化"""
        step_frame = ttk.LabelFrame(parent, text="步骤3: 底稿自动化",
                                   padding=15)
        step_frame.pack(fill='x', pady=10, padx=5)
        
        ttk.Label(step_frame, text="底稿自动化处理（目前支持账龄分析）",
                 font=('微软雅黑', 9), foreground='gray').pack(anchor='w', pady=(0, 10))
        
        # 功能选择
        func_frame = ttk.Frame(step_frame)
        func_frame.pack(fill='x', pady=5)
        
        ttk.Label(func_frame, text="选择功能:").pack(side='left')
        self.step3_func_var = tk.StringVar(value="aging")
        ttk.Radiobutton(func_frame, text="账龄分析",
                       variable=self.step3_func_var, value="aging").pack(side='left', padx=10)
        ttk.Radiobutton(func_frame, text="(更多功能开发中...)",
                       variable=self.step3_func_var, value="other", state='disabled').pack(side='left')
        
        # 底稿文件夹
        row1 = ttk.Frame(step_frame)
        row1.pack(fill='x', pady=5)
        ttk.Label(row1, text="底稿文件夹:", width=15).pack(side='left')
        self.step3_archive_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.step3_archive_var).pack(side='left', fill='x', expand=True, padx=5)
        ttk.Button(row1, text="浏览", command=lambda: self.browse_folder(self.step3_archive_var, "选择底稿文件夹")).pack(side='left')
        ttk.Label(row1, text="📁 已搬运数据的底稿文件夹", foreground='gray').pack(side='left', padx=10)
        
        # 执行按钮
        btn_frame = ttk.Frame(step_frame)
        btn_frame.pack(fill='x', pady=10)
        
        tk.Button(btn_frame, text="⚡ 执行账龄分析",
                 bg=self.colors['warning'], fg='white',
                 font=('微软雅黑', 11), height=2,
                 command=self.run_step3).pack(side='left', padx=5)
        
        ttk.Button(btn_frame, text="📖 使用说明",
                  command=self.show_step3_help).pack(side='left', padx=5)
    
    def setup_log_area(self, parent):
        """日志区域"""
        log_frame = ttk.LabelFrame(parent, text="处理日志", padding=10)
        log_frame.pack(fill='both', expand=True, pady=10, padx=5)
        
        # 按钮区域
        btn_frame = ttk.Frame(log_frame)
        btn_frame.pack(fill='x', pady=(0, 5))
        
        ttk.Button(btn_frame, text="💾 保存配置",
                  command=self.save_config).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="📂 加载配置",
                  command=self.load_config).pack(side='left', padx=2)
        ttk.Button(btn_frame, text="🗑️ 清空日志",
                  command=self.clear_log).pack(side='left', padx=2)
        
        # 置顶开关
        self.topmost_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(btn_frame, text="窗口置顶",
                       variable=self.topmost_var,
                       command=self.toggle_topmost).pack(side='right', padx=5)
        
        # 日志文本
        self.log_text = scrolledtext.ScrolledText(log_frame, height=10,
                                                  font=('Consolas', 9),
                                                  wrap=tk.WORD)
        self.log_text.pack(fill='both', expand=True)
    
    # ========== 工具方法 ==========
    
    def browse_file(self, var, title):
        file = filedialog.askopenfilename(title=title,
                                         filetypes=[("Excel文件", "*.xlsx *.xls")])
        if file:
            var.set(file)
            self.log(f"已选择: {file}")
    
    def browse_folder(self, var, title):
        folder = filedialog.askdirectory(title=title)
        if folder:
            var.set(folder)
            self.log(f"已选择: {folder}")
    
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
        self.config_manager.set('step1_balance_file', self.step1_balance_var.get())
        self.config_manager.set('step2_balance_folder', self.step2_balance_var.get())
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
            self.step1_balance_var.set(self.config_manager.get('step1_balance_file'))
            self.step2_balance_var.set(self.config_manager.get('step2_balance_folder'))
            self.step2_mapping_var.set(self.config_manager.get('step2_mapping_file'))
            self.step2_archive_var.set(self.config_manager.get('step2_archive_folder'))
            self.step2_related_var.set(self.config_manager.get('step2_related_party_file'))
            self.step3_archive_var.set(self.config_manager.get('step3_archive_folder'))
            self.log("✓ 配置已加载")
        else:
            self.log("未找到配置文件")
    
    # ========== 执行方法 ==========
    
    def run_step1(self):
        """执行步骤1: 报表取数与核对"""
        config_file = self.step1_config_var.get()
        balance_file = self.step1_balance_var.get()
        
        if not config_file or not balance_file:
            messagebox.showerror("错误", "请先选择基础配置表和科目余额表")
            return
        
        self.log("=" * 50)
        self.log("步骤1: 开始报表取数与核对...")
        self.status_var.set("步骤1执行中...")
        
        # 在新窗口中运行报表取数模块
        try:
            import sys
            skills_dir = Path(__file__).parent.parent.parent
            sys.path.insert(0, str(skills_dir))
            
            from 报表取数与核对.scripts.report_gui import ReportCheckApp
            
            report_window = tk.Toplevel(self.root)
            report_window.title("报表取数与核对")
            report_window.geometry("850x700")
            
            # 预填充路径
            app = ReportCheckApp(report_window)
            app.config_var.set(config_file)
            app.balance_var.set(balance_file)
            
            self.log("✓ 已打开报表取数窗口")
            self.status_var.set("步骤1窗口已打开")
            
        except Exception as e:
            self.log(f"✗ 启动失败: {str(e)}")
            messagebox.showerror("错误", f"启动失败:\n{str(e)}")
            self.status_var.set("步骤1启动失败")
    
    def run_step2(self):
        """执行步骤2: 搬运底稿数据"""
        balance_folder = self.step2_balance_var.get()
        mapping_file = self.step2_mapping_var.get()
        archive_folder = self.step2_archive_var.get()
        
        if not all([balance_folder, mapping_file, archive_folder]):
            messagebox.showerror("错误", "请先填写所有必需路径")
            return
        
        self.log("=" * 50)
        self.log("步骤2: 开始搬运底稿数据...")
        self.status_var.set("步骤2执行中...")
        
        # TODO: 调用搬运功能
        self.log("(功能开发中...)")
        messagebox.showinfo("提示", "步骤2功能正在集成中，请稍后使用")
    
    def run_step3(self):
        """执行步骤3: 底稿自动化"""
        archive_folder = self.step3_archive_var.get()
        
        if not archive_folder:
            messagebox.showerror("错误", "请先选择底稿文件夹")
            return
        
        self.log("=" * 50)
        self.log("步骤3: 开始账龄分析...")
        self.status_var.set("步骤3执行中...")
        
        # TODO: 调用账龄分析功能
        self.log("(功能开发中...)")
        messagebox.showinfo("提示", "步骤3功能正在集成中，请稍后使用")
    
    # ========== 帮助方法 ==========
    
    def show_step1_help(self):
        help_text = """步骤1: 报表取数与核对

【功能说明】
从各公司财务报表中提取数据，并与科目余额表进行自动核对

【输入文件】
1. 基础配置表 - Excel格式，包含各公司报表路径配置
   列名：公司名称 | 报表路径 | 报表文件名 | 工作表名称 | 数据起始行 | 数据起始列

2. 科目余额表 - 清洗后的余额表文件

【输出结果】
- 核对结果Excel（标记一致/有差异）
- 差异统计报告
"""
        messagebox.showinfo("步骤1使用说明", help_text)
    
    def show_step2_help(self):
        help_text = """步骤2: 搬运底稿数据

【功能说明】
将清洗后的科目余额表数据搬运到对应底稿文件中

【输入文件】
1. 余额表文件夹 - 包含清洗后余额表的文件夹
2. 对照表文件 - 科目编码对照表
3. 底稿文件夹 - 目标底稿文件所在文件夹
4. 关联方清单(可选) - 用于匹配关联方性质

【输出结果】
- 填充数据后的底稿文件
- 搬运清单报告
"""
        messagebox.showinfo("步骤2使用说明", help_text)
    
    def show_step3_help(self):
        help_text = """步骤3: 底稿自动化

【功能说明】
对底稿进行自动化处理（目前支持账龄分析）

【输入文件】
1. 底稿文件夹 - 已搬运数据的底稿文件夹

【当前功能】
- 账龄分析：使用FIFO方法计算往来科目账龄分布
  · 资产类：6档账龄（1年内、1-2年、2-3年、3-4年、4-5年、5年以上）
  · 负债类：4档账龄（1年内、1-2年、2-3年、3年以上）

【计划功能】
- 自动抽凭
- 数据分析
- 异常检测
"""
        messagebox.showinfo("步骤3使用说明", help_text)


def run_toolkit_gui():
    """启动工具箱 GUI"""
    root = tk.Tk()
    app = ToolkitGUI(root)
    root.mainloop()


if __name__ == "__main__":
    run_toolkit_gui()
