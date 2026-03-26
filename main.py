import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import threading
from processor import process_merge

# 尝试导入拖拽库
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    BaseRoot = TkinterDnD.Tk
    support_dnd = True
except ImportError:
    BaseRoot = tk.Tk
    support_dnd = False

# 在此处手动维护源码内的路径
DEFAULT_MASTER_PATH = r"C:\Users\Administrator\汇总表.xlsx"

class DataSummaryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("多表格数据汇总   Dev: 木子李")
        self.root.geometry("700x800")
        
        # --- 样式配置 ---
        # 调整为12号字，对于路径显示来说足够清晰且不破坏布局
        self.font_main = ("Microsoft YaHei UI", 13)
        self.font_bold = ("Microsoft YaHei UI", 13, "bold")
        self.font_small = ("Microsoft YaHei UI", 12)
        
        style = ttk.Style()
        style.theme_use('vista') # Windows原生风格
        style.configure(".", font=self.font_main)
        style.configure("TButton", padding=6)
        style.configure("TLabelframe", padding=15)
        style.configure("TLabelframe.Label", font=self.font_bold, foreground="#333333")

        # --- 主容器 ---
        main_frame = ttk.Frame(root, padding=20)
        main_frame.pack(fill="both", expand=True)

        # 1. 总表路径设置区域
        frame_master = ttk.LabelFrame(main_frame, text="Step 1: 汇总总表设置")
        frame_master.pack(fill="x", pady=(0, 20))
        
        container_master = ttk.Frame(frame_master)
        container_master.pack(fill="x")
        
        ttk.Label(container_master, text="总表路径:").pack(side="left")
        # 修改点：显式设置 font=self.font_main，确保输入框内的路径文字变大
        self.entry_master = ttk.Entry(container_master, font=self.font_main)
        self.entry_master.insert(0, DEFAULT_MASTER_PATH) 
        self.entry_master.pack(side="left", padx=10, fill="x", expand=True,ipady=5)
        ttk.Button(container_master, text="📂 浏览...", command=self.select_master, width=10).pack(side="left")

        # 2. 待处理文件列表区域
        frame_list = ttk.LabelFrame(main_frame, text="Step 2: 待汇总表格列表")
        frame_list.pack(fill="both", expand=True, pady=(0, 20))
        
        # 提示语
        if support_dnd:
            lbl_tip = ttk.Label(frame_list, text="💡 提示: 支持直接将 Excel 文件拖拽至下方列表中", foreground="#666666", font=self.font_small)
        else:
            lbl_tip = ttk.Label(frame_list, text="⚠️ 提示: 当前环境不支持拖拽，请使用按钮添加文件", foreground="#E65100", font=self.font_small)
        lbl_tip.pack(anchor="w", pady=(0, 8))

        # 列表容器
        list_container = ttk.Frame(frame_list)
        list_container.pack(fill="both", expand=True)

        scrollbar = ttk.Scrollbar(list_container)
        scrollbar.pack(side="right", fill="y")
        
        # 现代化列表框样式
        self.listbox = tk.Listbox(
            list_container, 
            selectmode=tk.EXTENDED, 
            yscrollcommand=scrollbar.set, 
            bg="#FFFFFF",
            fg="#333333",
            font=self.font_main,
            relief="flat",            # 扁平无边框
            highlightthickness=1,     # 细边框
            highlightcolor="#DDDDDD",
            highlightbackground="#DDDDDD",
            activestyle="none",       # 去除选中时的下划线
            selectbackground="#E3F2FD", # 选中背景色（浅蓝）
            selectforeground="#000000",
            bd=0
        )
        self.listbox.pack(fill="both", expand=True)
        scrollbar.config(command=self.listbox.yview)
        
        # 拖拽事件绑定
        if support_dnd:
            self.listbox.drop_target_register(DND_FILES)
            self.listbox.dnd_bind('<<Drop>>', self.drop_files)

        # 3. 按钮操作区域
        frame_btns = ttk.Frame(main_frame)
        frame_btns.pack(fill="x")
        
        # 左侧辅助按钮
        ttk.Button(frame_btns, text="➕ 添加文件", command=self.add_files).pack(side="left", padx=(0, 10))
        ttk.Button(frame_btns, text="🗑️ 清空列表", command=self.clear_list).pack(side="left")
        
        # 右侧主行动按钮 (使用tk.Button以自定义颜色，ttk难以着色)
        self.btn_run = tk.Button(
            frame_btns, 
            text="🚀 开始汇总匹配", 
            bg="#2E7D32",         # 深绿色
            fg="white", 
            font=("Microsoft YaHei UI", 14, "bold"), 
            relief="flat",        # 扁平风格
            cursor="hand2",       # 鼠标手势
            padx=25, 
            pady=8,
            activebackground="#1B5E20",
            activeforeground="white",
            command=self.run_process
        )
        self.btn_run.pack(side="right")

        # 4. 底部状态栏
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        
        status_bar = ttk.Label(
            root, 
            textvariable=self.status_var, 
            relief="sunken", 
            anchor="w", 
            font=self.font_small,
            padding=(10, 5),
            background="#F5F5F5"
        )
        status_bar.pack(side="bottom", fill="x")

        self.files = []

    def select_master(self):
        filename = filedialog.askopenfilename(title="选择汇总总表", filetypes=[("Excel Files", "*.xlsx")])
        if filename:
            self.entry_master.delete(0, tk.END)
            self.entry_master.insert(0, filename)

    def add_files(self):
        filenames = filedialog.askopenfilenames(title="选择待合并表格", filetypes=[("Excel Files", "*.xlsx *.xls")])
        if filenames:
            for f in filenames:
                self.add_file_to_list(f)

    def drop_files(self, event):
        data = event.data
        if data.startswith('{') and data.endswith('}'):
            paths = data[1:-1].split('} {')
        else:
            paths = data.split()
            
        for p in paths:
            if os.path.isfile(p) and (p.lower().endswith('.xlsx') or p.lower().endswith('.xls')):
                self.add_file_to_list(p)

    def add_file_to_list(self, filepath):
        filepath = os.path.normpath(filepath)
        if filepath not in self.files:
            self.files.append(filepath)
            self.listbox.insert(tk.END, f" 📄 {filepath}") # 添加图标让列表更好看

    def clear_list(self):
        self.files = []
        self.listbox.delete(0, tk.END)

    def update_status(self, msg):
        self.status_var.set(msg)
        self.root.update_idletasks()

    def run_process(self):
        master_path = self.entry_master.get().strip()
        if not master_path:
            messagebox.showerror("错误", "请设置总表路径")
            return
            
        if not self.files:
            messagebox.showwarning("提示", "请先添加需要汇总的表格文件")
            return

        self.btn_run.config(state="disabled", text="⏳ 处理中...", bg="#9E9E9E")
        self.update_status("正在启动处理线程...")
        
        threading.Thread(target=self._process_thread, args=(master_path, self.files)).start()

    def _process_thread(self, master_path, source_files):
        try:
            success, msg = process_merge(master_path, source_files, progress_callback=self.update_status)
            if success:
                if msg == "成功":
                    messagebox.showinfo("成功", "✅ 数据汇总完成！")
                    self.update_status("处理完成")
                else:
                    # 部分成功，有警告信息
                    messagebox.showwarning("部分完成", msg)
                    self.update_status("完成但有错误")
            else:
                messagebox.showerror("失败", f"❌ 处理过程中出错: {msg}")
                self.update_status("出错")
        except Exception as e:
            messagebox.showerror("严重错误", str(e))
            self.update_status("发生异常")
        finally:
            # 恢复按钮状态
            self.root.after(0, lambda: self.btn_run.config(state="normal", text="🚀 开始汇总匹配", bg="#2E7D32"))

if __name__ == "__main__":
    root = BaseRoot()
    # 尝试设置高DPI适配，防止在高分屏下模糊
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except:
        pass
        
    app = DataSummaryApp(root)
    root.mainloop()
