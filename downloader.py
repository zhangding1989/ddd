import os
import time
import threading
import requests
import pandas as pd
from tkinter import *
from tkinter import ttk, filedialog, messagebox
from queue import Queue
from urllib.parse import unquote
import openpyxl

class FileDownloader:
    def __init__(self, root):
        self.root = root
        self.root.title("批量文件下载器")
        self.root.geometry("800x600")
        
        # 下载状态变量
        self.downloading = False
        self.download_queue = Queue()
        self.current_task = None
        self.failed_tasks = []
        self.completed_tasks = 0
        self.total_tasks = 0
        
        self.setup_ui()
        
    def setup_ui(self):
        # 主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(N, W, E, S))
        
        # 文件选择区域
        ttk.Label(main_frame, text="上传Excel/CSV文件:").grid(row=0, column=0, sticky=W, pady=5)
        
        self.file_path = StringVar()
        ttk.Entry(main_frame, textvariable=self.file_path, width=50).grid(row=0, column=1, padx=5)
        ttk.Button(main_frame, text="浏览", command=self.select_file).grid(row=0, column=2)
        ttk.Button(main_frame, text="预览", command=self.preview_file).grid(row=0, column=3, padx=5)
        
        # 下载设置区域
        settings_frame = ttk.LabelFrame(main_frame, text="下载设置", padding="10")
        settings_frame.grid(row=1, column=0, columnspan=4, sticky=(W, E), pady=10)
        
        # 保存路径
        ttk.Label(settings_frame, text="保存目录:").grid(row=0, column=0, sticky=W, pady=5)
        self.save_path = StringVar(value=os.path.join(os.path.expanduser("~"), "Downloads"))
        ttk.Entry(settings_frame, textvariable=self.save_path, width=40).grid(row=0, column=1, padx=5)
        ttk.Button(settings_frame, text="选择目录", command=self.select_save_path).grid(row=0, column=2)
        
        # 下载间隔
        ttk.Label(settings_frame, text="下载间隔(秒):").grid(row=1, column=0, sticky=W, pady=5)
        self.interval = StringVar(value="1")
        ttk.Spinbox(settings_frame, from_=0.1, to=10, increment=0.1, 
                   textvariable=self.interval, width=10).grid(row=1, column=1, sticky=W, padx=5)
        
        # 重试设置
        ttk.Label(settings_frame, text="最大重试次数:").grid(row=2, column=0, sticky=W, pady=5)
        self.max_retries = StringVar(value="3")
        ttk.Spinbox(settings_frame, from_=0, to=10, textvariable=self.max_retries, width=10).grid(row=2, column=1, sticky=W, padx=5)
        
        # 下载进度区域
        progress_frame = ttk.LabelFrame(main_frame, text="下载进度", padding="10")
        progress_frame.grid(row=2, column=0, columnspan=4, sticky=(W, E, N, S), pady=10)
        
        # 进度条
        self.progress_var = DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, 
                                          maximum=100, length=600)
        self.progress_bar.grid(row=0, column=0, columnspan=4, pady=5, sticky=(W, E))
        
        # 状态显示
        self.status_text = Text(progress_frame, height=15, width=80)
        self.status_text.grid(row=1, column=0, columnspan=4, pady=5)
        
        # 滚动条
        scrollbar = ttk.Scrollbar(progress_frame, orient=VERTICAL, command=self.status_text.yview)
        scrollbar.grid(row=1, column=4, sticky=(N, S))
        self.status_text['yscrollcommand'] = scrollbar.set
        
        # 统计信息
        self.stats_label = ttk.Label(progress_frame, text="待下载: 0 | 成功: 0 | 失败: 0 | 跳过: 0")
        self.stats_label.grid(row=2, column=0, columnspan=4, pady=5)
        
        # 控制按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.grid(row=3, column=0, columnspan=4, pady=10)
        
        self.start_btn = ttk.Button(btn_frame, text="开始下载", command=self.start_download)
        self.start_btn.grid(row=0, column=0, padx=5)
        
        self.pause_btn = ttk.Button(btn_frame, text="暂停", command=self.pause_download, state=DISABLED)
        self.pause_btn.grid(row=0, column=1, padx=5)
        
        self.resume_btn = ttk.Button(btn_frame, text="继续", command=self.resume_download, state=DISABLED)
        self.resume_btn.grid(row=0, column=2, padx=5)
        
        self.retry_failed_btn = ttk.Button(btn_frame, text="重试失败项", command=self.retry_failed)
        self.retry_failed_btn.grid(row=0, column=3, padx=5)
        
        self.clear_btn = ttk.Button(btn_frame, text="清空日志", command=self.clear_log)
        self.clear_btn.grid(row=0, column=4, padx=5)
        
        # 表格预览区域
        self.preview_frame = ttk.LabelFrame(main_frame, text="文件预览", padding="10")
        self.preview_frame.grid(row=4, column=0, columnspan=4, sticky=(W, E, N, S), pady=10)
        
        # 预览表格
        self.tree = ttk.Treeview(self.preview_frame, columns=('文件名', '下载地址'), show='headings', height=5)
        self.tree.heading('文件名', text='文件名')
        self.tree.heading('下载地址', text='下载地址')
        self.tree.column('文件名', width=200)
        self.tree.column('下载地址', width=400)
        self.tree.grid(row=0, column=0, sticky=(W, E, N, S))
        
        # 预览滚动条
        preview_scrollbar = ttk.Scrollbar(self.preview_frame, orient=VERTICAL, command=self.tree.yview)
        preview_scrollbar.grid(row=0, column=1, sticky=(N, S))
        self.tree['yscrollcommand'] = preview_scrollbar.set
        
        # 网格权重配置
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(2, weight=1)
        main_frame.rowconfigure(4, weight=1)
        progress_frame.columnconfigure(0, weight=1)
        progress_frame.rowconfigure(1, weight=1)
        self.preview_frame.columnconfigure(0, weight=1)
        self.preview_frame.rowconfigure(0, weight=1)
        
    def select_file(self):
        filename = filedialog.askopenfilename(
            title="选择文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if filename:
            self.file_path.set(filename)
            
    def select_save_path(self):
        directory = filedialog.askdirectory(title="选择保存目录")
        if directory:
            self.save_path.set(directory)
            
    def preview_file(self):
        if not self.file_path.get():
            messagebox.showwarning("警告", "请先选择文件！")
            return
            
        try:
            # 清空预览表格
            for item in self.tree.get_children():
                self.tree.delete(item)
                
            # 读取文件
            df = self.read_file(self.file_path.get())
            
            # 检查列数
            if len(df.columns) < 2:
                messagebox.showerror("错误", "文件必须包含至少两列数据！")
                return
                
            # 预览前10行
            preview_count = min(10, len(df))
            for i in range(preview_count):
                filename = str(df.iloc[i, 0]) if not pd.isna(df.iloc[i, 0]) else ""
                url = str(df.iloc[i, 1]) if not pd.isna(df.iloc[i, 1]) else ""
                self.tree.insert('', 'end', values=(filename, url))
                
            self.log_message(f"成功加载文件，共 {len(df)} 条记录")
            
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败：{str(e)}")
            
    def read_file(self, filepath):
        """读取Excel或CSV文件"""
        if filepath.endswith('.csv'):
            return pd.read_csv(filepath)
        else:
            return pd.read_excel(filepath)
            
    def log_message(self, message):
        """添加日志信息"""
        self.status_text.insert(END, f"{time.strftime('%H:%M:%S')} - {message}\n")
        self.status_text.see(END)
        self.root.update()
        
    def clear_log(self):
        """清空日志"""
        self.status_text.delete(1.0, END)
        
    def get_filename_from_url(self, url):
        """从URL中提取文件名"""
        import urllib.parse
        filename = os.path.basename(urllib.parse.urlparse(url).path)
        if not filename:
            filename = f"download_{int(time.time())}.file"
        return unquote(filename)
        
    def download_file(self, task):
        """下载单个文件"""
        try:
            save_path = os.path.join(self.save_path.get(), task['filename'])
            
            # 发送请求
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
            }
            response = requests.get(task['url'], headers=headers, timeout=30, stream=True)
            response.raise_for_status()
            
            # 保存文件
            with open(save_path, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
                        
            return True
            
        except Exception as e:
            self.log_message(f"下载出错 {task['filename']}: {str(e)}")
            return False
            
    def start_download(self):
        """开始下载 - 自动跳过已存在的文件"""
        if not self.file_path.get():
            messagebox.showwarning("警告", "请先选择文件！")
            return
            
        if not os.path.exists(self.save_path.get()):
            try:
                os.makedirs(self.save_path.get())
            except Exception as e:
                messagebox.showerror("错误", f"创建保存目录失败：{str(e)}")
                return
                
        try:
            # 读取下载任务
            df = self.read_file(self.file_path.get())
            tasks = []
            skipped_count = 0
            
            # 获取已下载的文件列表
            downloaded_files = set()
            if os.path.exists(self.save_path.get()):
                downloaded_files = set(os.listdir(self.save_path.get()))
            
            for _, row in df.iterrows():
                filename = str(row.iloc[0]) if not pd.isna(row.iloc[0]) else ""
                url = str(row.iloc[1]) if not pd.isna(row.iloc[1]) else ""
                
                if url and url.startswith('http'):
                    # 生成文件名
                    final_filename = filename or self.get_filename_from_url(url)
                    
                    # 检查文件是否已存在
                    if final_filename in downloaded_files:
                        self.log_message(f"文件已存在，跳过: {final_filename}")
                        skipped_count += 1
                        continue
                        
                    tasks.append({
                        'filename': final_filename,
                        'url': url,
                        'retries': 0,
                        'max_retries': int(self.max_retries.get()),
                        'downloaded': False
                    })
                    
            if not tasks and skipped_count == 0:
                messagebox.showwarning("警告", "没有找到有效的下载地址！")
                return
                
            # 初始化下载队列
            self.download_queue = Queue()
            for task in tasks:
                self.download_queue.put(task)
                
            self.total_tasks = len(tasks) + skipped_count
            self.completed_tasks = skipped_count  # 跳过的文件算作已完成
            self.failed_tasks = []
            self.skipped_count = skipped_count
            
            # 更新统计
            self.update_stats()
            
            # 开始下载
            if not self.download_queue.empty():
                self.downloading = True
                self.start_btn.config(state=DISABLED)
                self.pause_btn.config(state=NORMAL)
                self.resume_btn.config(state=DISABLED)
                
                # 启动下载线程
                self.download_thread = threading.Thread(target=self.download_files, daemon=True)
                self.download_thread.start()
                
                self.log_message(f"开始下载 {len(tasks)} 个新文件，已跳过 {skipped_count} 个已存在文件")
            else:
                self.log_message(f"所有文件都已下载完成！共跳过 {skipped_count} 个文件")
                self.start_btn.config(state=NORMAL)
                
        except Exception as e:
            messagebox.showerror("错误", f"启动下载失败：{str(e)}")
            
    def download_files(self):
        """下载文件的主循环 - 不会重复下载已存在的文件"""
        while self.downloading and not self.download_queue.empty():
            try:
                task = self.download_queue.get_nowait()
                
                # 检查文件是否已存在（双重检查，防止暂停恢复时重复）
                save_path = os.path.join(self.save_path.get(), task['filename'])
                if os.path.exists(save_path):
                    self.log_message(f"文件已存在，跳过: {task['filename']}")
                    self.completed_tasks += 1
                    self.update_stats()
                    continue
                    
                self.current_task = task
                success = self.download_file(task)
                
                if success:
                    self.completed_tasks += 1
                    task['downloaded'] = True
                    self.log_message(f"下载成功: {task['filename']}")
                else:
                    task['retries'] += 1
                    if task['retries'] <= task['max_retries']:
                        self.log_message(f"下载失败，第{task['retries']}次重试: {task['filename']}")
                        self.download_queue.put(task)
                    else:
                        self.failed_tasks.append(task)
                        self.log_message(f"下载失败(已重试{task['max_retries']}次): {task['filename']}")
                        
                # 更新进度
                if self.total_tasks > 0:
                    progress = (self.completed_tasks / self.total_tasks) * 100
                    self.progress_var.set(progress)
                self.update_stats()
                
                # 下载间隔
                if not self.download_queue.empty():
                    time.sleep(float(self.interval.get()))
                    
            except Queue.Empty:
                break
            except Exception as e:
                self.log_message(f"下载过程出错：{str(e)}")
                
        # 下载完成
        if self.download_queue.empty():
            self.log_message("所有文件下载完成！")
            self.downloading = False
            self.start_btn.config(state=NORMAL)
            self.pause_btn.config(state=DISABLED)
            self.resume_btn.config(state=DISABLED)
            
    def pause_download(self):
        """暂停下载"""
        self.downloading = False
        self.start_btn.config(state=NORMAL)
        self.pause_btn.config(state=DISABLED)
        self.resume_btn.config(state=NORMAL)
        self.log_message("下载已暂停")
        
    def resume_download(self):
        """继续下载 - 自动跳过已下载的文件"""
        if not self.download_queue.empty():
            # 重新检查队列中的文件是否已存在
            temp_queue = Queue()
            temp_skipped = 0
            
            while not self.download_queue.empty():
                try:
                    task = self.download_queue.get_nowait()
                    save_path = os.path.join(self.save_path.get(), task['filename'])
                    
                    # 如果文件已经存在，直接计入已完成
                    if os.path.exists(save_path):
                        self.completed_tasks += 1
                        temp_skipped += 1
                        self.log_message(f"文件已存在，跳过: {task['filename']}")
                    else:
                        temp_queue.put(task)
                except Queue.Empty:
                    break
                    
            # 更新队列
            self.download_queue = temp_queue
            
            # 更新进度
            if self.total_tasks > 0:
                progress = (self.completed_tasks / self.total_tasks) * 100
                self.progress_var.set(progress)
            self.update_stats()
            
            if temp_skipped > 0:
                self.log_message(f"继续下载时跳过 {temp_skipped} 个已存在文件")
            
            # 继续下载
            if not self.download_queue.empty():
                self.downloading = True
                self.start_btn.config(state=DISABLED)
                self.pause_btn.config(state=NORMAL)
                self.resume_btn.config(state=DISABLED)
                
                self.download_thread = threading.Thread(target=self.download_files, daemon=True)
                self.download_thread.start()
                self.log_message("下载继续")
            else:
                self.log_message("所有文件都已下载完成！")
                self.downloading = False
                self.start_btn.config(state=NORMAL)
                self.pause_btn.config(state=DISABLED)
                self.resume_btn.config(state=DISABLED)
        else:
            self.log_message("没有等待下载的任务")
            self.downloading = False
            self.start_btn.config(state=NORMAL)
            self.pause_btn.config(state=DISABLED)
            self.resume_btn.config(state=DISABLED)
            
    def retry_failed(self):
        """重试失败的任务 - 自动跳过已存在的文件"""
        if self.failed_tasks:
            retry_count = 0
            for task in self.failed_tasks:
                # 检查文件是否已存在
                save_path = os.path.join(self.save_path.get(), task['filename'])
                if os.path.exists(save_path):
                    self.completed_tasks += 1
                    self.log_message(f"文件已存在，跳过重试: {task['filename']}")
                else:
                    task['retries'] = 0
                    self.download_queue.put(task)
                    retry_count += 1
                    
            self.failed_tasks = []
            
            if retry_count > 0:
                self.log_message(f"开始重试 {retry_count} 个失败的任务...")
                if not self.downloading:
                    self.resume_download()
            else:
                self.log_message("所有失败任务的文件都已存在，无需重试")
        else:
            self.log_message("没有失败的任务需要重试")
                
    def update_stats(self):
        """更新统计信息"""
        stats = f"待下载: {self.download_queue.qsize()} | 成功: {self.completed_tasks} | 失败: {len(self.failed_tasks)} | 总任务: {self.total_tasks}"
        self.stats_label.config(text=stats)

if __name__ == "__main__":
    root = Tk()
    app = FileDownloader(root)
    root.mainloop()