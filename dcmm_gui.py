"""
dcmm_gui.py 模块依赖说明（按用途分组）：

- GUI 与事件
  - tkinter / ttk / filedialog / messagebox / scrolledtext：构建图形界面、按钮、滚动文本、对话框等
  - threading：将耗时操作（如启动浏览器、抓取）放到后台线程，避免阻塞界面
  - time：少量等待、轮询加载状态

- 数据处理与导出
  - pandas：将抓取结果转为 DataFrame，并导出为 Excel
  - openpyxl（通过 pandas 的 engine 使用）：写入 .xlsx 文件

- 浏览器自动化
  - selenium / webdriver / By / WebDriverWait / expected_conditions / Options：驱动 Chrome，等待元素、选择器定位
  - chromedriver_autoinstaller：根据已安装的 Chrome 自动下载安装匹配的 ChromeDriver

- 文件与图片
  - os：路径、文件存在性检测
  - base64 / io：保留（可用于后续扩展，如内嵌图片）
  - datetime：生成导出文件名时间戳
  - PIL.Image / PIL.ImageTk：加载与显示赞助二维码图片
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
import chromedriver_autoinstaller
import os
import base64
import io
from datetime import datetime
from PIL import Image, ImageTk
import warnings

# 屏蔽 urllib3 在 macOS 系统Python(LibreSSL)下的非致命告警
try:
    from urllib3.exceptions import NotOpenSSLWarning
    warnings.filterwarnings("ignore", category=NotOpenSSLWarning)
except Exception:
    pass

class DCMMScraperGUI:
    """四川省 DCMM 证书数据抓取 GUI 主类。

    职责：
    - 构建并管理 tkinter 图形界面（布局、按钮、状态、日志等）。
    - 组织抓取流程：启动浏览器 -> 用户手动筛选 -> 自动翻页抓取 -> 导出 Excel。
    - 与 Selenium 交互（启动 Chrome、等待元素、读取表格、翻页）。
    - 提供运行日志与状态提示、错误弹窗与赞助二维码展示。
    """
    def __init__(self, root):
        self.root = root
        self.root.title("DCMM获证企业数据抓取工具")
        self.root.geometry("1100x800")
        self.root.resizable(True, True)
        self.root.minsize(900, 650)
        
        # 现代化配色方案
        self.COLOR_BG = '#FFFFFF'         # 纯白背景
        self.COLOR_CARD = '#F8F9FA'       # 卡片背景
        self.COLOR_BORDER = '#E9ECEF'     # 边框颜色
        self.COLOR_PRIMARY = '#007BFF'    # 主色调
        self.COLOR_SUCCESS = '#28A745'    # 成功色
        self.COLOR_WARNING = '#FFC107'    # 警告色
        self.COLOR_DANGER = '#DC3545'     # 危险色
        self.COLOR_TEXT = '#000000'       # 纯黑文字
        self.COLOR_TEXT_SECONDARY = '#000000'  # 纯黑次要文字

        # 设置窗口背景
        self.root.configure(bg=self.COLOR_BG)
        
        # 变量
        self.is_running = False
        self.driver = None
        self.scraped_data = []  # 存储抓取的数据
        self.browser_started = False  # 浏览器是否已启动
        
        self.setup_ui()
        
    def setup_ui(self):
        """设置现代化 UI 界面与控件布局"""
        # 主容器
        main_frame = tk.Frame(self.root, bg=self.COLOR_BG)
        main_frame.pack(fill='both', expand=True, padx=20, pady=20)
        
        # 标题区域
        title_frame = tk.Frame(main_frame, bg=self.COLOR_BG)
        title_frame.pack(fill='x', pady=(0, 20))
        
        title_label = tk.Label(title_frame, text="DCMM获证企业数据抓取工具",
                               font=('Arial', 24, 'bold'),
                               fg=self.COLOR_TEXT, bg=self.COLOR_BG)
        title_label.pack()
        
        subtitle_label = tk.Label(title_frame, text="Data Management Capability Maturity Model Certificate Scraper",
                                  font=('Arial', 12),
                                  fg=self.COLOR_TEXT_SECONDARY, bg=self.COLOR_BG)
        subtitle_label.pack(pady=(5, 0))
        
        # 说明卡片
        info_card = tk.Frame(main_frame, bg=self.COLOR_CARD, relief='flat', bd=1)
        info_card.pack(fill='x', pady=(0, 20))
        
        info_title = tk.Label(info_card, text="使用说明",
                              font=('Arial', 14, 'bold'),
                              fg=self.COLOR_TEXT, bg=self.COLOR_CARD)
        info_title.pack(anchor='w', padx=20, pady=(15, 5))
        
        info_text = """1. 点击"开始"按钮，浏览器将自动打开目标网站
2. 请根据你的需要筛选查询出需要的数据
3. 点击"抓取"按钮开始抓取数据
4. 点击"输出"按钮保存Excel文件"""
        
        info_label = tk.Label(info_card, text=info_text,
                              font=('Arial', 11),
                              justify='left', anchor='w',
                              bg=self.COLOR_CARD, fg=self.COLOR_TEXT)
        info_label.pack(anchor='w', padx=20, pady=(0, 15))
        
        # 控制按钮区域
        control_frame = tk.Frame(main_frame, bg=self.COLOR_BG)
        control_frame.pack(fill='x', pady=(0, 20))
        
        # 按钮容器
        button_container = tk.Frame(control_frame, bg=self.COLOR_BG)
        button_container.pack()
        
        self.start_btn = tk.Button(button_container, text="🚀 开始", 
                                  command=self.start_browser,
                                  font=('Arial', 12, 'bold'),
                                  bg=self.COLOR_PRIMARY, fg='white',
                                  relief='flat', padx=25, pady=12,
                                  cursor='hand2')
        self.start_btn.pack(side='left', padx=(0, 10))
        
        self.scrape_btn = tk.Button(button_container, text="📊 抓取", 
                                   command=self.start_scraping,
                                   font=('Arial', 12, 'bold'),
                                   bg=self.COLOR_SUCCESS, fg='white',
                                   relief='flat', padx=25, pady=12,
                                   state='disabled', cursor='hand2')
        self.scrape_btn.pack(side='left', padx=(0, 10))
        
        self.export_btn = tk.Button(button_container, text="💾 输出", 
                                   command=self.export_to_excel,
                                   font=('Arial', 12, 'bold'),
                                   bg=self.COLOR_WARNING, fg='white',
                                   relief='flat', padx=25, pady=12,
                                   state='disabled', cursor='hand2')
        self.export_btn.pack(side='left', padx=(0, 10))
        
        self.stop_btn = tk.Button(button_container, text="⏹️ 停止", 
                                 command=self.stop_scraping,
                                 font=('Arial', 12, 'bold'),
                                 bg=self.COLOR_DANGER, fg='white',
                                 relief='flat', padx=25, pady=12,
                                 state='disabled', cursor='hand2')
        self.stop_btn.pack(side='left')
        
        # 进度条
        progress_frame = tk.Frame(main_frame, bg=self.COLOR_BG)
        progress_frame.pack(fill='x', pady=(0, 15))
        
        self.progress = ttk.Progressbar(progress_frame, mode='indeterminate')
        self.progress.pack(fill='x')
        
        # 状态显示
        status_frame = tk.Frame(main_frame, bg=self.COLOR_BG)
        status_frame.pack(fill='x', pady=(0, 20))
        
        self.status_label = tk.Label(status_frame, text="就绪",
                                     font=('Arial', 11),
                                     bg=self.COLOR_BG, fg=self.COLOR_TEXT_SECONDARY)
        self.status_label.pack()
        
        # 日志区域
        log_card = tk.Frame(main_frame, bg=self.COLOR_CARD, relief='flat', bd=1)
        log_card.pack(fill='both', expand=True, pady=(0, 15))
        
        log_title = tk.Label(log_card, text="运行日志",
                             font=('Arial', 14, 'bold'),
                             fg=self.COLOR_TEXT, bg=self.COLOR_CARD)
        log_title.pack(anchor='w', padx=20, pady=(15, 5))
        
        self.log_text = scrolledtext.ScrolledText(log_card, height=12, 
                                                 font=('Consolas', 10),
                                                 bg='#F8F9FA', fg=self.COLOR_TEXT,
                                                 insertbackground=self.COLOR_TEXT,
                                                 relief='flat', bd=0)
        self.log_text.pack(fill='both', expand=True, padx=20, pady=(0, 15))
        
        # 底部赞助区域
        footer_frame = tk.Frame(main_frame, bg=self.COLOR_BG)
        footer_frame.pack(fill='x')
        
        sponsor_btn = tk.Button(footer_frame, text="💝 赞助开发者", 
                               command=self.show_sponsor,
                               font=('Arial', 10),
                               bg=self.COLOR_CARD, fg=self.COLOR_TEXT,
                               relief='flat', padx=15, pady=8,
                               cursor='hand2')
        sponsor_btn.pack(side='right')
            
    def start_browser(self):
        """启动浏览器并打开目标站点（后台线程避免卡死）。

        流程：
        1) 构建 ChromeDriver（自动匹配驱动）并打开 DCMM 查询页；
        2) 等待页面加载完成；
        3) 启用"抓取/停止"按钮、禁用"开始"按钮；
        4) 提示用户在页面内手动选择"证书查询-四川省-查询"，随后再点击"抓取"。
        """
        if self.browser_started:
            messagebox.showinfo("提示", "浏览器已经启动！")
            return
            
        self.log_message("正在启动浏览器...")
        self.update_status("正在启动浏览器...")
        
        # 在后台线程启动浏览器，避免UI卡死
        threading.Thread(target=self._start_browser_worker, daemon=True).start()

    def _start_browser_worker(self):
        """浏览器启动工作线程"""
        try:
            self.driver = self.build_driver(headless=False)
            URL = "https://www.dcmm-cfeii.com/list/112"
            self.driver.get(URL)
            
            # 等待页面基本加载
            WebDriverWait(self.driver, 30).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "body"))
            )
            
            self.browser_started = True
            self.start_btn.config(state='disabled')
            self.scrape_btn.config(state='normal')
            self.stop_btn.config(state='normal')
            
            self.log_message("浏览器已启动！请手动完成筛选操作")
            self.update_status("浏览器已启动，请手动操作")
            messagebox.showinfo("成功", "浏览器已启动！\n请手动完成以下操作：\n1. 点击左侧'证书查询'\n2. 选择'四川省'\n3. 点击'查询'按钮\n\n完成后点击'抓取'按钮")
            
        except Exception as e:
            self.log_message(f"启动浏览器失败: {e}")
            self.update_status("启动失败")
            messagebox.showerror("错误", f"启动浏览器失败：\n{e}")
            
    def show_sponsor(self):
        """显示赞助二维码。

        打开子窗口，优先从程序目录加载 `二维码.jpg` 显示；若不存在则展示占位说明。
        """
        try:
            # 创建赞助窗口
            sponsor_window = tk.Toplevel(self.root)
            sponsor_window.title("赞助开发者")
            sponsor_window.geometry("400x500")
            sponsor_window.resizable(False, False)
            sponsor_window.configure(bg=self.COLOR_BG)
            
            # 标题
            title_label = tk.Label(sponsor_window, text="感谢您的支持！", 
                                  font=('Arial', 16, 'bold'),
                                  bg=self.COLOR_BG, fg=self.COLOR_TEXT)
            title_label.pack(pady=20)
            
            # 说明文字
            desc_text = """您的支持是我继续开发的动力！
请扫描下方二维码进行赞助：
"""
            desc_label = tk.Label(sponsor_window, text=desc_text,
                                 font=('Arial', 12),
                                 bg=self.COLOR_BG, fg=self.COLOR_TEXT_SECONDARY,
                                 justify='center')
            desc_label.pack(pady=10)
            
            # 二维码图片：直接读取put.ini图片文件显示
            try:
                base_dir = os.path.dirname(os.path.abspath(__file__))
                img_path = os.path.join(base_dir, 'put.ini')
                if os.path.exists(img_path):
                    qr_image = Image.open(img_path)
                    qr_image = qr_image.resize((200, 200), Image.Resampling.LANCZOS)
                    qr_photo = ImageTk.PhotoImage(qr_image)
                    qr_label = tk.Label(sponsor_window, image=qr_photo, bg=self.COLOR_BG)
                    qr_label.image = qr_photo
                    qr_label.pack(pady=20)
                else:
                    placeholder_label = tk.Label(sponsor_window, 
                                               text="未找到put.ini图片文件\n请将二维码图片文件放在程序目录",
                                               font=('Arial', 10),
                                               bg=self.COLOR_BG, fg='#e74c3c',
                                               justify='center')
                    placeholder_label.pack(pady=20)
            except Exception as e:
                error_label = tk.Label(sponsor_window, 
                                      text=f"加载二维码失败：{e}",
                                      font=('Arial', 10),
                                      bg=self.COLOR_BG, fg='#e74c3c',
                                      justify='center')
                error_label.pack(pady=20)
            
            # 感谢文字
            thanks_text = """感谢您的慷慨赞助！
每一份支持都让我更有动力继续改进这个工具。"""
            thanks_label = tk.Label(sponsor_window, text=thanks_text,
                                   font=('Arial', 10),
                                   bg=self.COLOR_BG, fg='#27ae60',
                                   justify='center')
            thanks_label.pack(pady=20)
            
            # 关闭按钮
            close_btn = tk.Button(sponsor_window, text="关闭",
                                 command=sponsor_window.destroy,
                                 font=('Arial', 10),
                                 bg=self.COLOR_CARD, fg=self.COLOR_TEXT,
                                 relief='flat', padx=20, pady=5)
            close_btn.pack(pady=10)
            
        except Exception as e:
            messagebox.showerror("错误", f"显示赞助窗口失败：\n{e}")
            
    def export_to_excel(self):
        """将抓取的内存数据导出为 Excel 文件。

        - 使用保存对话框选择输出路径与文件名（默认包含时间戳）。
        - 字段包含：单位名称、证书编号、有效期、所在省份。
        """
        if not self.scraped_data:
            messagebox.showwarning("警告", "没有数据可导出！\n请先点击'抓取'按钮获取数据")
            return
            
        try:
            # 弹出文件保存对话框
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            default_filename = f"dcmm_result_sichuan_{timestamp}.xlsx"
            
            file_path = filedialog.asksaveasfilename(
                title="保存Excel文件",
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
                initialfile=default_filename
            )
            
            if file_path:
                # 保存数据到Excel
                df = pd.DataFrame(self.scraped_data)
                df.to_excel(file_path, index=False, engine='openpyxl')
                
                self.log_message(f"数据已导出到: {file_path}")
                self.update_status("导出完成")
                messagebox.showinfo("成功", f"数据导出成功！\n共导出 {len(self.scraped_data)} 条数据\n文件保存位置：\n{file_path}")
                
        except Exception as e:
            self.log_message(f"导出失败: {e}")
            self.update_status("导出失败")
            messagebox.showerror("错误", f"导出失败：\n{e}")
            
    def log_message(self, message):
        """添加日志消息到界面日志区，并自动滚动到底部。"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        log_msg = f"[{timestamp}] {message}\n"
        
        self.log_text.insert(tk.END, log_msg)
        self.log_text.see(tk.END)
        self.root.update_idletasks()
        
    def update_status(self, message):
        """更新状态文本（界面下方）。"""
        self.status_label.config(text=message)
        self.root.update_idletasks()
        
    def build_driver(self, headless=False):
        """构建 Chrome 驱动。

        - 自动安装匹配版本的 ChromeDriver；
        - 设置常用启动参数（窗口尺寸、无头模式、UA 等）；
        - 配置页面与脚本超时时间；
        - 添加SSL证书验证忽略选项。
        """
        options = Options()
        if headless:
            options.add_argument("--headless=new")
        options.add_argument("--disable-gpu")
        options.add_argument("--no-sandbox")
        options.add_argument("--window-size=1440,900")
        options.add_argument("--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36")
        
        # 添加SSL证书验证忽略选项
        options.add_argument("--ignore-certificate-errors")
        options.add_argument("--ignore-ssl-errors")
        options.add_argument("--ignore-certificate-errors-spki-list")
        options.add_argument("--allow-running-insecure-content")
        options.add_argument("--disable-web-security")
        options.add_argument("--disable-features=VizDisplayCompositor")
        
        chromedriver_autoinstaller.install()
        driver = webdriver.Chrome(options=options)
        driver.set_page_load_timeout(120)
        driver.set_script_timeout(120)
        return driver
        
    def wait_for_results(self, driver, timeout=60):
        """等待结果表格加载完成。

        轮询遮罩层是否消失，并检测结果表格是否出现，直到超时或成功。"""
        end_time = time.time() + timeout
        last_err = None
        while time.time() < end_time and self.is_running:
            try:
                # 若有加载遮罩，等待其消失
                masks = driver.find_elements(By.CSS_SELECTOR, "div.el-loading-mask")
                if masks:
                    visible = any(m.is_displayed() for m in masks)
                    if visible:
                        time.sleep(0.5)
                        continue
                # 检查是否已有结果行
                rows = driver.find_elements(By.CSS_SELECTOR, "table.el-table__body tbody tr.el-table__row")
                if rows:
                    return
            except Exception as e:
                last_err = e
            time.sleep(0.5)
        if last_err:
            raise last_err
        raise TimeoutError("等待结果表格加载超时")
        
    def parse_current_page(self, driver):
        """解析当前结果页表格，提取记录列表。

        提取列：单位名称（第2列）、证书编号（第4列，优先取按钮/`span`）、有效期（第5列）。"""
        rows = driver.find_elements(By.CSS_SELECTOR, "table.el-table__body tbody tr.el-table__row")
        records = []
        for row in rows:
            cells = row.find_elements(By.CSS_SELECTOR, "td")
            if len(cells) >= 5:
                unit_name = cells[1].text.strip()
                cert_elem = cells[3].find_elements(By.CSS_SELECTOR, "span")
                cert_no = cert_elem[0].text.strip() if cert_elem else cells[3].text.strip()
                valid_to = cells[4].text.strip()
                records.append({
                    "单位名称": unit_name,
                    "证书编号": cert_no,
                    "有效期": valid_to,
                    "所在省份": "四川省"
                })
        return records
        
    def paginate_and_collect(self, driver):
        """自动点击"下一页"翻页并收集所有页数据，直至最后一页或失败。"""
        all_rows = []
        page_num = 1
        
        while self.is_running:
            self.log_message(f"正在抓取第 {page_num} 页...")
            
            # 等待当前页结果加载
            self.wait_for_results(driver, timeout=60)
            page_rows = self.parse_current_page(driver)
            
            if not page_rows:
                self.log_message("当前页无数据，停止抓取")
                break
                
            all_rows.extend(page_rows)
            self.log_message(f"第 {page_num} 页抓取到 {len(page_rows)} 条数据")
            
            # 尝试下一页
            try:
                next_btn = driver.find_element(By.CSS_SELECTOR, "div.pagination-container button.btn-next")
                is_disabled = next_btn.get_attribute("disabled") is not None
                
                if is_disabled:
                    self.log_message("已到最后一页")
                    break
                    
                next_btn.click()
                page_num += 1
                time.sleep(1.5)  # 等待翻页加载
                
            except Exception as e:
                self.log_message(f"翻页失败: {e}")
                break
        
        return all_rows
        
    def scraping_thread(self):
        """抓取线程：在用户手动筛选完成后，自动遍历分页并收集数据。

        - 等待表格出现；
        - 分页收集、汇总、预览前几条；
        - 启用"输出"按钮并提示完成。
        """
        try:
            self.log_message("开始抓取数据...")
            self.update_status("正在抓取数据...")
            
            # 检查是否有查询结果
            try:
                # 等待结果表格出现
                WebDriverWait(self.driver, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "table.el-table__body tbody"))
                )
                
                # 开始抓取数据
                data = self.paginate_and_collect(self.driver)
                
                if data and self.is_running:
                    # 保存数据到内存
                    self.scraped_data = data
                    
                    self.log_message(f"抓取完成！共抓取到 {len(data)} 条四川省证书数据")
                    
                    # 显示前几条数据预览
                    self.log_message("前5条数据预览:")
                    for i, record in enumerate(data[:5], 1):
                        self.log_message(f"{i}. {record['单位名称']} - {record['证书编号']} - {record['有效期']}")
                    
                    self.update_status("抓取完成")
                    self.export_btn.config(state='normal')  # 启用输出按钮
                    messagebox.showinfo("完成", f"成功抓取 {len(data)} 条数据！\n点击'输出'按钮保存Excel文件")
                    
                else:
                    self.log_message("未抓取到任何数据")
                    self.update_status("抓取失败")
                    messagebox.showwarning("警告", "未抓取到任何数据，请检查操作是否正确")
                    
            except Exception as e:
                self.log_message(f"抓取过程中出错: {e}")
                self.update_status("抓取出错")
                messagebox.showerror("错误", f"抓取过程中出错：\n{e}")
                
        except Exception as e:
            self.log_message(f"程序运行出错: {e}")
            self.update_status("运行出错")
            messagebox.showerror("错误", f"程序运行出错：\n{e}")
            
        finally:
            self.stop_scraping()
            
    def start_scraping(self):
        """开始抓取流程：

        前置校验浏览器是否已启动，启动后台线程执行 `scraping_thread`，并开始进度条。"""
        if self.is_running:
            return
            
        if not self.browser_started or not self.driver:
            messagebox.showwarning("警告", "请先点击'开始'按钮启动浏览器！")
            return
            
        self.is_running = True
        self.scrape_btn.config(state='disabled')
        self.stop_btn.config(state='normal')
        self.progress.start()
        
        # 清空之前的数据
        self.scraped_data = []
        
        # 启动抓取线程
        self.scraping_thread_obj = threading.Thread(target=self.scraping_thread)
        self.scraping_thread_obj.daemon = True
        self.scraping_thread_obj.start()
        
    def stop_scraping(self):
        """停止抓取与浏览器会话，复位按钮状态与界面状态。"""
        self.is_running = False
        self.scrape_btn.config(state='normal')
        self.stop_btn.config(state='disabled')
        self.progress.stop()
        
        if self.driver:
            try:
                self.driver.quit()
            except:
                pass
            self.driver = None
            self.browser_started = False
            self.start_btn.config(state='normal')
            
        self.update_status("已停止")

def main():
    """程序入口：构建主窗口与 GUI 类实例，监听关闭事件并进入主循环。"""
    root = tk.Tk()
    app = DCMMScraperGUI(root)
    
    # 设置窗口关闭事件
    def on_closing():
        if app.is_running:
            if messagebox.askokcancel("退出", "程序正在运行，确定要退出吗？"):
                app.stop_scraping()
                root.destroy()
        else:
            root.destroy()
    
    root.protocol("WM_DELETE_WINDOW", on_closing)
    root.mainloop()

if __name__ == "__main__":
    main()