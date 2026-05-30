import os
import sys
import logging
import datetime
import tempfile
import shutil
import platform
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from pathlib import Path

# ==========================================
# 自动化合并脚本 (GUI版)
# ==========================================

def install_and_import(package):
    """尝试导入包，如果失败则提示用户"""
    try:
        return __import__(package)
    except ImportError:
        return None

# 尝试导入必要的库，如果缺少会报错提示
try:
    from pypdf import PdfWriter, PdfReader
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from PIL import Image
except ImportError as e:
    # 这里先用 print，因为 logging 还没初始化
    print("缺少必要的库。请参考使用说明运行安装命令。")
    print(f"具体的错误信息: {e}")
    sys.exit(1)

# 尝试导入 Windows COM 组件 (用于转换 Word/PPT/Excel)
try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False
    # 警告将在 GUI 初始化后的日志中显示


# ==========================================
# 核心功能函数 (修复缺失部分)
# ==========================================

def get_chinese_font():
    """
    尝试注册中文字体，返回字体名称。
    如果在 Windows 上，尝试加载微软雅黑或黑体。
    否则返回默认字体（不支持中文显示）。
    """
    font_name = "Helvetica-Bold" # 默认 fallback
    try:
        # 尝试常见的 Windows 中文字体路径
        fonts = [
            ("Microsoft YaHei", "msyh.ttc"),
            ("Microsoft YaHei", "msyh.ttf"),
            ("SimHei", "simhei.ttf"),
            ("SimSun", "simsun.ttc")
        ]
        
        system_font_dir = os.path.join(os.environ.get('WINDIR', 'C:\\Windows'), 'Fonts')
        
        for name, filename in fonts:
            font_path = os.path.join(system_font_dir, filename)
            if os.path.exists(font_path):
                try:
                    pdfmetrics.registerFont(TTFont(name, font_path))
                    return name
                except Exception:
                    continue
    except Exception:
        pass
    
    return font_name

def create_title_page(text, output_path):
    """
    使用 ReportLab 生成带有文件名的 PDF 标题页
    """
    try:
        c = canvas.Canvas(output_path, pagesize=A4)
        width, height = A4
        
        # 获取可用字体
        font_name = get_chinese_font()
        
        c.setFont(font_name, 24)
        
        # 简单的自动换行处理 (如果文件名太长)
        text_obj = c.beginText()
        text_obj.setTextOrigin(50, height / 2 + 50) # 从页面中间偏上开始
        text_obj.setFont(font_name, 24)
        
        # 简单的折行逻辑：每行约20个字符（粗略估计）
        max_chars = 25
        if len(text) > max_chars:
            lines = [text[i:i+max_chars] for i in range(0, len(text), max_chars)]
            for line in lines:
                text_obj.textLine(line)
        else:
             # 如果短，直接居中画
             c.drawCentredString(width / 2, height / 2, text)
             c.save()
             return True

        c.drawText(text_obj)
        c.save()
        return True
    except Exception as e:
        logging.error(f"创建标题页失败 [{text}]: {e}")
        return False

def convert_image_to_pdf(image_path, output_path):
    """
    将图片转换为 PDF
    """
    try:
        img = Image.open(image_path)
        # 转换为 RGB 模式，防止 PNG 透明通道导致的错误
        if img.mode in ("RGBA", "P"): 
            img = img.convert("RGB")
        
        img.save(output_path, "PDF", resolution=100.0)
        return True
    except Exception as e:
        logging.error(f"图片转PDF失败 {image_path}: {e}")
        return False

def office_to_pdf(file_path, output_path, file_type):
    """
    利用 Windows 组件将 Word/Excel/PPT 转为 PDF
    """
    if not HAS_WIN32 or platform.system() != "Windows":
        return False, "环境不支持或缺少 pywin32 库"

    file_path = os.path.abspath(file_path)
    output_path = os.path.abspath(output_path)
    
    try:
        if file_type == 'word':
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            doc = word.Documents.Open(file_path)
            # FileFormat=17 是 PDF
            doc.SaveAs(output_path, FileFormat=17)
            doc.Close()
            # 这里不退出的Word进程，以免影响用户其他打开的文档，或者可以 word.Quit()
            word.Quit()
        
        elif file_type == 'excel':
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            # 禁用警告（如覆盖提示）
            excel.DisplayAlerts = False
            wb = excel.Workbooks.Open(file_path)
            # Type=0 是 PDF
            wb.ExportAsFixedFormat(0, output_path)
            wb.Close(False)
            excel.Quit()
            
        elif file_type == 'ppt':
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            # PPT 必须可见才能转换 (这是 PowerPoint COM 的限制)
            # powerpoint.Visible = True 
            ppt = powerpoint.Presentations.Open(file_path, WithWindow=False)
            # FormatType=32 是 PDF
            ppt.SaveAs(output_path, 32)
            ppt.Close()
            powerpoint.Quit()
            
        return True, "转换成功"
    except Exception as e:
        return False, str(e)

# ==========================================
# GUI 界面类
# ==========================================

class LogHandler(logging.Handler):
    """自定义日志处理器，将日志输出到 GUI 的文本框"""
    def __init__(self, text_widget):
        super().__init__()
        self.text_widget = text_widget

    def emit(self, record):
        msg = self.format(record)
        def append():
            self.text_widget.configure(state='normal')
            self.text_widget.insert(tk.END, msg + '\n')
            self.text_widget.see(tk.END)
            self.text_widget.configure(state='disabled')
        self.text_widget.after(0, append)

class PDFMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("自动化文件合并工具 (GUI版)")
        self.root.geometry("700x600")
        
        # 1. 顶部配置区域
        config_frame = tk.Frame(root, pady=15)
        config_frame.pack(fill='x', padx=15)

        # 文件夹选择
        tk.Label(config_frame, text="资料文件夹:", font=("微软雅黑", 10)).grid(row=0, column=0, sticky='w')
        self.entry_source = tk.Entry(config_frame, width=50, font=("微软雅黑", 10))
        self.entry_source.grid(row=0, column=1, padx=5)
        tk.Button(config_frame, text="选择...", command=self.select_folder, font=("微软雅黑", 9)).grid(row=0, column=2)

        # 输出文件名
        tk.Label(config_frame, text="输出文件名:", font=("微软雅黑", 10)).grid(row=1, column=0, sticky='w', pady=10)
        self.entry_output = tk.Entry(config_frame, width=50, font=("微软雅黑", 10))
        self.entry_output.insert(0, "最终合并文件.pdf")
        self.entry_output.grid(row=1, column=1, padx=5, pady=10)

        # 2. 运行按钮
        btn_frame = tk.Frame(root, pady=5)
        btn_frame.pack(fill='x', padx=15)
        self.btn_run = tk.Button(btn_frame, text="开始合并", command=self.start_thread, 
                                bg="#4CAF50", fg="white", font=("微软雅黑", 12, "bold"), height=2)
        self.btn_run.pack(fill='x')

        # 3. 日志区域
        log_frame = tk.LabelFrame(root, text="运行日志", pady=5, padx=5, font=("微软雅黑", 10))
        log_frame.pack(fill='both', expand=True, padx=15, pady=10)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, state='disabled', font=("Consolas", 9))
        self.log_text.pack(fill='both', expand=True)

        # 初始化日志系统
        self.setup_logging()

        if not HAS_WIN32:
            logging.warning("未检测到 pywin32 库。程序将无法自动转换 Word/PPT/Excel，只能处理 PDF 和图片。")

    def setup_logging(self):
        logger = logging.getLogger()
        logger.setLevel(logging.INFO)
        # 清除旧handler
        for h in logger.handlers[:]:
            logger.removeHandler(h)
            
        # GUI Handler
        gui_handler = LogHandler(self.log_text)
        gui_handler.setFormatter(logging.Formatter('%(asctime)s - %(message)s', datefmt='%H:%M:%S'))
        logger.addHandler(gui_handler)
        
        # File Handler (同时也保存到文件)
        log_filename = f"运行日志_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        file_handler = logging.FileHandler(log_filename, encoding='utf-8')
        file_handler.setFormatter(logging.Formatter('%(asctime)s - [%(levelname)s] - %(message)s'))
        logger.addHandler(file_handler)

    def select_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.entry_source.delete(0, tk.END)
            self.entry_source.insert(0, folder)

    def start_thread(self):
        source = self.entry_source.get().strip()
        output = self.entry_output.get().strip()
        
        if not source or not os.path.exists(source):
            messagebox.showerror("错误", "请选择有效的资料文件夹！")
            return
        if not output:
            messagebox.showerror("错误", "请输入输出文件名！")
            return
            
        if not output.lower().endswith('.pdf'):
            output += ".pdf"
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, output)

        # 禁用按钮防止重复点击
        self.btn_run.config(state='disabled', text="正在合并中...", bg="#aaaaaa")
        
        # 在新线程运行，防止界面卡死
        threading.Thread(target=self.run_merge_logic, args=(source, output), daemon=True).start()

    def run_merge_logic(self, source_folder, output_filename):
        try:
            logging.info("=== 自动化文件整理脚本启动 ===")
            logging.info(f"扫描文件夹: {source_folder}")
            
            pdf_merger = PdfWriter()
            success_count = 0
            fail_count = 0

            with tempfile.TemporaryDirectory() as temp_dir:
                logging.info(f"创建临时工作目录: {temp_dir}")
                
                try:
                    all_files = sorted(os.listdir(source_folder))
                except Exception as e:
                    logging.error(f"读取文件夹失败: {e}")
                    return

                for filename in all_files:
                    file_path = os.path.join(source_folder, filename)
                    
                    if os.path.isdir(file_path): continue
                    if filename == output_filename: continue

                    file_ext = os.path.splitext(filename)[1].lower()
                    
                    # 过滤掉非目标文件（如日志文件、临时文件等）
                    if file_ext not in ['.pdf', '.jpg', '.jpeg', '.png', '.bmp', 
                                      '.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx']:
                        continue
                        
                    logging.info(f"正在处理文件: {filename}")
                    
                    temp_content_pdf = os.path.join(temp_dir, f"content_{success_count}.pdf")
                    temp_title_pdf = os.path.join(temp_dir, f"title_{success_count}.pdf")
                    
                    conversion_success = False
                    
                    # --- 1. 转换逻辑 ---
                    if file_ext == '.pdf':
                        try:
                            shutil.copy(file_path, temp_content_pdf)
                            conversion_success = True
                        except Exception as e:
                            logging.error(f"复制PDF失败: {e}")

                    elif file_ext in ['.jpg', '.jpeg', '.png', '.bmp']:
                        conversion_success = convert_image_to_pdf(file_path, temp_content_pdf)

                    elif file_ext in ['.doc', '.docx']:
                        status, msg = office_to_pdf(file_path, temp_content_pdf, 'word')
                        if status: conversion_success = True
                        else: logging.warning(f"Word转换跳过: {msg}")

                    elif file_ext in ['.xls', '.xlsx']:
                        status, msg = office_to_pdf(file_path, temp_content_pdf, 'excel')
                        if status: conversion_success = True
                        else: logging.warning(f"Excel转换跳过: {msg}")

                    elif file_ext in ['.ppt', '.pptx']:
                        status, msg = office_to_pdf(file_path, temp_content_pdf, 'ppt')
                        if status: conversion_success = True
                        else: logging.warning(f"PPT转换跳过: {msg}")
                    
                    # --- 2. 合并逻辑 ---
                    if conversion_success:
                        # 尝试创建标题页
                        if create_title_page(filename, temp_title_pdf):
                            try:
                                with open(temp_title_pdf, 'rb') as f_title:
                                    pdf_merger.append(f_title)
                                with open(temp_content_pdf, 'rb') as f_content:
                                    pdf_merger.append(f_content)
                                    
                                logging.info(f"--> 已成功添加到合并队列: {filename}")
                                success_count += 1
                            except Exception as e:
                                logging.error(f"合并过程中出错: {e}")
                                fail_count += 1
                        else:
                            logging.error("标题页生成失败，跳过此文件。")
                            fail_count += 1
                    else:
                        logging.warning(f"--> 无法处理文件: {filename}")
                        fail_count += 1

                # --- 3. 保存 ---
                if success_count > 0:
                    output_full_path = os.path.join(source_folder, output_filename)
                    logging.info("正在写入最终 PDF 文件...")
                    try:
                        with open(output_full_path, "wb") as f_out:
                            pdf_merger.write(f_out)
                        logging.info("="*30)
                        logging.info(f"成功！文件已保存至: {output_full_path}")
                        logging.info(f"共合并: {success_count} 个文件")
                        messagebox.showinfo("完成", f"合并成功！\n文件位置: {output_full_path}")
                    except Exception as e:
                        logging.error(f"保存失败: {e}")
                        messagebox.showerror("保存失败", f"无法写入文件 (可能被占用):\n{e}")
                else:
                    logging.warning("没有成功转换任何文件，未生成结果。")
                    messagebox.showwarning("提示", "没有文件被合并。")

        except Exception as e:
            logging.error(f"程序运行出错: {e}")
            messagebox.showerror("错误", f"发生未捕获的异常:\n{e}")
            
        finally:
            # 恢复按钮状态
            self.root.after(0, lambda: self.btn_run.config(state='normal', text="开始合并", bg="#4CAF50"))

def main():
    root = tk.Tk()
    app = PDFMergerApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()