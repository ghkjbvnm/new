import re
import tkinter as tk
from tkinter import scrolledtext, messagebox
from docx import Document
from docx.shared import Pt, Inches
from docx.oxml.ns import qn
from datetime import datetime
import os
import threading
import pyperclip


class TextToWordConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("文本转Word工具")
        self.root.geometry("800x600")

        # 创建界面（先创建界面，这样才能初始化 status_var）
        self.create_widgets()

        # 启动全局热键监听线程
        self.start_global_hotkey()

        # 设置窗口置顶并最小化到托盘（可选）
        # self.root.attributes('-topmost', True)
    
    def create_widgets(self):
        # 标签
        label = tk.Label(self.root, text="请粘贴文本内容: (快捷键 Shift+1: 粘贴并导出)", font=("Arial", 12))
        label.pack(pady=10)
        
        # 文本框
        self.text_area = scrolledtext.ScrolledText(
            self.root,
            wrap=tk.WORD,
            width=90,
            height=25,
            font=("SimSun", 11)  # 使用宋体
        )
        self.text_area.pack(padx=20, pady=10)
        
        # 按钮框架
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=10)
        
        # 导出按钮
        export_button = tk.Button(
            button_frame,
            text="导出为Word文档",
            command=self.export_to_word,
            font=("Arial", 11),
            bg="#4CAF50",
            fg="white",
            padx=20,
            pady=8
        )
        export_button.pack(side=tk.LEFT, padx=10)
        
        # 清除按钮
        clear_button = tk.Button(
            button_frame,
            text="清除内容",
            command=self.clear_text,
            font=("Arial", 11),
            bg="#f44336",
            fg="white",
            padx=20,
            pady=8
        )
        clear_button.pack(side=tk.LEFT, padx=10)
        
        # 状态栏
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        status_bar = tk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
    
    def clear_text(self):
        self.text_area.delete(1.0, tk.END)
        self.status_var.set("内容已清除")
    
    def extract_info(self, text):
        """提取时间、发布方和标题"""
        time_match = None
        publisher_match = None
        title_match = None
        
        lines = text.split('\n')
        
        for i, line in enumerate(lines):
            line = line.strip()
            if not line:
                continue
            
            # 提取时间（多种格式）
            if not time_match:
                time_patterns = [
                    r'(\d{4}[-年]\d{1,2}[-月]\d{1,2}日?\s+\d{1,2}:\d{2}:\d{2})',
                    r'(\d{4}[-年]\d{1,2}[-月]\d{1,2}日?)',
                    r'发表时间[：:]\s*(\d{4}[-年]\d{1,2}[-月]\d{1,2}日?\s+\d{1,2}:\d{2}:\d{2})',
                    r'发布时间[：:]\s*(\d{4}[-年]\d{1,2}[-月]\d{1,2}日?\s+\d{1,2}:\d{2}:\d{2})',
                    r'时间[：:]\s*(\d{4}[-年]\d{1,2}[-月]\d{1,2}日?)',
                ]
                for pattern in time_patterns:
                    match = re.search(pattern, line)
                    if match:
                        time_match = match.group(1)
                        # 标准化时间格式
                        time_match = time_match.replace('年', '-').replace('月', '-').replace('日', '')
                        time_match = time_match[:10]  # 只保留日期部分 YYYY-MM-DD
                        break
            
            # 提取发布方
            if not publisher_match:
                publisher_patterns = [
                    r'来源[：:]\s*(.+?)(?:\s|$)',
                    r'发布方[：:]\s*(.+?)(?:\s|$)',
                    r'作者[：:]\s*(.+?)(?:\s|$)',
                    r'^(.{2,30})(?:关于|就|对|关于印发|关于印发).*?(?:的通知|的意见|的决定|的公告|的函|的批复)',
                ]
                for pattern in publisher_patterns:
                    match = re.search(pattern, line)
                    if match:
                        publisher = match.group(1).strip()
                        # 过滤掉明显的标题关键词
                        if not any(kw in publisher for kw in ['关于', '通知', '意见', '决定', '公告', '函', '批复']):
                            publisher_match = publisher
                            break
            
            # 提取标题
            if not title_match:
                title_patterns = [
                    r'^(.{5,100}?(?:关于|就|对|关于印发|关于印发).*?(?:的通知|的意见|的决定|的公告|的函|的批复))$',
                    r'^(.{5,100}?通知)$',
                    r'^(.{5,100}?意见)$',
                    r'^(.{5,100}?公告)$',
                    r'^(.{5,100}?函)$',
                    r'^(.{5,100}?批复)$',
                ]
                for pattern in title_patterns:
                    match = re.search(pattern, line)
                    if match:
                        title = match.group(1).strip()
                        # 确保标题不是发布方
                        if publisher_match and publisher_match in title and len(title) <= len(publisher_match) + 10:
                            continue
                        if len(title) > 5 and len(title) < 200:
                            title_match = title
                            break
        
        # 如果没有找到发布方，尝试从标题或第一行提取
        if not publisher_match:
            for line in lines:
                line = line.strip()
                if line and not time_match and '关于' in line:
                    # 尝试提取发布方（标题开头部分）
                    parts = line.split('关于')
                    if len(parts) > 1 and len(parts[0]) > 2 and len(parts[0]) < 30:
                        publisher_match = parts[0].strip()
                        break
        
        # 如果仍然没有找到，使用默认值
        if not time_match:
            time_match = datetime.now().strftime("%Y%m%d")
        
        if not publisher_match:
            publisher_match = "未发布"
        
        if not title_match:
            # 使用第一行非空内容作为标题
            for line in lines:
                line = line.strip()
                if line and len(line) > 0:
                    title_match = line[:50]  # 限制长度
                    break
        
        if not title_match:
            title_match = "无标题"
        
        return time_match, publisher_match, title_match
    
    def sanitize_filename(self, name):
        """清理文件名中的非法字符"""
        # 移除或替换非法字符
        illegal_chars = ['<', '>', ':', '"', '/', '\\', '|', '?', '*', '\n', '\r', '\t']
        for char in illegal_chars:
            name = name.replace(char, '_')
        # 移除首尾空格和点
        name = name.strip(' .')
        # 限制长度
        if len(name) > 50:
            name = name[:50]
        return name if name else "未命名"
    
    def export_to_word(self):
        text = self.text_area.get(1.0, tk.END).strip()

        if not text:
            messagebox.showwarning("警告", "请先输入或粘贴文本内容！")
            return

        try:
            # 提取信息
            time_str, publisher, title = self.extract_info(text)

            # 清理文件名
            clean_time = time_str.replace('-', '')
            clean_publisher = self.sanitize_filename(publisher)
            clean_title = self.sanitize_filename(title)

            # 生成文件名
            filename = f"{clean_time}_{clean_publisher}_{clean_title}.docx"

            # 创建Word文档
            doc = Document()

            # 设置默认字体为宋体
            doc.styles['Normal'].font.name = '宋体'
            doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            doc.styles['Normal'].font.size = Pt(11)

            # 添加标题
            if title and title != "无标题":
                title_para = doc.add_paragraph()
                title_run = title_para.add_run(title)
                title_run.font.name = '黑体'
                title_run.font.size = Pt(16)
                title_run.font.bold = True
                title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                title_para.alignment = 1  # 居中
                doc.add_paragraph()

            # 添加内容
            paragraphs = text.split('\n')
            for para in paragraphs:
                para = para.strip()
                if para:
                    doc.add_paragraph(para)

            # 保存文档
            doc.save(filename)

            # 清空文本框
            self.text_area.delete(1.0, tk.END)
            self.status_var.set(f"成功导出: {filename}")

        except Exception as e:
            error_msg = f"导出失败: {str(e)}"
            self.status_var.set(error_msg)
            messagebox.showerror("错误", error_msg)

    def quick_export(self, event=None):
        """快捷键 Ctrl+1: 粘贴 + 导出Word 一步执行"""
        # 在主线程中执行
        self.root.after(0, self._quick_export_main)

    def _quick_export_main(self):
        """在主线程中执行的快速导出"""
        try:
            # 从剪贴板获取文本
            clipboard_text = pyperclip.paste()
            if not clipboard_text or not clipboard_text.strip():
                self.status_var.set("剪贴板为空，无法导出")
                return

            # 将文本放入文本框
            self.text_area.delete(1.0, tk.END)
            self.text_area.insert(1.0, clipboard_text)
            self.status_var.set("已获取剪贴板内容，正在导出...")

            # 延迟一下让界面更新，然后导出
            self.root.after(100, self.export_to_word)
        except Exception as e:
            self.status_var.set(f"获取剪贴板失败: {str(e)}")

    def start_global_hotkey(self):
        """启动全局热键监听"""
        try:
            import keyboard

            def on_hotkey():
                """全局热键回调"""
                self.quick_export()

            # 注册全局热键 Shift+1
            keyboard.add_hotkey('shift+1', on_hotkey)

            self.status_var.set("全局热键 Shift+1 已启用 (可在任意界面使用)")

            # 在后台线程中保持监听
            def keep_alive():
                while True:
                    keyboard.wait('shift+1')

            threading.Thread(target=keep_alive, daemon=True).start()

        except ImportError:
            self.status_var.set("未安装keyboard库，仅支持窗口内 Shift+1")
            # 回退到窗口内快捷键
            self.root.bind('<Shift-1>', self.quick_export)
        except Exception as e:
            self.status_var.set(f"全局热键启动失败: {str(e)}，使用窗口内 Shift+1")
            # 回退到窗口内快捷键
            self.root.bind('<Shift-1>', self.quick_export)


def main():
    root = tk.Tk()
    app = TextToWordConverter(root)
    root.mainloop()


if __name__ == "__main__":
    main()
