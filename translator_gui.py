"""
文档翻译工具 - 统一GUI界面
功能：将Word和Excel中的中文翻译为英文
支持加密文档（需要先手动打开并解锁）
"""

import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext
import shutil
from pathlib import Path
import win32com.client
from win32com.client import gencache
import pythoncom  # 需要初始化 COM
import re
import os
import sys
import threading
from dotenv import load_dotenv
from openai import OpenAI


def get_exe_dir():
    """获取程序所在目录（无论是 .py 还是打包后的 .exe）"""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    else:
        return Path(__file__).parent


# 配置文件路径
ENV_PATH = get_exe_dir() / '.env'


def create_default_env():
    """创建默认的 .env 配置文件"""
    default_content = """# 翻译工具 API 配置文件
# 请填写您的 API 密钥和配置

# API 密钥（必填）
OPENAI_API_KEY=your-api-key-here

# API 地址（默认使用 DeepSeek）
OPENAI_BASE_URL=https://api.deepseek.com

# 模型名称
MODEL_NAME=deepseek-chat
"""
    with open(ENV_PATH, 'w', encoding='utf-8') as f:
        f.write(default_content)


def load_config():
    """加载配置"""
    if not ENV_PATH.exists():
        create_default_env()
        return None
    
    load_dotenv(ENV_PATH)
    api_key = os.getenv('OPENAI_API_KEY')
    
    if not api_key or api_key == 'your-api-key-here':
        return None
    
    return {
        'api_key': api_key,
        'base_url': os.getenv('OPENAI_BASE_URL', 'https://api.deepseek.com'),
        'model_name': os.getenv('MODEL_NAME', 'deepseek-chat')
    }


def contains_chinese(text: str) -> bool:
    """检测文本是否包含中文字符"""
    if text is None:
        return False
    pattern = re.compile(r'[\u4e00-\u9fff]')
    return bool(pattern.search(str(text)))


class TranslatorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("文档翻译工具")
        self.root.geometry("600x550")  # 加大窗口
        self.root.resizable(True, True)  # 允许调整大小
        
        # 配置
        self.config = None
        self.client = None
        self.total_tokens = {'prompt': 0, 'completion': 0, 'total': 0}
        
        self.setup_ui()
        self.clean_com_cache() # 启动时尝试清理缓存
        self.check_config()
    
    def setup_ui(self):
        """设置界面"""
        # 标题
        title_label = tk.Label(self.root, text="文档翻译工具", font=("微软雅黑", 20, "bold"))
        title_label.pack(pady=15)
        
        # 配置状态区域
        self.config_frame = tk.Frame(self.root)
        self.config_frame.pack(pady=5)
        
        self.config_status = tk.Label(self.config_frame, text="检查配置中...", font=("微软雅黑", 11))
        self.config_status.pack()
        
        self.config_btn = tk.Button(self.config_frame, text="打开配置文件", 
                                     font=("微软雅黑", 10), command=self.open_config)
        self.config_btn.pack(pady=5)
        
        # 分隔线
        ttk.Separator(self.root, orient='horizontal').pack(fill='x', padx=20, pady=10)
        
        # 翻译按钮区域
        btn_frame = tk.Frame(self.root)
        btn_frame.pack(pady=15)
        
        self.word_btn = tk.Button(btn_frame, text="翻译 Word 文档", 
                                   font=("微软雅黑", 14), width=18, height=2,
                                   bg="#4a90d9", fg="white",
                                   command=lambda: self.start_translate('word'))
        self.word_btn.pack(side='left', padx=15)
        
        self.excel_btn = tk.Button(btn_frame, text="翻译 Excel 文档", 
                                    font=("微软雅黑", 14), width=18, height=2,
                                    bg="#5cb85c", fg="white",
                                    command=lambda: self.start_translate('excel'))
        self.excel_btn.pack(side='left', padx=15)
        
        # 进度区域
        self.progress_frame = tk.Frame(self.root)
        self.progress_frame.pack(pady=10, fill='x', padx=20)
        
        self.progress_label = tk.Label(self.progress_frame, text="就绪", 
                                        font=("微软雅黑", 11), fg="gray")
        self.progress_label.pack()
        
        self.progress_bar = ttk.Progressbar(self.progress_frame, mode='indeterminate', length=500)
        self.progress_bar.pack(pady=5)
        
        # 日志区域 - 使用 scrolledtext 并增大高度
        log_label = tk.Label(self.root, text="翻译日志：", font=("微软雅黑", 10), anchor='w')
        log_label.pack(fill='x', padx=20)
        
        log_frame = tk.Frame(self.root)
        log_frame.pack(pady=5, fill='both', expand=True, padx=20)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=12, width=70, 
                                                   font=("Consolas", 10), wrap=tk.WORD)
        self.log_text.pack(fill='both', expand=True)
        
        # 使用说明
        note_frame = tk.Frame(self.root)
        note_frame.pack(pady=10, fill='x', padx=20)
        
        note1 = tk.Label(note_frame, text="⚠️ 使用前请先手动打开需要翻译的文档", 
                        font=("微软雅黑", 10), fg="#d9534f")
        note1.pack()
        
        note2 = tk.Label(note_frame, text="💡 Word表格前后需要有空行，否则翻译可能错位", 
                        font=("微软雅黑", 9), fg="gray")
        note2.pack()
    
    def check_config(self):
        """检查配置"""
        self.config = load_config()
        
        if self.config is None:
            self.config_status.config(text="❌ 未配置 API 密钥", fg="red")
            self.word_btn.config(state='disabled')
            self.excel_btn.config(state='disabled')
            self.log("⚠️ 请点击「打开配置文件」，填写 API 密钥后重启程序")
            self.log(f"配置文件位置: {ENV_PATH}")
        else:
            self.config_status.config(text="✅ API 已配置", fg="green")
            self.word_btn.config(state='normal')
            self.excel_btn.config(state='normal')
            self.client = OpenAI(
                api_key=self.config['api_key'],
                base_url=self.config['base_url']
            )
            self.log("✅ 配置加载成功")
            self.log(f"API: {self.config['base_url']}")
            self.log(f"模型: {self.config['model_name']}")
            self.log("准备就绪，请打开文档后点击翻译按钮")
    
    def open_config(self):
        """打开配置文件"""
        if not ENV_PATH.exists():
            create_default_env()
        os.startfile(str(ENV_PATH))
        messagebox.showinfo("提示", f"请编辑配置文件后关闭并重启程序\n\n配置文件位置:\n{ENV_PATH}")
    
    def log(self, message):
        """添加日志"""
        self.log_text.insert('end', message + '\n')
        self.log_text.see('end')
        self.root.update()
    
    def translate_to_english(self, chinese_text: str) -> tuple:
        """调用API翻译"""
        try:
            response = self.client.chat.completions.create(
                model=self.config['model_name'],
                messages=[
                    {
                        "role": "system",
                        "content": "You are a professional translator. Translate the following Chinese text to English. Only output the translation, no explanations."
                    },
                    {"role": "user", "content": chinese_text}
                ],
                temperature=0.3
            )
            translated = response.choices[0].message.content.strip()
            usage = response.usage
            tokens = {
                'prompt': usage.prompt_tokens,
                'completion': usage.completion_tokens,
                'total': usage.total_tokens
            }
            return translated, tokens
        except Exception as e:
            return f"[Error: {e}]", {'prompt': 0, 'completion': 0, 'total': 0}
    
    def start_translate(self, doc_type):
        """开始翻译（在新线程中）"""
        self.word_btn.config(state='disabled')
        self.excel_btn.config(state='disabled')
        self.progress_bar.start()
        self.total_tokens = {'prompt': 0, 'completion': 0, 'total': 0}
        self.log_text.delete('1.0', 'end')  # 清空日志
        
        thread = threading.Thread(target=self.do_translate, args=(doc_type,))
        thread.daemon = True
        thread.start()
    
    def do_translate(self, doc_type):
        """执行翻译"""
        try:
            # 在新线程中需要初始化 COM（使用 STA 模式以支持 GetActiveObject）
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
            
            if doc_type == 'word':
                self.translate_word()
            else:
                self.translate_excel()
        except Exception as e:
            self.log(f"❌ 翻译出错: {e}")
            import traceback
            self.log(traceback.format_exc())
        finally:
            pythoncom.CoUninitialize()
            self.progress_bar.stop()
            self.word_btn.config(state='normal')
            self.excel_btn.config(state='normal')
            self.progress_label.config(text="就绪")
            
            # 显示 token 统计
            self.log(f"\n{'='*50}")
            self.log(f"📊 Token 统计:")
            self.log(f"   输入: {self.total_tokens['prompt']:,}")
            self.log(f"   输出: {self.total_tokens['completion']:,}")
            self.log(f"   总计: {self.total_tokens['total']:,}")
    
    def clean_com_cache(self):
        """清理 COM 缓存"""
        try:
            # 尝试清理 win32com 缓存
            if hasattr(sys.modules[__name__], '__file__'):
                f = os.path.abspath(sys.modules[__name__].__file__)
            else:
                f = sys.executable
            
            # 简单的清理尝试
            try:
                win32com.client.gencache.is_readonly = False
                win32com.client.gencache.Rebuild()
            except:
                pass
        except:
            pass

    def get_word_app(self):
        """获取 Word 应用程序实例"""
        try:
            # 尝试获取活动实例
            return win32com.client.GetActiveObject("Word.Application")
        except Exception as e:
            # 如果是 MK_E_UNAVAILABLE (-2147221021)，说明有实例但无法连接
            # 可能是权限问题或对话框阻塞
            error_code = getattr(e, 'hresult', 0)
            if error_code == -2147221021: # 0x800401E3
                raise Exception("Word 已打开但无法响应连接请求。\n请检查：\n1. Word 是否有未关闭的对话框\n2. 是否以管理员权限运行了 Word\n3. Word 是否正在编辑中（如单元格编辑模式）")
            raise e

    def translate_word(self):
        """翻译Word文档"""
        self.log("开始翻译 Word 文档...")
        self.progress_label.config(text="正在连接 Word...")
        
        try:
            word = self.get_word_app()
            if word.Documents.Count == 0:
                self.log("❌ Word 已打开但没有打开任何文档")
                messagebox.showerror("错误", "Word 已打开但没有打开任何文档\n请先打开需要翻译的文档")
                return
            doc = word.ActiveDocument
            self.log(f"✅ 已连接: {doc.Name}")
        except Exception as e:
            self.log(f"❌ 无法连接到 Word: {e}")
            msg = str(e)
            if "无法响应连接请求" in msg:
                messagebox.showerror("连接错误", msg)
            else:
                messagebox.showerror("错误", f"无法连接到 Word\n{msg}\n\n建议：\n1. 请确保 Word 已打开\n2. 尝试重启 Word\n3. 尝试重启本程序")
            return
        
        count = 0
        
        # 处理表格
        if doc.Tables.Count > 0:
            self.log(f"\n处理 {doc.Tables.Count} 个表格...")
            for table_idx in range(1, doc.Tables.Count + 1):
                table = doc.Tables(table_idx)
                for row_idx in range(1, table.Rows.Count + 1):
                    for col_idx in range(1, table.Columns.Count + 1):
                        try:
                            cell = table.Cell(row_idx, col_idx)
                            cell_text = cell.Range.Text.rstrip('\r\x07').strip()
                            
                            if cell_text and contains_chinese(cell_text):
                                self.progress_label.config(text=f"翻译表格 {table_idx} [{row_idx},{col_idx}]")
                                
                                translated, tokens = self.translate_to_english(cell_text)
                                self.total_tokens['prompt'] += tokens['prompt']
                                self.total_tokens['completion'] += tokens['completion']
                                self.total_tokens['total'] += tokens['total']
                                
                                cell_range = cell.Range
                                cell_range.MoveEnd(1, -1)
                                cell_range.Collapse(0)
                                insert_pos = cell_range.Start
                                cell_range.InsertAfter(f"\n{translated}")
                                
                                try:
                                    doc.Range(insert_pos + 1, insert_pos + 1 + len(translated) + 1).Font.Color = 16711680
                                except:
                                    pass
                                
                                count += 1
                                self.log(f"  [{row_idx},{col_idx}] {cell_text[:15]}... → {translated[:15]}...")
                        except:
                            continue
        
        # 处理正文段落
        def is_in_table(para_range):
            try:
                _ = para_range.Cells.Count
                return True
            except:
                return False
        
        body_paragraphs = []
        for i, para in enumerate(list(doc.Paragraphs)):
            text = para.Range.Text.strip()
            if text and not is_in_table(para.Range) and contains_chinese(text):
                body_paragraphs.append((i, para, text))
        
        if body_paragraphs:
            self.log(f"\n处理 {len(body_paragraphs)} 个正文段落...")
            for i, para, text in reversed(body_paragraphs):
                self.progress_label.config(text=f"翻译段落 {i+1}")
                
                translated, tokens = self.translate_to_english(text)
                self.total_tokens['prompt'] += tokens['prompt']
                self.total_tokens['completion'] += tokens['completion']
                self.total_tokens['total'] += tokens['total']
                
                end_range = para.Range
                end_range.Collapse(0)
                insert_pos = end_range.Start
                end_range.InsertAfter(f"\r{translated}\r")
                
                try:
                    doc.Range(insert_pos + 1, insert_pos + 1 + len(translated)).Font.Color = 16711680
                except:
                    pass
                
                count += 1
                self.log(f"  段落{i+1}: {text[:15]}... → {translated[:15]}...")
        
        self.log(f"\n✅ Word 翻译完成！共翻译 {count} 处")
        self.progress_label.config(text=f"完成！翻译 {count} 处")
        messagebox.showinfo("完成", f"Word 翻译完成！\n共翻译 {count} 处\n\n请手动保存文档")
    
    def translate_excel(self):
        """翻译Excel文档"""
        self.log("开始翻译 Excel 文档...")
        self.progress_label.config(text="正在连接 Excel...")
        
        try:
            excel = win32com.client.GetActiveObject("Excel.Application")
            if excel.Workbooks.Count == 0:
                self.log("❌ Excel 已打开但没有打开任何工作簿")
                messagebox.showerror("错误", "Excel 已打开但没有打开任何工作簿\n请先打开需要翻译的文档")
                return
            sheet = excel.ActiveSheet
            self.log(f"✅ 已连接: {excel.ActiveWorkbook.Name}")
            self.log(f"   工作表: {sheet.Name}")
        except Exception as e:
            self.log(f"❌ 无法连接到 Excel: {e}")
            self.log("请确保 Excel 已经打开并且有工作簿处于活动状态")
            messagebox.showerror("错误", "无法连接到 Excel\n请确保 Excel 已打开并有工作簿处于活动状态")
            return
        
        used_range = sheet.UsedRange
        total_cells = used_range.Cells.Count
        processed_merge_areas = set()
        count = 0
        
        self.log(f"\n扫描 {total_cells} 个单元格...")
        
        for idx, cell in enumerate(used_range.Cells, 1):
            if idx % 50 == 0:
                self.progress_label.config(text=f"处理单元格 {idx}/{total_cells}")
            
            try:
                if cell.Value is None:
                    continue
                
                cell_value = str(cell.Value).strip()
                if not cell_value:
                    continue
                
                # 跳过数字
                try:
                    float(cell_value)
                    continue
                except ValueError:
                    pass
                
                # 处理合并单元格
                if cell.MergeCells:
                    merge_addr = cell.MergeArea.Address
                    if merge_addr in processed_merge_areas:
                        continue
                    processed_merge_areas.add(merge_addr)
                    cell = cell.MergeArea.Cells(1, 1)
                    cell_value = str(cell.Value).strip() if cell.Value else ""
                
                if contains_chinese(cell_value):
                    translated, tokens = self.translate_to_english(cell_value)
                    self.total_tokens['prompt'] += tokens['prompt']
                    self.total_tokens['completion'] += tokens['completion']
                    self.total_tokens['total'] += tokens['total']
                    
                    cell.Value = f"{cell_value}\n{translated}"
                    cell.WrapText = True
                    
                    count += 1
                    self.log(f"  {cell.Address}: {cell_value[:15]}... → {translated[:15]}...")
            except:
                continue
        
        # 调整行高
        try:
            used_range.Rows.AutoFit()
        except:
            pass
        
        self.log(f"\n✅ Excel 翻译完成！共翻译 {count} 个单元格")
        self.progress_label.config(text=f"完成！翻译 {count} 个单元格")
        messagebox.showinfo("完成", f"Excel 翻译完成！\n共翻译 {count} 个单元格\n\n请手动保存文档")


def main():
    """主函数"""
    root = tk.Tk()
    app = TranslatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    exit_code = 0
    try:
        main()
    except SystemExit as e:
        exit_code = e.code if e.code else 0
    except KeyboardInterrupt:
        print("\n程序被用户中断")
        exit_code = 130
    except Exception as e:
        print(f"错误: {e}")
        import traceback
        traceback.print_exc()
        exit_code = 1
    finally:
        print("\n" + "=" * 60)
        input("按 Enter 键退出程序...")
        raise SystemExit(exit_code)
