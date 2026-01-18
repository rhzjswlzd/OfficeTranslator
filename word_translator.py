"""
Word文档中文翻译程序
功能：连接已打开的Word文档，将中文段落翻译为英文并插入原文下方
注意：需要Word文档已经打开（支持加密文件），程序不会尝试打开文件

【重要使用说明】
1. 必须先手动打开Word文档（手动输入密码解锁）
2. 表格前后必须有空行，否则翻译可能错位到表格内
3. 运行程序前请确保文档已保存备份
4. 翻译完成后需要手动保存文档
"""

import win32com.client
import re
import os
from pathlib import Path
from dotenv import load_dotenv
from openai import OpenAI

# 加载 .env 配置文件
env_path = Path(__file__).parent / '.env'
load_dotenv(env_path)

# ============ 从环境变量读取配置 ============
OPENAI_API_KEY = os.getenv('OPENAI_API_KEY')
OPENAI_BASE_URL = os.getenv('OPENAI_BASE_URL', 'https://api.deepseek.com')
MODEL_NAME = os.getenv('MODEL_NAME', 'deepseek-chat')

# 翻译格式设置
TRANSLATION_PREFIX = ""  # 翻译段落的前缀
ADD_BLANK_LINE = True  # 是否在翻译后添加空行分隔


def contains_chinese(text: str) -> bool:
    """检测文本是否包含中文字符"""
    pattern = re.compile(r'[\u4e00-\u9fff]')
    return bool(pattern.search(text))


def translate_to_english(client: OpenAI, chinese_text: str) -> tuple:
    """调用LLM API将中文翻译为英文，返回 (翻译结果, token使用量)"""
    try:
        response = client.chat.completions.create(
            model=MODEL_NAME,
            messages=[
                {
                    "role": "system",
                    "content": "You are a professional translator. Translate the following Chinese text to English. Only output the translation, no explanations or additional text."
                },
                {
                    "role": "user",
                    "content": chinese_text
                }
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
        print(f"翻译出错: {e}")
        return f"[Translation Error: {str(e)}]", {'prompt': 0, 'completion': 0, 'total': 0}


def get_active_word_document():
    """获取当前活动的Word文档"""
    try:
        word = win32com.client.GetActiveObject("Word.Application")
        
        if word.Documents.Count == 0:
            print("错误：Word已打开但没有打开任何文档")
            return None, None
        
        doc = word.ActiveDocument
        print(f"已连接到文档: {doc.Name}")
        return word, doc
    
    except Exception as e:
        print(f"无法连接到Word: {e}")
        print("请确保Word已经打开并且有文档处于活动状态")
        return None, None


def is_in_table(para_range):
    """检查段落是否在表格内"""
    try:
        _ = para_range.Cells.Count
        return True
    except:
        return False


def translate_table_cells(doc, client):
    """单独处理表格中的单元格"""
    translated_count = 0
    total_tokens = {'prompt': 0, 'completion': 0, 'total': 0}
    
    if doc.Tables.Count == 0:
        return 0, total_tokens
    
    print(f"\n正在处理 {doc.Tables.Count} 个表格...")
    
    for table_idx in range(1, doc.Tables.Count + 1):
        table = doc.Tables(table_idx)
        print(f"  处理表格 {table_idx}...")
        
        for row_idx in range(1, table.Rows.Count + 1):
            for col_idx in range(1, table.Columns.Count + 1):
                try:
                    cell = table.Cell(row_idx, col_idx)
                    cell_text = cell.Range.Text
                    cell_text = cell_text.rstrip('\r\x07').strip()
                    
                    if cell_text and contains_chinese(cell_text):
                        print(f"    翻译单元格 [{row_idx},{col_idx}]...")
                        
                        translated_text, tokens = translate_to_english(client, cell_text)
                        
                        total_tokens['prompt'] += tokens['prompt']
                        total_tokens['completion'] += tokens['completion']
                        total_tokens['total'] += tokens['total']
                        
                        cell_range = cell.Range
                        cell_range.MoveEnd(1, -1)
                        cell_range.Collapse(0)
                        
                        insert_text = f"\n{TRANSLATION_PREFIX}{translated_text}"
                        insert_pos = cell_range.Start
                        cell_range.InsertAfter(insert_text)
                        
                        # 设置翻译文本为蓝色
                        try:
                            translation_range = doc.Range(insert_pos + 1, insert_pos + 1 + len(insert_text))
                            translation_range.Font.Color = 16711680
                        except:
                            pass
                        
                        translated_count += 1
                        print(f"      原文: {cell_text[:30]}...")
                        print(f"      译文: {translated_text[:30]}...")
                        
                except Exception as e:
                    continue
    
    return translated_count, total_tokens


def translate_body_paragraphs(doc, client):
    """处理正文段落（不在表格内的段落）"""
    translated_count = 0
    total_tokens = {'prompt': 0, 'completion': 0, 'total': 0}
    
    body_paragraphs = []
    paragraphs = list(doc.Paragraphs)
    
    for i, para in enumerate(paragraphs):
        text = para.Range.Text.strip()
        if not text or text == '\r':
            continue
        
        if is_in_table(para.Range):
            continue
        
        if contains_chinese(text):
            body_paragraphs.append((i, para, text))
    
    if not body_paragraphs:
        return 0, total_tokens
    
    print(f"\n正在处理 {len(body_paragraphs)} 个正文段落...")
    
    for i, para, text in reversed(body_paragraphs):
        print(f"  翻译正文段落 {i + 1}...")
        
        translated_text, tokens = translate_to_english(client, text)
        
        total_tokens['prompt'] += tokens['prompt']
        total_tokens['completion'] += tokens['completion']
        total_tokens['total'] += tokens['total']
        
        insert_text = f"{TRANSLATION_PREFIX}{translated_text}"
        if ADD_BLANK_LINE:
            insert_text += "\r"
        
        end_range = para.Range
        end_range.Collapse(0)
        insert_pos = end_range.Start
        end_range.InsertAfter(f"\r{insert_text}")
        
        # 设置翻译段落为蓝色
        try:
            doc_range = doc.Range(insert_pos + 1, insert_pos + 1 + len(insert_text))
            doc_range.Font.Color = 16711680
        except:
            pass
        
        translated_count += 1
        print(f"    原文: {text[:50]}...")
        print(f"    译文: {translated_text[:50]}...")
    
    return translated_count, total_tokens


def translate_document():
    """主函数：翻译文档中的中文段落"""
    
    word, doc = get_active_word_document()
    if doc is None:
        return
    
    client = OpenAI(
        api_key=OPENAI_API_KEY,
        base_url=OPENAI_BASE_URL
    )
    
    table_count, table_tokens = translate_table_cells(doc, client)
    body_count, body_tokens = translate_body_paragraphs(doc, client)
    
    total_tokens = {
        'prompt': table_tokens['prompt'] + body_tokens['prompt'],
        'completion': table_tokens['completion'] + body_tokens['completion'],
        'total': table_tokens['total'] + body_tokens['total']
    }
    
    total = table_count + body_count
    print(f"\n{'='*50}")
    print(f"翻译完成！")
    print(f"  表格单元格: {table_count} 个")
    print(f"  正文段落: {body_count} 个")
    print(f"  总计: {total} 个")
    print(f"\n📊 Token 使用统计：")
    print(f"  输入 tokens: {total_tokens['prompt']:,}")
    print(f"  输出 tokens: {total_tokens['completion']:,}")
    print(f"  总计 tokens: {total_tokens['total']:,}")
    print(f"{'='*50}")
    print("⚠️  请检查文档并手动保存")


def preview_document():
    """预览模式：显示将要翻译的内容"""
    word, doc = get_active_word_document()
    if doc is None:
        return 0, 0
    
    table_cells = 0
    for table_idx in range(1, doc.Tables.Count + 1):
        table = doc.Tables(table_idx)
        for row_idx in range(1, table.Rows.Count + 1):
            for col_idx in range(1, table.Columns.Count + 1):
                try:
                    cell = table.Cell(row_idx, col_idx)
                    cell_text = cell.Range.Text.rstrip('\r\x07').strip()
                    if cell_text and contains_chinese(cell_text):
                        table_cells += 1
                except:
                    continue
    
    body_paragraphs = []
    paragraphs = list(doc.Paragraphs)
    
    for i, para in enumerate(paragraphs):
        text = para.Range.Text.strip()
        if not text or text == '\r':
            continue
        if is_in_table(para.Range):
            continue
        if contains_chinese(text):
            body_paragraphs.append((i + 1, text[:80]))
    
    print(f"\n{'='*60}")
    print(f"文档统计：")
    print(f"  表格数量: {doc.Tables.Count}")
    print(f"  含中文的表格单元格: {table_cells} 个")
    print(f"  含中文的正文段落: {len(body_paragraphs)} 个")
    print(f"{'='*60}")
    
    if body_paragraphs:
        print("\n正文段落预览（前10个）：")
        for idx, text in body_paragraphs[:10]:
            print(f"  第 {idx} 段: {text}...")
    
    return table_cells, len(body_paragraphs)


if __name__ == "__main__":
    print("=" * 60)
    print(" " * 15 + "Word文档中文翻译工具")
    print("=" * 60)
    
    # 检查 API 配置
    if not OPENAI_API_KEY:
        print("\n❌ 错误：未找到 API 密钥！")
        print("请在 .env 文件中配置 OPENAI_API_KEY")
        exit(1)
    
    print("\n⚠️  使用前请注意：")
    print("  1. Word文档必须已经打开（手动输入密码解锁）")
    print("  2. 建议先备份文档")
    print("  3. 【重要】表格前后必须有空行，否则翻译可能错位")
    print("  4. 翻译文本将显示为蓝色")
    print("  5. 翻译完成后需要手动保存文档")
    print("\n" + "=" * 60)
    
    table_count, body_count = preview_document()
    total = table_count + body_count
    
    if total > 0:
        print("\n" + "=" * 60)
        choice = input(f"是否开始翻译这 {total} 个内容？(y/n): ")
        if choice.lower() == 'y':
            translate_document()
        else:
            print("已取消")
    else:
        print("\n没有找到需要翻译的中文内容")
