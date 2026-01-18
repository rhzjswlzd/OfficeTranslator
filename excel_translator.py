"""
Excel文档中文翻译程序
功能：连接已打开的Excel文档，将中文翻译为英文并追加在原单元格内（换行后）
注意：需要Excel文档已经打开（支持加密文件），程序不会尝试打开文件

【重要使用说明】
1. 必须先手动打开Excel文档（如有密码先解锁）
2. 翻译会追加在原单元格内部（换行后），单元格会自动变高
3. 运行程序前请确保文档已保存备份
4. 翻译完成后需要手动保存文档
5. 只翻译当前活动工作表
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
TRANSLATION_PREFIX = ""  # 翻译内容的前缀
AUTO_ADJUST_ROW_HEIGHT = True  # 是否自动调整行高
SKIP_FORMULAS = True  # 是否跳过公式单元格
SKIP_NUMBERS = True  # 是否跳过纯数字单元格


def contains_chinese(text: str) -> bool:
    """检测文本是否包含中文字符"""
    if text is None:
        return False
    pattern = re.compile(r'[\u4e00-\u9fff]')
    return bool(pattern.search(str(text)))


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


def get_active_excel_workbook():
    """获取当前活动的Excel工作簿"""
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        
        if excel.Workbooks.Count == 0:
            print("错误：Excel已打开但没有打开任何工作簿")
            return None, None, None
        
        workbook = excel.ActiveWorkbook
        sheet = excel.ActiveSheet
        
        print(f"已连接到工作簿: {workbook.Name}")
        print(f"当前工作表: {sheet.Name}")
        return excel, workbook, sheet
    
    except Exception as e:
        print(f"无法连接到Excel: {e}")
        print("请确保Excel已经打开并且有工作簿处于活动状态")
        return None, None, None


def is_formula_cell(cell):
    """检测单元格是否包含公式"""
    try:
        formula = cell.Formula
        return formula and str(formula).startswith("=")
    except:
        return False


def translate_sheet(sheet, client):
    """翻译工作表中的所有中文单元格"""
    
    try:
        used_range = sheet.UsedRange
    except:
        print("无法获取工作表内容区域")
        return 0, {'prompt': 0, 'completion': 0, 'total': 0}
    
    processed_merge_areas = set()
    translated_count = 0
    total_cells = used_range.Cells.Count
    total_tokens = {'prompt': 0, 'completion': 0, 'total': 0}
    
    print(f"\n工作表共有 {total_cells} 个单元格在使用范围内")
    print("开始处理...")
    
    for idx, cell in enumerate(used_range.Cells, 1):
        if idx % 100 == 0:
            print(f"  处理进度: {idx}/{total_cells}...")
        
        try:
            if cell.Value is None:
                continue
            
            cell_value = str(cell.Value).strip()
            if not cell_value:
                continue
            
            if SKIP_NUMBERS:
                try:
                    float(cell_value)
                    continue
                except ValueError:
                    pass
            
            if SKIP_FORMULAS and is_formula_cell(cell):
                continue
            
            if cell.MergeCells:
                merge_addr = cell.MergeArea.Address
                if merge_addr in processed_merge_areas:
                    continue
                processed_merge_areas.add(merge_addr)
                cell = cell.MergeArea.Cells(1, 1)
                cell_value = str(cell.Value).strip() if cell.Value else ""
                if not cell_value:
                    continue
            
            if contains_chinese(cell_value):
                print(f"  翻译单元格 {cell.Address}: {cell_value[:30]}...")
                
                translated_text, tokens = translate_to_english(client, cell_value)
                
                total_tokens['prompt'] += tokens['prompt']
                total_tokens['completion'] += tokens['completion']
                total_tokens['total'] += tokens['total']
                
                new_value = f"{cell_value}\n{TRANSLATION_PREFIX}{translated_text}"
                cell.Value = new_value
                cell.WrapText = True
                
                translated_count += 1
                print(f"    译文: {translated_text[:30]}...")
        
        except Exception as e:
            continue
    
    if AUTO_ADJUST_ROW_HEIGHT and translated_count > 0:
        print("\n正在调整行高...")
        try:
            used_range.Rows.AutoFit()
            print("  行高调整完成")
        except Exception as e:
            print(f"  行高调整失败: {e}")
    
    return translated_count, total_tokens


def preview_sheet(sheet):
    """预览模式：显示将要翻译的内容"""
    
    try:
        used_range = sheet.UsedRange
    except:
        print("无法获取工作表内容")
        return 0
    
    chinese_cells = []
    processed_merge_areas = set()
    
    for cell in used_range.Cells:
        try:
            if cell.Value is None:
                continue
            
            cell_value = str(cell.Value).strip()
            if not cell_value:
                continue
            
            if SKIP_NUMBERS:
                try:
                    float(cell_value)
                    continue
                except ValueError:
                    pass
            
            if SKIP_FORMULAS and is_formula_cell(cell):
                continue
            
            if cell.MergeCells:
                merge_addr = cell.MergeArea.Address
                if merge_addr in processed_merge_areas:
                    continue
                processed_merge_areas.add(merge_addr)
                cell = cell.MergeArea.Cells(1, 1)
                cell_value = str(cell.Value).strip() if cell.Value else ""
                if not cell_value:
                    continue
            
            if contains_chinese(cell_value):
                chinese_cells.append((cell.Address, cell_value[:50]))
        
        except:
            continue
    
    print(f"\n{'='*60}")
    print(f"工作表统计：")
    print(f"  工作表名称: {sheet.Name}")
    print(f"  使用范围: {used_range.Address}")
    print(f"  含中文的单元格: {len(chinese_cells)} 个")
    print(f"{'='*60}")
    
    if chinese_cells:
        print("\n预览（前10个）：")
        for addr, text in chinese_cells[:10]:
            print(f"  {addr}: {text}...")
    
    return len(chinese_cells)


def translate_workbook():
    """主函数：翻译当前活动工作表"""
    
    excel, workbook, sheet = get_active_excel_workbook()
    if sheet is None:
        return
    
    client = OpenAI(
        api_key=OPENAI_API_KEY,
        base_url=OPENAI_BASE_URL
    )
    
    count, tokens = translate_sheet(sheet, client)
    
    print(f"\n{'='*60}")
    print(f"翻译完成！")
    print(f"  工作表: {sheet.Name}")
    print(f"  翻译单元格数: {count} 个")
    print(f"\n📊 Token 使用统计：")
    print(f"  输入 tokens: {tokens['prompt']:,}")
    print(f"  输出 tokens: {tokens['completion']:,}")
    print(f"  总计 tokens: {tokens['total']:,}")
    print(f"{'='*60}")
    print("⚠️  请检查工作簿并手动保存")


if __name__ == "__main__":
    print("=" * 60)
    print(" " * 15 + "Excel文档中文翻译工具")
    print("=" * 60)
    
    # 检查 API 配置
    if not OPENAI_API_KEY:
        print("\n❌ 错误：未找到 API 密钥！")
        print("请在 .env 文件中配置 OPENAI_API_KEY")
        exit(1)
    
    print("\n⚠️  使用前请注意：")
    print("  1. Excel工作簿必须已经打开（手动输入密码解锁）")
    print("  2. 建议先备份文档")
    print("  3. 翻译会追加在原单元格内部（换行后）")
    print("  4. 单元格会自动变高，可能影响表格布局")
    print("  5. 只翻译当前活动工作表")
    print("  6. 翻译完成后需要手动保存工作簿")
    print("\n" + "=" * 60)
    
    excel, workbook, sheet = get_active_excel_workbook()
    if sheet:
        count = preview_sheet(sheet)
        
        if count > 0:
            print("\n" + "=" * 60)
            choice = input(f"是否开始翻译这 {count} 个单元格？(y/n): ")
            if choice.lower() == 'y':
                translate_workbook()
            else:
                print("已取消")
        else:
            print("\n没有找到需要翻译的中文内容")
