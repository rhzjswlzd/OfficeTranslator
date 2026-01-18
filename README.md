# Office 文档翻译工具

将 Word 和 Excel 文档中的中文自动翻译为英文，翻译结果插入原文下方。支持加密文档。

## 功能特点

- ✅ 统一 GUI 界面，支持 Word 和 Excel
- ✅ 连接已打开的文档（支持加密文件）
- ✅ 自动识别中文内容
- ✅ 调用 LLM API 进行翻译（默认 DeepSeek）
- ✅ 翻译文本显示为蓝色，便于区分
- ✅ 实时显示 Token 消耗统计
- ✅ 可打包为独立 exe 运行

## 快速开始

### 1. 安装依赖

```powershell
pip install -r requirements.txt
```

### 2. 配置 API

首次运行程序会自动生成 `.env` 配置文件，编辑填入您的 API 信息：

```ini
OPENAI_API_KEY=your-api-key-here
OPENAI_BASE_URL=https://api.deepseek.com
MODEL_NAME=deepseek-chat
```

### 3. 运行程序

```powershell
python translator_gui.py
```

### 4. 使用步骤

1. **手动打开**需要翻译的 Word 或 Excel 文档
2. 运行程序，点击对应的翻译按钮
3. 等待翻译完成
4. **手动保存**文档

## 打包为 exe

```powershell
python build_translator.py
```

生成的文件位于 `dist/文档翻译工具.exe`

## 项目结构

```
├── translator_gui.py     # 主程序（统一 GUI 界面）
├── word_translator.py    # Word 翻译模块（命令行版）
├── excel_translator.py   # Excel 翻译模块（命令行版）
├── build_translator.py   # 打包脚本
├── requirements.txt      # 依赖列表
├── .env                  # API 配置（需自行创建）
└── 打包规则.md            # PyInstaller 打包注意事项
```

## 注意事项

### ⚠️ Word 表格处理

- **表格前后必须有空行**，否则翻译可能错位
- 表格内翻译追加在同一单元格内（换行后）
- 正文段落翻译插入为新段落

### ⚠️ 文档备份

- 翻译会直接修改当前文档
- **建议先备份再运行程序**

## 故障排除

| 问题 | 解决方案 |
|------|----------|
| 无法连接到 Word/Excel | 确保文档已打开且处于活动状态 |
| `No module named 'win32com'` | 运行 `pip install pywin32` |
| 翻译错位到表格内 | 在表格前后添加空行 |

## 许可证

MIT License
