# 文档翻译工具打包脚本
# 使用 PyInstaller 打包为单文件 exe
# 命令：python build_translator.py

import os
import subprocess
import sys

def build_exe():
    """打包程序为 exe"""
    
    print("=" * 60)
    print("正在打包 文档翻译工具...")
    print("=" * 60)
    
    # 先安装 pyinstaller（如果没有）
    try:
        import PyInstaller
    except ImportError:
        print("正在安装 PyInstaller...")
        subprocess.run([sys.executable, "-m", "pip", "install", "pyinstaller"], check=True)
    
    # PyInstaller 参数
    cmd = [
        "pyinstaller",
        "--onefile",                    # 打包为单文件
        "--name=文档翻译工具",            # 输出文件名
        "--clean",                      # 清理缓存
        "--noconfirm",                  # 覆盖输出目录
        "--hidden-import=win32com.client",
        "--hidden-import=pywintypes",
        "--hidden-import=pythoncom",
        "translator_gui.py"             # 主程序文件
    ]
    
    print(f"\n执行命令: {' '.join(cmd)}\n")
    
    try:
        result = subprocess.run(cmd, check=True)
        
        print("\n" + "=" * 60)
        print("✅ 打包完成！")
        print("=" * 60)
        print("\n生成的文件: dist\\文档翻译工具.exe")
        print("\n使用说明：")
        print("  1. 双击运行 文档翻译工具.exe")
        print("  2. 首次运行会自动生成 .env 配置文件")
        print("  3. 编辑 .env 填写 API 密钥")
        print("  4. 重启程序，选择翻译 Word 或 Excel")
        print("  5. 确保文档已打开，点击翻译按钮")
        
    except subprocess.CalledProcessError as e:
        print(f"\n❌ 打包失败: {e}")
        sys.exit(1)

if __name__ == "__main__":
    build_exe()
