# Word 批量转换为图片 PDF

本项目提供一个 Python 脚本和打包好的 Windows exe 文件，可以批量将目录下的 Word 文件（.docx/.doc）转换为每页都是图片的 PDF 文件，保证排版不变。用户无需安装 Python 和 Poppler，只要安装了 Microsoft Word 即可运行 exe。

---

## 功能特点

1. 批量处理目录下的 Word 文件（.docx / .doc）。  
2. 将每页 Word 转为图片后再生成 PDF，保持原有排版。  
3. 支持临时文件自动清理（系统临时目录中生成的 `temp.pdf` 和 `temp_img_*.png`）。  
4. 支持打包为单个 exe 文件，在没有 Python 环境的 Windows 上运行。  

---

## 项目目录结构示例

```
 ├─ poppler-25.11.0/             ← Poppler 工具，用于 PDF 转图片
 │  ├─ Library/
 │  │  ├─ bin/
 │  │  ├─ include/
 │  │  ├─ lib/
 │  │  └─ share/
 │  └─ share/
 │     └─ poppler/
 ├─ release/                      ← PyInstaller 打包生成的文件夹
 │  ├─ build/
 │  │  └─ shell/
 │  └─ dist/
 │     └─ shell.exe               ← 可执行文件，直接运行
 ├─ readme.txt                     ← 说明文件
 ├─ shell.py                       ← Python 脚本源文件
 └─ shell.spec                     ← PyInstaller 打包配置文件
```
---

## 使用方式

1. **Python 版本**：建议 3.9+  
2. **依赖库**：
```powershell
pip install docx2pdf pdf2image fpdf
```

### 1. 使用 Python 脚本

1. 将 Word 文件放在 `shell.py` 同目录下。
2. 安装依赖（如果尚未安装）：

```
pip install docx2pdf pdf2image fpdf
```

1. 运行脚本：

```
python shell.py
```

1. 脚本会自动扫描目录下所有 `.docx` / `.doc` 文件，并生成同名 PDF 文件。

### 2. 使用打包后的 exe

1. 将 Word 文件放到 `release\dist\shell.exe` 所在目录。
2. 直接双击 `shell.exe`，或者在命令行运行：

```
cd C:\Users\~\Desktop\shell\release\dist
.\shell.exe
```

1. exe 会自动批量转换目录下的 Word 文件，并生成同名 PDF 文件。

