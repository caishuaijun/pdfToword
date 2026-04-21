# PDF 转 Word 桌面应用

这是一个适配 Windows 电脑的桌面应用，主要功能是把 PDF 文件转换为 Word 文档（`.docx`）。

## 当前能力

- 支持批量选择 PDF 文件
- 支持自定义输出目录
- 支持一键开始转换
- 支持查看每个文件的转换状态
- 支持后续打包为 Windows `.exe`

## 技术方案

- 桌面界面：`Tkinter`
- PDF 转 Word：`pdf2docx`
- Windows 打包：`PyInstaller`

## 项目文件

- `app.py`：桌面应用入口和界面逻辑
- `converter.py`：PDF 转 Word 核心转换逻辑
- `requirements.txt`：项目依赖
- `build.ps1`：Windows 打包脚本

## 本地运行

```powershell
cd C:\Users\07222\pdfToWord
python -m pip install -r requirements.txt
python app.py
```

## 打包成 exe

```powershell
cd C:\Users\07222\pdfToWord
.\build.ps1
```

打包完成后，可执行文件默认在 `dist\PdfToWord\` 目录中。

## 使用说明

1. 打开应用后点击“添加 PDF”
2. 选择一个或多个需要转换的 PDF 文件
3. 设置输出目录
4. 点击“开始转换”
5. 转换完成后到输出目录查看 `.docx` 文件

## 注意事项

- 更适合文本型 PDF
- 扫描件 PDF 如果本身没有文字层，建议先做 OCR
- 复杂排版、特殊字体、超复杂表格可能无法完全 1:1 还原
