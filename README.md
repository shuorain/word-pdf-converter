# Word/PDF 批量互转工具

一个简单易用的桌面应用，支持 **Word ↔ PDF** 批量互转。

## 功能

- **Word → PDF**：支持 Microsoft Word / WPS Office / LibreOffice 三种引擎，自动检测
- **PDF → Word**：基于 pdf2docx，无需额外软件
- **批量处理**：一次添加多个文件，后台并行转换，界面不卡顿
- **拖拽支持**：直接把文件拖进窗口即可添加
- **可选输出目录**：自定义保存位置
- **实时进度**：进度条 + 日志，随时可停止

## 截图

![主界面](screenshot.png)

## 下载

从 [Releases](https://github.com/shuorain/word-pdf-converter/releases) 页面下载最新的 `WordPDFConverter.exe`，双击即可运行。

## 从源码运行

```bash
# 克隆
git clone https://github.com/shuorain/word-pdf-converter.git
cd word-pdf-converter

# 安装依赖
pip install -r requirements.txt

# 运行
python main.py
```

## 打包为 exe

```bash
pip install pyinstaller
pyinstaller --onefile --windowed --name "WordPDFConverter" main.py
```

## 技术栈

- **Python** 3.14
- **PyQt6** — 图形界面
- **pdf2docx** — PDF → Word
- **win32com** — Word/WPS COM 调用
- **PyInstaller** — 打包

## 许可证

[MIT](LICENSE)
