# Office Work Is Outdated

一个基于 Python Tkinter 的桌面办公工具集合。它把重复、零碎、容易让人分心的办公文件操作放到同一个 UI 里。

## Features

- PDF 合并：拖入或选择多个 PDF，调整顺序后合并为一个文件。
- 批量重命名：选择文件夹，按扩展名筛选文件，批量给文件名添加前缀。
- 格式转换：拖入多个文件，选择目标格式后批量转换到指定文件夹。
- 转换结果预览：显示每个文件的转换状态、输出文件和错误说明。

## Supported Conversions

当前内置支持这些常用转换：

- 图片互转：`png`、`jpg/jpeg`、`webp`、`bmp`、`gif`、`tiff`、`ico`
- 图片转 PDF：常见图片格式 -> `pdf`
- PDF 转图片/文本：`pdf` -> `png`、`jpg/jpeg`、`webp`、`txt`
- 表格数据：`csv` -> `json` / `xlsx`，`json` -> `csv` / `xlsx`，`xlsx` -> `csv` / `json`
- 文档提取：`docx` -> `txt`
- 文本格式：`txt`、`md`、`html`、`xml` 之间的基础转换，也支持文本转 `docx`
- Office 转 PDF：`doc/docx/xls/xlsx/ppt/pptx/odt/ods/odp/rtf` -> `pdf`

Office 转 PDF 依赖本机安装 LibreOffice，并且 `soffice` 或 `libreoffice` 需要在系统 PATH 中。

## Project Structure

```text
officeworkisoutdated/
|-- office_assistant.py      # 桌面 UI 入口
|-- office_tools.py          # PDF 合并、批量重命名、格式转换的业务逻辑
|-- office_assistant.spec    # PyInstaller 打包配置
|-- requirements.txt         # Python 依赖
|-- README.md
`-- .gitignore
```

## Requirements

- Python 3.11+
- Windows/macOS/Linux with Tkinter support

## Run

```bash
pip install -r requirements.txt
python office_assistant.py
```

## Build Executable

```bash
pip install pyinstaller
pyinstaller office_assistant.spec
```

打包结果会生成在 `dist/` 目录下。`build/`、`dist/`、`__pycache__/` 等生成文件已在 `.gitignore` 中排除。

## Notes

- `tkinterdnd2` 用于拖拽文件；如果未安装，应用仍可通过按钮选择文件。
- 批量重命名会自动跳过已经包含目标前缀或目标文件名已存在的文件。
- 格式转换会自动避免覆盖已有文件，必要时在文件名后添加数字后缀。
