---
name: docx-reader
description: 从 .doc 和 .docx 文件中提取段落与表格，返回结构化 JSON，自动转换并清理临时文件。，返回结构化 JSON 结果。
---

# docx-reader Skill

用于读取 Word 文档，支持旧版 .doc 与新版 .docx，自动格式转换，读取后自动清理。

**核心策略：**
- `.docx` 文件：直接使用 `python-docx` 读取
- `.doc` 文件：转换为 `.docx` 后读取，然后删除临时文件
  - 优先使用：Windows 使用 Microsoft Word COM

## 前置要求

- Python 3.6+
- 安装 `python-docx` 库：`pip install python-docx`
- **Windows 读取 .doc 文件需要：**
  - 安装 Microsoft Word + `pywin32`：`pip install pywin32`

如果环境缺少依赖，先执行上述安装命令。

## 使用方法

运行 Python 脚本，将目标文件路径作为参数传入。脚本会自动识别格式：

```bash
# 读取 .docx 文件
python C:\Users\zyyqzy612\.claude\skills\docx-reader\scripts\extract_docx.py <文件路径.docx>

# 读取 .doc 文件（需要 LibreOffice 或 Microsoft Word）
python C:\Users\zyyqzy612\.claude\skills\docx-reader\scripts\extract_docx.py <文件路径.doc>
```