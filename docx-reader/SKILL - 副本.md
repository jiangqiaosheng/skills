---
name: docx-reader
description: 从 .doc 和 .docx 文件中提取段落与表格，返回结构化 JSON，自动转换并清理临时文件。，返回结构化 JSON 结果。
---

# docx-reader Skill

用于读取 Word 文档，支持旧版 .doc 与新版 .docx，自动格式转换，读取后自动清理。使用本 skill。

## 前置要求

- Python 3.6+
- 安装 `python-docx` 库：`pip install python-docx`

如果环境缺少依赖，先执行上述安装命令。

## 使用方法

运行 Python 脚本，将目标 `.docx` 文件路径作为参数传入：

```bash
python C:\Users\zyyqzy612\.claude\skills\docx-reader\scripts\extract_docx.py <文件路径>