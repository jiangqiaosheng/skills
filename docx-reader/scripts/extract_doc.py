#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
✅ 跨平台 doc/docx 读取工具（Windows + Mac）
核心规则：
1. Windows 平台：仅使用 Word COM 转换 doc → docx，已移除 LibreOffice
2. Mac 平台：使用 textutil 转换 doc → docx
3. 自动清理临时文件，UTF-8 编码输出
"""
import sys
import os
import json
import subprocess
import uuid
import time
from pathlib import Path

# ====================
# 全局初始化（Windows 编码修复）
# ====================
if sys.platform == "win32":
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# ====================
# Windows 平台核心函数（仅保留 Word COM，已移除 LibreOffice）
# ====================
def convert_doc_to_docx_windows(doc_path):
    """Windows 平台：仅使用 Word COM 将 .doc 转换为 .docx"""
    doc_path = Path(doc_path).resolve()
    temp_name = f"temp_{uuid.uuid4().hex}.docx"
    docx_path = doc_path.parent / temp_name

    # 清理旧临时文件
    try:
        if docx_path.exists():
            docx_path.unlink()
    except:
        pass

    word = None
    try:
        import win32com.client
        import pythoncom

        pythoncom.CoInitialize()

        # 确保临时文件不存在
        for _ in range(3):
            try:
                if docx_path.exists():
                    docx_path.unlink()
                time.sleep(0.1)
            except:
                pass

        # 启动 Word
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # 禁用弹窗

        abs_doc_path = str(doc_path.absolute())
        abs_docx_path = str(docx_path.absolute())

        if not os.path.exists(abs_doc_path):
            raise FileNotFoundError(f"文件不存在: {abs_doc_path}")

        # 打开并保存
        doc = word.Documents.Open(abs_doc_path)
        try:
            doc.SaveAs2(abs_docx_path, FileFormat=12)
        except AttributeError:
            doc.SaveAs(abs_docx_path, FileFormat=12)
        doc.Close(False)

        time.sleep(0.3)
        word.Quit()
        time.sleep(0.5)

        # 验证文件有效性
        if docx_path.exists():
            with open(docx_path, 'rb') as f:
                if f.read(4).startswith(b'PK'):
                    return docx_path
                else:
                    docx_path.unlink()
                    return None

    except Exception as e:
        print(f"Word 转换失败: {str(e)}", file=sys.stderr)
        if word:
            try:
                word.Quit()
            except:
                pass
        try:
            if docx_path.exists():
                docx_path.unlink()
        except:
            pass
    finally:
        if word:
            try:
                word.Quit()
            except:
                pass
        try:
            pythoncom.CoUninitialize()
        except:
            pass

    return None

# ====================
# Mac 平台核心函数（保持不变）
# ====================
def convert_doc_to_docx_mac(doc_path):
    """Mac 平台：使用 textutil 转换 doc → docx"""
    doc_path = Path(doc_path).resolve()
    docx_path = doc_path.with_suffix(".docx")
    try:
        os.system(f'textutil -convert docx "{doc_path}" -o "{docx_path}"')
        if docx_path.exists():
            return docx_path
        else:
            return None
    except Exception as e:
        print(f"Mac textutil 转换失败: {e}", file=sys.stderr)
        return None

# ====================
# 通用工具函数
# ====================
def extract_text_from_docx(docx_path):
    """通用：从 docx 提取文本段落"""
    try:
        from docx import Document
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx", "-q"])
        from docx import Document

    doc = Document(docx_path)
    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    return paragraphs

def convert_to_docx_platform_aware(doc_path):
    """根据平台选择转换策略"""
    doc_path = Path(doc_path).resolve()
    if doc_path.suffix.lower() == ".docx":
        return doc_path, False

    is_generated = True
    docx_path = None

    if sys.platform == "win32":
        docx_path = convert_doc_to_docx_windows(doc_path)
    elif sys.platform == "darwin":
        docx_path = convert_doc_to_docx_mac(doc_path)
    else:
        print(f"不支持的平台: {sys.platform}", file=sys.stderr)
        return None, is_generated

    return docx_path, is_generated

# ====================
# 主函数
# ====================
def main():
    if len(sys.argv) < 2:
        print(json.dumps({"success": False, "error": "请传入文件路径"}, ensure_ascii=False))
        return

    input_file = Path(sys.argv[1])
    if not input_file.exists():
        print(json.dumps({"success": False, "error": "文件不存在"}, ensure_ascii=False))
        return

    docx_file, is_generated = convert_to_docx_platform_aware(input_file)
    if not docx_file:
        error_msg = {
            "win32": "转换失败，请安装 Microsoft Word 并确保已安装 pywin32",
            "darwin": "转换失败，textutil 异常"
        }.get(sys.platform, "转换失败，不支持当前平台")
        print(json.dumps({"success": False, "error": error_msg}, ensure_ascii=False))
        return

    try:
        paragraphs = extract_text_from_docx(docx_file)
        print(json.dumps({
            "success": True,
            "original_file": str(input_file),
            "paragraphs": paragraphs,
            "note": "✅ 读取成功，已清理临时文件" if is_generated else "✅ 读取成功"
        }, ensure_ascii=False, indent=2))
    except Exception as e:
        print(json.dumps({"success": False, "error": f"读取失败: {str(e)}"}, ensure_ascii=False))
    finally:
        if is_generated and docx_file and docx_file.exists():
            try:
                docx_file.unlink()
            except Exception as e:
                print(f"清理临时文件失败: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()