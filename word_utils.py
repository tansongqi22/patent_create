# -*- coding: utf-8 -*-
"""
word_utils.py
处理 Word 文档：注入多个宏、依次运行、另存 docx
"""
import traceback
from pathlib import Path
import pythoncom
import win32com.client as win32

def ensure_vb_module(vbproject, module_name="Module_PasteBetween"):
    """确保模块存在，不存在则新建"""
    vbcomponents = vbproject.VBComponents
    try:
        return vbcomponents(module_name)
    except Exception:
        module = vbcomponents.Add(1)  # 1 = vbext_ct_StdModule
        try:
            module.Name = module_name
        except Exception:
            pass
        return module

def write_vba_code_to_module(module, code_text):
    """清空模块并写入新的宏代码"""
    code_module = module.CodeModule
    try:
        line_count = code_module.CountOfLines
        if line_count > 0:
            code_module.DeleteLines(1, line_count)
    except Exception:
        pass
    code_module.AddFromString(code_text)

def make_new_filename(filepath: Path) -> Path:

    name = filepath.stem
    if name.startswith("（") and "）" in name:
        idx = name.find("）")
        inside = name[1:idx]
        try:
            number = int(inside)
            new_inside = str(number + 1)
        except ValueError:
            new_inside = inside + "1"
        rest = name[idx + 1 :]
        new_name = f"（{new_inside}）{rest}.docx"
    else:
        new_name = f"(0){name}.docx"
    return filepath.parent / new_name

def process_docx_with_macros(word, filepath: Path, macro_files):
    """注入宏并运行，直接修改传入的 docx 文件"""
    print(f"处理：{filepath.name}")
    doc = None
    try:
        doc = word.Documents.Open(str(filepath), ReadOnly=False)
        doc.Activate()
        vbproj = doc.VBProject

        print("准备执行宏...")  # 调试信息

        for i, macro_file in enumerate(macro_files, 1):
            print(f"加载宏文件：{macro_file}")
            macro_code = macro_file.read_text(encoding="utf-8")
            module_name = f"Module{i}"
            module = ensure_vb_module(vbproj, module_name)
            write_vba_code_to_module(module, macro_code)

            import re
            m = re.search(r"Sub\s+([a-zA-Z0-9_]+)", macro_code)
            if not m:
                print(f"无法找到宏名称: {macro_file}")
                continue
            macro_name = m.group(1)
            print(f"运行宏：{module_name}.{macro_name}")
            word.Application.Run(f"{module_name}.{macro_name}")

        doc.Save()
        print(f"宏处理完成: {filepath.name}")
        return True
    except Exception as e:
        print(f"[失败] {filepath.name}: {e}")
        traceback.print_exc()
        return False
    finally:
        if doc:
            doc.Close(SaveChanges=False)

def init_word():
    pythoncom.CoInitialize()
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    return word

def quit_word(word):
    try:
        word.Quit()
    except Exception:
        pass
    pythoncom.CoUninitialize()
