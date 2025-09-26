# -*- coding: utf-8 -*-
"""
main.py
批量处理权利要求 docx，生成技术方案
"""

import sys
from pathlib import Path
import shutil
from word_utils import init_word, process_docx_with_macros, quit_word, make_new_filename
import logging

# 配置日志记录
logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")

def get_macro_files():
    """
    获取宏文件路径，并返回有效的文件路径列表。
    如果宏文件不存在，则会打印警告。
    """
    macro_names = [
        "invention_vba0.txt",
        "invention_vba1.txt",
        "invention_vba2.txt",
        "invention_vba3.txt",
        "invention_vba4.txt",
        "invention_vba5.txt",
        "invention_vba6.txt",
    ]
    macro_paths = []

    # 检查是否是冻结的应用（如使用 pyInstaller 打包时）
    if getattr(sys, "frozen", False):
        base_path = Path(sys._MEIPASS)
    else:
        base_path = Path(__file__).parent

    for name in macro_names:
        p = base_path / name
        if p.exists():
            macro_paths.append(p)
        else:
            logging.warning(f"宏文件不存在: {p}")
    return macro_paths

def find_correct_docx(workdir: Path):
    """
    查找符合条件的 docx 文件：
    1. 文件名不以 (数字) 开头
    2. 文件名不是 "粤高发明专利模板.docx"
    """
    for f in workdir.glob("*.docx"):
        if not (f.name.startswith("(") and f.name[1:2].isdigit()) and f.name != "粤高发明专利模板.docx":
            return f
    return None

def copy_and_process_docx(target_docx, word, workdir, macro_files):
    """
    复制源文件并执行模板宏。
    """
    try:

        # 步骤 2: 复制模板生成临时文件
        template_docx = workdir / "粤高发明专利模板.docx"
        if not template_docx.exists():
            logging.error("未找到模板文件")
            return None
        tmp_docx_path = workdir / f"tmp_{target_docx.name}"
        shutil.copy(template_docx, tmp_docx_path)
        logging.info(f"已生成临时文档（基于模板）: {tmp_docx_path.name}")

        # 步骤 3: 在模板临时文件上执行宏 0~6
        ok = process_docx_with_macros(word, tmp_docx_path, macro_files)
        if not ok:
            logging.error("执行模板宏失败")
            return None

        return tmp_docx_path

    except Exception as e:
        logging.error(f"处理文档失败: {e}")
        return None

def generate_final_docx(tmp_docx_path, target_docx):
    """
    生成最终的 (0) 文件并处理重命名。
    """
    try:
        final_docx_path = make_new_filename(target_docx)
        tmp_docx_path.rename(final_docx_path)
        logging.info(f"最终文件已生成: {final_docx_path.name}")
        return final_docx_path
    except Exception as e:
        logging.error(f"重命名文件失败: {e}")
        return None

def main():
    """
    主函数，执行文档处理、宏执行等一系列操作。
    """
    workdir = Path.cwd()
    target_docx = find_correct_docx(workdir)

    if not target_docx:
        logging.error("未找到符合条件的 docx 文件。")
        return

    logging.info(f"找到源文件: {target_docx.name}")
    macro_files = get_macro_files()

    if len(macro_files) < 7:
        logging.error("宏文件数量不足")
        return

    # 初始化 Word 应用
    word = init_word()
    try:
        # 处理源文件和模板宏
        tmp_docx_path = copy_and_process_docx(target_docx, word, workdir, macro_files)
        if not tmp_docx_path:
            logging.error("处理源文件和模板宏失败")
            return

        # 生成最终文档
        final_docx_path = generate_final_docx(tmp_docx_path, target_docx)
        if not final_docx_path:
            logging.error("生成最终文件失败")
            return

        # 尝试打开生成的文件（Windows 环境下）
        try:
            import os
            os.startfile(final_docx_path)
        except Exception:
            logging.warning("无法打开文件。")

    finally:
        quit_word(word)

    logging.info("处理完成，仅输出 (0) docx 文件。")

if __name__ == "__main__":
    main()
    # workdir = Path.cwd()
    # target_docx = find_correct_docx(workdir)
    # copy_docx_to_clipboard(target_docx)