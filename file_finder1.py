# -*- coding: utf-8 -*-
"""
file_finder.py
负责查找符合条件的 .docx 文件
"""

import re
from pathlib import Path


def find_latest_docx(root: Path):
    """
    查找以（数字）开头的 docx 文件，返回数字最大的文件
    """
    pattern = re.compile(r"^（(\d+)）.*\.docx$", re.IGNORECASE)
    candidates = []

    for p in root.glob("*.docx"):
        m = pattern.match(p.name)
        if m:
            num = int(m.group(1))
            candidates.append((num, p))

    if not candidates:
        return None

    # 按数字排序，返回最大值
    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[0][1]


if __name__ == "__main__":
    workdir = Path(__file__).parent
    latest = find_latest_docx(workdir)
    if latest:
        print(f"找到文件: {latest}")
    else:
        print("未找到符合条件的 docx 文件")

