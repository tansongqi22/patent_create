# file_finder.py
import re
from pathlib import Path

class NoDocxFoundError(Exception):
    """没有找到符合条件的 docx 文件"""
    pass

def find_latest_docx(workdir: Path):
    """
    找到以（x）或(x)开头，且 x 最大的 docx 文件
    """
    # 正则：匹配以中英文括号包裹的数字开头
    pattern = re.compile(r"^[（(](\d+)[）)]")

    candidates = []
    for f in workdir.glob("*.docx"):
        match = pattern.match(f.stem)
        if match:
            number = int(match.group(1))
            candidates.append((number, f))

    if not candidates:
        raise NoDocxFoundError("未找到符合条件的 docx 文件")

    return max(candidates, key=lambda x: x[0])[1]
