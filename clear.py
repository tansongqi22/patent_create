from pathlib import Path
import pythoncom
import win32com.client as win32
import shutil

def clear_technical_section_copy(docx_path: Path, word=None):
    """
    复制源文档，然后在复制文档上清空
    “为了达到上述技术效果，本发明的技术方案如下：”与
    “与现有技术相比，本发明技术方案的有益效果是：”之间的内容
    可以传入已有 Word COM 对象 word，避免重复初始化
    """
    if not docx_path.exists() or docx_path.suffix.lower() != ".docx":
        print(f"文件不存在或不是 .docx 文件: {docx_path}")
        return

    # 生成复制文档路径
    new_docx_path = docx_path.with_name(docx_path.stem + "_tmp.docx")
    import shutil
    shutil.copy2(docx_path, new_docx_path)
    print(f"已复制文档为: {new_docx_path.name}")

    close_word = False
    import pythoncom
    import win32com.client as win32

    if word is None:
        pythoncom.CoInitialize()
        word = win32.gencache.EnsureDispatch("Word.Application")
        word.Visible = False
        close_word = True

    doc = None
    try:
        doc = word.Documents.Open(str(new_docx_path))

        start_marker = "为了达到上述技术效果，本发明的技术方案如下："
        end_marker = "与现有技术相比，本发明技术方案的有益效果是："

        start_para = None
        end_para = None
        for p in doc.Paragraphs:
            if start_marker in p.Range.Text and start_para is None:
                start_para = p
            elif end_marker in p.Range.Text and start_para is not None:
                end_para = p
                break

        # 如果找不到标记，也返回原始文档路径
        if not start_para or not end_para:
            print("未找到标记或标记顺序错误，未修改文档。")
            return docx_path  # 返回源文档，让宏处理继续


        start_index = start_para.Range.End
        end_index = end_para.Range.Start
        if end_index <= start_index:
            print("标记顺序错误，未修改文档。")
            return

        mid_range = doc.Range(start_index, end_index)
        mid_range.Text = ""  # 清空中间内容

        doc.Save()
        print(f"已清空「{start_marker}」与「{end_marker}」之间的内容。")

    except Exception as e:
        print(f"处理文件时发生错误：{e}")
    finally:
        if doc:
            doc.Close(SaveChanges=False)
        if close_word:
            word.Quit()
            pythoncom.CoUninitialize()

    return new_docx_path  # 返回处理后的文档路径

