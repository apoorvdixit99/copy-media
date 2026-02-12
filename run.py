# %%
#!pip install pywin32

# %%
import pywintypes
import pythoncom
import win32com.client
print("OK")

# %%
import os
import win32com.client as win32
from win32com.client import constants as wd


def find_h1_range(doc, heading_text):
    """
    Returns (start, end) range under the given H1 heading.
    """
    h1_paras = [
        p for p in doc.Paragraphs
        if p.OutlineLevel == wd.wdOutlineLevel1
    ]

    for i, p in enumerate(h1_paras):
        if p.Range.Text.strip() == heading_text:
            start = p.Range.End
            end = (
                h1_paras[i + 1].Range.Start
                if i + 1 < len(h1_paras)
                else doc.Content.End
            )
            return start, end

    raise ValueError(f'H1 heading "{heading_text}" not found')


def copy_tables_and_images_by_h1(
    src_path,
    dst_path,
    src_h1,
    dst_h1,
):
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False

    try:
        src = word.Documents.Open(os.path.abspath(src_path))
        dst = word.Documents.Open(os.path.abspath(dst_path))

        src_start, src_end = find_h1_range(src, src_h1)
        dst_start, dst_end = find_h1_range(dst, dst_h1)

        # Destination insertion point = end of destination H1 section
        insert_range = dst.Range(dst_end, dst_end)
        insert_range.Collapse(wd.wdCollapseEnd)

        # Copy tables
        for tbl in src.Tables:
            if src_start <= tbl.Range.Start <= src_end:
                tbl.Range.Copy()
                insert_range.Paste()
                insert_range.Collapse(wd.wdCollapseEnd)

        # Copy inline images
        for img in src.InlineShapes:
            if src_start <= img.Range.Start <= src_end:
                img.Range.Copy()
                insert_range.Paste()
                insert_range.Collapse(wd.wdCollapseEnd)

        dst.Save()

    finally:
        src.Close(False)
        dst.Close(True)
        word.Quit()

copy_tables_and_images_by_h1(
    'source.docx',
    'dest.docx',
    'MNO',
    'JKL'
)


