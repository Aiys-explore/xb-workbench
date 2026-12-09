"""Render a candidate from the interactive Windows desktop's Word installation."""
from pathlib import Path
from shutil import copyfile
import sys
from tempfile import TemporaryDirectory

from win32com.client import DispatchEx


def render(document, pdf):
    word=DispatchEx("Word.Application")
    doc=None
    update_links=word.Options.UpdateLinksAtOpen
    try:
        word.DisplayAlerts=0
        word.AutomationSecurity=3
        word.Options.UpdateLinksAtOpen=False
        doc=word.Documents.Open(document,False,True,False)
        doc.Repaginate()
        doc.ExportAsFixedFormat(pdf,17)
    finally:
        try:
            if doc is not None:
                doc.Close(0)
        finally:
            word.Options.UpdateLinksAtOpen=update_links
            word.Quit(0)


if __name__=="__main__":
    document,pdf=sys.argv[1:]
    if max(len(document),len(pdf))>=210:
        with TemporaryDirectory(prefix="afs-word-") as folder:
            source,result=Path(folder)/"report.docx",Path(folder)/"report.pdf"
            copyfile(document,source)
            render(str(source),str(result))
            copyfile(result,pdf)
    else:
        render(document,pdf)
