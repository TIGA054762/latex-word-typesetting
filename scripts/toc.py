"""Update just one existing Word table of contents in an output copy."""
from pathlib import Path
import sys,shutil
import win32com.client as client
def update(src,dst,n='1',mode='pages'):
    src=Path(src).resolve(strict=True);dst=Path(dst).absolute();n=int(n)
    if mode not in ('pages','full') or n<1 or src.suffix.lower()!='.docx' or dst.suffix.lower()!='.docx':raise ValueError('Use input.docx output.docx 1 pages|full')
    with src.open('rb') as a,dst.open('xb') as b:shutil.copyfileobj(a,b)
    app=client.DispatchEx('Word.Application')
    try:
        app.Visible=False;app.AutomationSecurity=3;app.DisplayAlerts=0
        old=app.Options.UpdateLinksAtOpen;app.Options.UpdateLinksAtOpen=False
        d=app.Documents.Open(str(dst),AddToRecentFiles=False,ReadOnly=False,Visible=False,ConfirmConversions=False)
        try:
            if n>d.TablesOfContents.Count:raise ValueError('No matching dynamic TOC; copy remains unchanged.')
            toc=d.TablesOfContents(n);d.Repaginate()
            if mode=='full':toc.Update();d.Repaginate()
            toc.UpdatePageNumbers();d.Save()
        finally:d.Close(0)
    finally:
        try:
            if 'old' in locals():app.Options.UpdateLinksAtOpen=old
        finally:app.Quit(0)
if __name__=='__main__':update(*sys.argv[1:])
