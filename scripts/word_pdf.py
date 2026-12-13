"""Export complete documents, or selected physical pages in one isolated Word process."""
from pathlib import Path
import sys,time,zipfile,argparse,json
import win32com.client as client
def ordinal(src,formula):
    from lxml import etree as E
    with zipfile.ZipFile(src) as z:body=E.fromstring(z.read('word/document.xml'))[0]
    i,j=map(int,formula.split('.'))
    if min(i,j)<0:raise ValueError(formula)
    eq='{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath'
    target=list(body[i].iter(eq))[j]
    all_eq=list(body.iter(eq))
    return all_eq.index(target)+1,len(all_eq)
def fingerprint(p):
    import hashlib
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def preview_saved(src,out,index,pages,pad=0):
    """Extract a range from an explicitly selected past render. Never used for final QA."""
    import fitz
    index=Path(index)
    data=json.loads(index.read_text('utf8'))
    pdf=index.with_name(data['name'])
    if fingerprint(src)!=data['source'] or fingerprint(pdf)!=data['pdf']:raise ValueError('Changed DOCX or PDF. Render live.')
    lo,hi=pages
    if pad<0 or Path(out).suffix.lower()!='.pdf':raise ValueError('Check page range or output')
    with fitz.open(pdf) as original:
        if not 1<=lo<=hi<=len(original):raise ValueError(pages)
        original.select(list(range(max(1,lo-pad)-1,min(len(original),hi+pad))))
        with Path(out).open('xb') as target:target.write(original.tobytes(garbage=1))
def export(*pairs,pages=None,formula=None,pad=0,index=False):
    if not pairs or len(pairs)%2:raise ValueError("Expected source.docx output.pdf pairs")
    if pad<0 or (formula and pages):raise ValueError("Check preview range")
    if index and (pages or formula):raise ValueError('Index a complete render only')
    formulas=formula if isinstance(formula,list) else [formula]
    if len(formulas) not in (1,len(pairs)//2):raise ValueError('One --formula per file or one for all')
    app=client.DispatchEx("Word.Application")
    results=[]
    try:
        app.Visible=False;app.DisplayAlerts=0;app.AutomationSecurity=3
        old=app.Options.UpdateLinksAtOpen;app.Options.UpdateLinksAtOpen=False
        for number,(a,b) in enumerate(zip(pairs[::2],pairs[1::2])):
            formula=formulas[number%len(formulas)]
            p=Path(a).resolve(strict=True);out=Path(b).absolute()
            if p.suffix.lower()!=".docx" or out.suffix.lower()!=".pdf" or out.exists():raise ValueError(str(out))
            if index:
                mark=Path(str(out)+'.preview.json')
                if mark.exists():raise FileExistsError(mark)
                original=fingerprint(p)
            ts=time.perf_counter()
            d=app.Documents.Open(str(p),ReadOnly=True,AddToRecentFiles=False,Visible=False,ConfirmConversions=False,OpenAndRepair=False,NoEncodingDialog=True)
            try:
                extra={};count=d.OMaths.Count
                if formula or pages:
                    if d.Sections.Count!=1:raise ValueError('Multiple sections. Use full export.')
                    total=d.ComputeStatistics(2)
                    if formula:
                        n,expected=ordinal(p,formula)
                        if count!=expected:raise ValueError('Equation order uncertain. Specify pages.')
                        rg=d.OMaths.Item(n).Range
                        lo=d.Range(rg.Start,rg.Start).Information(3)
                        hi=rg.Information(3)
                    else:lo,hi=pages
                    if not 1<=lo<=hi<=total:raise ValueError([lo,hi,total])
                    extra=dict(Range=3,From=max(1,lo-pad),To=min(total,hi+pad))
                d.ExportAsFixedFormat(str(out),17,OpenAfterExport=False,OptimizeFor=0,CreateBookmarks=0 if extra else 1,**extra)
                if extra:
                    import fitz
                    with fitz.open(out) as f:
                        if len(f)!=extra['To']-extra['From']+1:raise ValueError('Unexpected page count. Check page numbering.')
                if index:
                    if fingerprint(p)!=original:raise ValueError('Source changed during export')
                    with mark.open('x',encoding='utf8') as f:
                        json.dump(dict(name=out.name,source=original,pdf=fingerprint(out)),f)
                results.append(dict(file=out.name,equations=count,seconds=time.perf_counter()-ts,**extra))
                print(results[-1],flush=True)
            finally:d.Close(0)
    finally:
        try:
            if "old" in locals():app.Options.UpdateLinksAtOpen=old
        finally:app.Quit(0)
    return results
if __name__=="__main__":
    ar=argparse.ArgumentParser()
    ar.add_argument('pairs',nargs='+')
    ar.add_argument('--pages',nargs=2,type=int)
    ar.add_argument('--index',action='store_true')
    ar.add_argument('--from-render')
    ar.add_argument('--formula',action='append',help='zero-based block.index')
    ar.add_argument('--pad',type=int,default=0)
    args=ar.parse_args()
    if args.from_render:
        if len(args.pairs)!=2 or not args.pages or args.formula or args.index:ar.error('Specify one pair and --pages START END')
        preview_saved(*args.pairs,args.from_render,args.pages,args.pad)
    else:export(*args.pairs,pages=args.pages,formula=args.formula,pad=args.pad,index=args.index)
