"""Small Word changes. No full-document conversion."""
from pathlib import Path
import argparse,zipfile,re
from lxml import etree as E
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M='{http://schemas.openxmlformats.org/officeDocument/2006/math}'
def main():
    ar=argparse.ArgumentParser()
    ar.add_argument('source',type=Path)
    ar.add_argument('output',type=Path)
    group=ar.add_mutually_exclusive_group(required=True)
    group.add_argument('--text',nargs=2,metavar=('EXACT','NEW'))
    group.add_argument('--formula',nargs=3,metavar=('BLOCK','INDEX','LATEX'))
    group.add_argument('--digits',nargs=4,metavar=('BLOCK','INDEX','OLD','NEW'))
    ar.add_argument('--job',type=Path)
    ar.add_argument('--metrics',type=Path)
    args=ar.parse_args()
    if args.output.exists():raise FileExistsError(args.output)
    with zipfile.ZipFile(args.source) as z:
        root=E.fromstring(z.read('word/document.xml'))
        if args.text:
            old,new=args.text
            if not old or not new or '\n' in new:raise ValueError('Use a nonempty single-line replacement')
            hits=[p for p in root[0].findall(W+'p') if ''.join(t.text or '' for t in p.iter(W+'t'))==old]
            if len(hits)!=1:raise ValueError('Need one exact paragraph match')
            p=hits[0];runs=p.findall(W+'r')
            if len(runs)!=1 or len(runs[0].findall(W+'t'))!=1 or any(e.tag not in (W+'pPr',W+'r',W+'bookmarkStart',W+'bookmarkEnd',W+'proofErr') for e in p) or any(e.tag not in (W+'rPr',W+'t') for e in runs[0]):
                raise ValueError('Rich text or fields present. Preserve runs with a scoped OOXML edit.')
            n=runs[0].find(W+'t');n.text=new;n.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
        else:
            from scoped_math import digits,replace,masked
            i,j=(args.digits or args.formula)[:2]
            if args.digits:digits(root,*args.digits)
            else:replace(root,args.source,args.output,args.job,*args.formula,metrics=args.metrics)
            from copy import deepcopy
            if masked(deepcopy(root),i,j)!=masked(E.fromstring(z.read('word/document.xml')),i,j):
                raise ValueError('Changes outside the requested formula')
        with zipfile.ZipFile(args.output,'x') as out:
            for entry in z.infolist():
                buf=z.read(entry)
                if entry.filename=='word/document.xml':buf=E.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
                out.writestr(entry,buf)
    print(args.output)
if __name__=='__main__':main()
