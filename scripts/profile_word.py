"""Reuse layout decisions, never the previous report's answers."""
import argparse,json,zipfile,re
from pathlib import Path
from layout import E,tag,txt,xp,sha
from measure import datahash

def read(p):return Path(p).read_text('utf-8-sig')
def load(p):return json.loads(read(p))
def write(p,obj):
    with Path(p).open('x',encoding='utf8') as f:json.dump(obj,f,ensure_ascii=False,indent=2)
def signature(src):
    with zipfile.ZipFile(src) as z:
        body=E.fromstring(z.read('word/document.xml'))[0]
    shape=[]
    for b in body:
        sig=[tag(b),xp(b,'w:pPr/w:pStyle/@w:val'),xp(b,'w:pPr/w:numPr/w:ilvl/@w:val'),
             len(xp(b,'.//m:oMathPara')),len(xp(b,'.//w:drawing')),len(xp(b,'.//w:sdtPr/w:showingPlcHdr')),
             bool(txt(b).strip()),[len(xp(row,'w:tc')) for row in xp(b,'w:tr')]]
        shape.append(sig)
    sections=[[sorted(x.attrib.items()) for x in xp(s,'w:pgSz|w:pgMar|w:cols')] for s in xp(body,'.//w:sectPr')]
    return datahash([shape,sections]),body
def save_profile(src,cfg,profile):
    opt=load(cfg)
    if opt.get('source_sha256')!=sha(src):raise ValueError('Bind config to its verified source first')
    key,body=signature(src)
    # Only allow layout options. No old math, personal text, source path or document hashes.
    opts='roles size leading after group_size protect keep_next no_indent compact breaks hanging release_next spacing math_sizes activate_equations align_groups standalone tracking'.split()
    layout={k:opt[k] for k in opts if k in opt}
    if 'prefix' in opt and all(re.fullmatch('[一二三四五六七八九十百0-9.、（）() ]+',x) for x in opt['prefix'].values()):
        layout['prefix']=opt['prefix']
    anchors={i:datahash(txt(body[int(i)])) for i,r in layout.get('roles',{}).items() if r in ('title','h1','h2','h3','caption')}
    write(profile,dict(version=1,structure=key,layout=layout,anchors=anchors))
def apply_profile(src,profile,out,overrides=None,defaults_only=False):
    t=load(profile)
    if t['version']!=1:raise ValueError('Unsupported profile')
    key,body=signature(src)
    d=sha(src)
    if defaults_only:
        result={k:t['layout'][k] for k in ('size','leading','after','group_size') if k in t['layout']}
    else:
        if key!=t['structure']:raise ValueError('Structure changed. Remap block indices or explicitly use --defaults-only.')
        changed=[i for i,v in t['anchors'].items() if datahash(txt(body[int(i)]))!=v]
        if changed:print('Review changed headings/captions at',changed)
        result=t['layout']
    result['source_sha256']=d
    if overrides:
        current=load(overrides)
        if current.get('source_sha256')!=d:raise ValueError('Overrides must belong to current draft')
        result.update(current)
    write(out,result)
if __name__=='__main__':
    ar=argparse.ArgumentParser()
    ar.add_argument('action',choices=['save','apply'])
    ar.add_argument('source');ar.add_argument('settings');ar.add_argument('out')
    ar.add_argument('--overrides');ar.add_argument('--defaults-only',action='store_true')
    a=ar.parse_args()
    if a.action=='save':save_profile(a.source,a.settings,a.out)
    else:apply_profile(a.source,a.settings,a.out,a.overrides,a.defaults_only)
