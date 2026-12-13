"""LaTeX-assisted typesetting of a DOCX draft. Uses a new job folder. No original is saved over."""
from pathlib import Path
import sys,os,zipfile,hashlib,math,re,json,subprocess,shutil
from copy import deepcopy
from lxml import etree as E
from latex2mathml.converter import convert
from functools import lru_cache
N={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','m':'http://schemas.openxmlformats.org/officeDocument/2006/math'}
def q(t):
    a,b=t.split(':');return '{'+N[a]+'}'+b
def xp(e,s):return e.xpath(s,namespaces=N)
def txt(e):return ''.join(xp(e,'.//w:t/text()|.//m:t/text()'))
def sha(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def tag(e):return E.QName(e).localname
def get(e,t):return e.find(q(t)) if e is not None else None
def val(e,t,default=''):return e.get(q(t),default) if e is not None else default
def prop(e,k,first=False,**attrs):
    v=get(e,k)
    if v is None:v=E.Element(q(k));e.insert(0 if first else len(e),v)
    for a,b in attrs.items():v.set(q(k.split(':')[0]+':'+a),str(b))
    return v
def mr(t,roman=False):
    e=E.Element(q('m:r'))
    if roman:prop(prop(e,'m:rPr'),'m:sty',val='p')
    r=prop(e,'m:t');r.text=t;r.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    return e
@lru_cache(None)
def stylesheet():
    base=Path('Microsoft Office/root/Office16/MML2OMML.XSL')
    options=[Path(os.environ.get('MML2OMML_XSL','MML2OMML.XSL'))] if os.environ.get('MML2OMML_XSL') else []
    options+=[Path(os.environ[x])/base for x in ('ProgramFiles','ProgramFiles(x86)') if x in os.environ]
    x=next((k for k in options if k.is_file()),None)
    if x is None:raise FileNotFoundError('Office stylesheet required. Set MML2OMML_XSL.')
    return E.XSLT(E.parse(str(x)))
def equation(s):
    """Convert trusted TeX snippets to native Office Math, restoring explicit spacing."""
    out=E.Element(q('m:oMath'))
    for item in re.split(r'(\\qquad\b|\\quad\b|\\,)',s):
        if not item.strip():continue
        if item in (r'\quad',r'\qquad',r'\,'):
            out.append(mr({r'\quad':'\u2003',r'\qquad':'\u2003\u2003',r'\,':'\u2009'}[item]));continue
        try:source=E.fromstring(convert(item).encode())
        except Exception:raise ValueError('Split spacing only between complete expressions. Check '+s)
        part=stylesheet()(source).getroot()
        if part.tag!=q('m:oMath') or part.xpath('.//*[namespace-uri()="http://www.w3.org/1998/Math/MathML"]') or '\\' in txt(part):raise ValueError(s)
        out.extend(list(part))
    for d in xp(out,'.//m:d'):
        sep=get(get(d,'m:dPr'),'m:sepChr');es=xp(d,'./m:e')
        if val(sep,'m:val') in ('−','-') and len(es)==2 and not txt(es[0]).strip():
            d.remove(es[0]);es[1].insert(0,mr('−'));sep.set(q('m:val'),'')
    for n in xp(out,'.//m:nary'):
        pr=get(n,'m:naryPr')
        if val(get(pr,'m:chr'),'m:val') in ('∑','∏'):prop(pr,'m:limLoc',val='undOvr')
    # The Office transformation can flatten LaTeX array column alignment to center.
    cols=re.findall(r'\\begin\{array\}\{([lcr]+)\}',s)
    matrices=xp(out,'.//m:m')
    if cols:
        if len(matrices)!=len(cols):raise ValueError('Check mixed array environments')
        for arr,spec in zip(matrices,cols):
            if any(len(xp(row,'m:e'))!=len(spec) for row in xp(arr,'m:mr')):raise ValueError('Check array columns')
            pr=prop(arr,'m:mPr',first=True)
            mcs=prop(pr,'m:mcs')
            mcs[:]=[]
            for group in re.findall('l+|r+|c+',spec):
                mc=E.SubElement(mcs,q('m:mc'));mp=prop(mc,'m:mcPr')
                prop(mp,'m:count',val=len(group))
                prop(mp,'m:mcJc',val={'l':'left','c':'center','r':'right'}[group[0]])
    if not txt(out):raise ValueError(s)
    return out
def esc(t):
    special=dict(zip('\\{}$%&#_^~',[r'\textbackslash{}',r'\{',r'\}',r'\$',r'\%',r'\&',r'\#',r'\_',r'\textasciicircum{}',r'\textasciitilde{}']))
    return ''.join(special.get(c,c) for c in t)
def mathtext(t):
    table={'×':r'\times ','…':r'\ldots ','Θ':r'\Theta ','Δ':r'\Delta ','→':r'\to ','∞':r'\infty ','≈':r'\approx ','−':'-','≠':r'\ne ','≤':r'\le ','≥':r'\ge ','\u2009':r'\,','\u2005':r'\;','，':',','∑':r'\sum ','∫':r'\int ','{':r'\{','}':r'\}'}
    pieces=re.split(r'([\u4e00-\u9fff]+|exp|log|sin|cos|ln|min|max|SSE)',t)
    return ''.join((r'\text{'+esc(u)+'}' if re.search('[\u4e00-\u9fff]',u) else r'\mathrm{SSE}' if u=='SSE' else '\\'+u+' ' if u in ('exp','log','sin','cos','ln','min','max') else ''.join(table.get(c,esc(c)) for c in u)) for u in pieces)
def tex(e):
    if e is None:return ''
    k=tag(e);pick=lambda n:tex(get(e,'m:'+n))
    opt=lambda n,default:val(get(get(e,'m:'+k+'Pr'),'m:'+n),'m:val',default)
    if k=='r':return mathtext(txt(e))
    if k=='limLow':return pick('e')+'_{'+pick('lim')+'}'
    if k in ('sSup','sSub','sSubSup'):
        return pick('e')+('_{'+pick('sub')+'}' if k!='sSup' else '')+('^{'+pick('sup')+'}' if k!='sSub' else '')
    if k=='f':return r'\frac{'+pick('num')+'}{'+pick('den')+'}'
    if k=='acc' and opt('chr','̂') in ('̂','^'):return r'\hat{'+pick('e')+'}'
    if k=='nary':return mathtext(opt('chr','∫'))+'_{'+pick('sub')+'}^{'+pick('sup')+'}'+pick('e')
    if k=='d':
        sep=mathtext(opt('sepChr','|'));left=mathtext(opt('begChr','(')) or '.';right=mathtext(opt('endChr',')')) or '.'
        return r'\left'+left+sep.join(tex(x) for x in xp(e,'m:e'))+r'\right'+right
    if k=='m':
        rows=xp(e,'m:mr');columns=max(len(xp(r,'m:e')) for r in rows)
        return r'\begin{array}{'+'l'*columns+'}'+r'\\'.join('&'.join(tex(a) for a in xp(r,'m:e'))for r in rows)+r'\end{array}'
    if k=='rad':return r'\sqrt'+('['+pick('deg')+']' if pick('deg') else '')+'{'+pick('e')+'}'
    if k.endswith('Pr'):return ''
    if k in ('e','sub','sup','oMath','den','num','deg','lim'):return ''.join(tex(a) for a in e)
    raise ValueError('Unsupported OMML node '+k+'; supply reference equation explicitly.')
def role(i,p,opt):
    if str(i) in opt.get('roles',{}):return opt['roles'][str(i)]
    if tag(p)!='p':return tag(p)
    if xp(p,'.//w:drawing|.//w:pict'):return 'image'
    if xp(p,'.//m:oMathPara'):return 'display'
    st=val(get(get(p,'w:pPr'),'w:pStyle'),'w:val')
    if st.lower() in ('title','heading1','heading2','heading3','caption'):return st.lower().replace('heading','h')
    if xp(p,'w:pPr/w:rPr/w:rFonts[@w:ascii="Consolas"]'):return 'code'
    return 'body' if txt(p).strip() else 'keep'
def resolve(root,opt):
    if opt.get('source_sha256') and opt['source_sha256']!=opt['_source']:raise ValueError('Source changed. Re-check indices.')
    result={};seen=set()
    for i,p in enumerate(root[0]):
        if tag(p)!='p':continue
        if i in opt.get('activate_equations',[]):
            for ctl in xp(p,'w:sdt[w:sdtPr/w:equation and w:sdtPr/w:showingPlcHdr and w:sdtPr/w:temporary]'):
                parts=list(get(ctl,'w:sdtContent'))
                if len(parts)!=1 or tag(parts[0])!='oMathPara' or not txt(parts[0]):raise ValueError('Check equation placeholder')
                p.replace(ctl,parts[0])
        for j,e in enumerate(xp(p,'.//m:oMath')):
            key=f'{i}.{j}';item=opt.get('math',{}).get(key)
            if item is not None:
                seen.add(key);s=item if isinstance(item,str) else item['tex']
                if isinstance(item,str) or item.get('replace',False):e.getparent().replace(e,equation(s))
            else:s=tex(e)
            result[key]=s
    if seen!=set(opt.get('math',{})):raise ValueError('Mismatched formulas')
    return result
def contents(p,idx,forms):
    it=iter(forms[f'{idx}.{j}'] for j in range(len(xp(p,'.//m:oMath'))))
    out=[]
    for e in p:
        if tag(e) in ('oMath','oMathPara'):
            for _ in range(1 if tag(e)=='oMath' else len(xp(e,'m:oMath'))):out.append('$'+next(it)+'$')
        elif tag(e)!='pPr':out.append(esc(txt(e)))
    return ''.join(out)
def header(root,opt):
    sect=xp(root,'.//w:sectPr')[-1];sz=get(sect,'w:pgSz');mar=get(sect,'w:pgMar')
    w,h=[float(val(sz,'w:'+s,d))/20 for s,d in [('w','11906'),('h','16838')]]
    l,r,t,b=[float(val(mar,'w:'+s,'1440'))/20 for s in ['left','right','top','bottom']]
    width=w-l-r
    size=opt.get('size',12);leading=opt.get('leading',20)
    L=[r'\documentclass[UTF8,zihao=-4,fontset=windows]{ctexart}',r'\usepackage{geometry,amsmath,amssymb,graphicx,booktabs,fontspec}',r'\setmainfont{Times New Roman}\setmonofont{Consolas}',
       r'\geometry{paperwidth=%fbp,paperheight=%fbp,left=%fbp,right=%fbp,top=%fbp,bottom=%fbp}'%(w,h,l,r,t,b),
       r'\setlength{\parindent}{2em}\setlength{\parskip}{0pt}\raggedbottom\sloppy\emergencystretch=2em\setlength{\abovedisplayskip}{4bp}\setlength{\belowdisplayskip}{4bp}',
       r'\newwrite\mf\immediate\openout\mf=layout.tsv',
       r'\newcommand{\measure}[2]{\setbox0=\hbox{$\displaystyle #2$}\immediate\write\mf{#1 \the\wd0\space\the\ht0\space\the\dp0}}',
       r'\begin{document}\linespread{1}\fontsize{%fbp}{%fbp}\selectfont'%(size,leading),
       r'\immediate\write\mf{body \the\linewidth\space\the\baselineskip\space\the\parindent}']
    return L,width
def reference(root,z,work,opt,forms):
    L,width=header(root,opt)
    rel={a.get('Id'):a.get('Target') for a in E.fromstring(z.read('word/_rels/document.xml.rels'))}
    for i,p in enumerate(root[0]):
        kind=role(i,p,opt)
        if kind in ('sectPr','keep'):continue
        L.append('% block '+str(i)+' '+kind)
        if str(i) in opt.get('breaks',[]) or xp(p,'w:pPr/w:pageBreakBefore[not(@w:val="0")]'):L.append(r'\clearpage')
        if kind=='tbl':
            rows=[[esc(txt(c)) for c in xp(row,'w:tc')]for row in xp(p,'w:tr')]
            if not rows:continue
            n=max(map(len,rows))
            if n==1 or max(len(c)for row in rows for c in row)>65:
                L.extend(r'\noindent '+r'\quad '.join(row)+r'\par' for row in rows)
            else:
                L.append(r'\par\begingroup\centering\small\setlength{\tabcolsep}{3pt}\resizebox{\linewidth}{!}{\begin{tabular}{'+'c'*n+r'}\toprule')
                for j,row in enumerate(rows):L.append('&'.join(row)+r'\\'+(r'\midrule' if j==0 and len(rows)>1 else ''))
                L.append(r'\bottomrule\end{tabular}}\par\endgroup')
            continue
        if kind=='image':
            for j,bl in enumerate(p.findall('.//{*}blip')):
                obj=rel.get(bl.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'),'')
                ext=Path(obj).suffix.lower()
                if ext not in ('.png','.jpg','.jpeg') or not obj.startswith('media/'):raise ValueError('Check drawing '+str(i))
                name=f'fig{i}-{j}'+ext;(work/name).write_bytes(z.read('word/'+obj))
                dim=p.find('.//{*}extent');sw=min(width,int(dim.get('cx'))/12700 if dim is not None else width)
                L.append(r'\par\noindent\makebox[\linewidth]{\includegraphics[width=%fbp]{%s}}\par'%(sw,name))
            continue
        if kind=='code':
            code=esc(txt(p)).replace(' ',r'\space{}')
            L.append(r'{\noindent\ttfamily\fontsize{8.5bp}{11.3bp}\selectfont '+(code or r'\strut')+r'\par}')
            continue
        if kind=='display':
            for j in range(len(xp(p,'.//m:oMath'))):
                key=f'{i}.{j}';s=forms[key]
                L.extend([r'\measure{'+key+'}{'+s+'}',r'\par\addvspace{3bp}\noindent\makebox[\linewidth]{$\displaystyle '+s+r'$}\par\addvspace{3bp}'])
            continue
        line=esc(opt.get('prefix',{}).get(str(i),''))+contents(p,i,forms)
        if kind in ['title','h1','h2','h3','caption']:
            pt={'title':18,'h1':15,'h2':13,'h3':12,'caption':10.5}[kind]
            L.append(r'\par\addvspace{5bp}{'+(r'\centering ' if kind in ['title','caption'] else r'\noindent ')+(r'\bfseries\heiti ' if kind!='caption' else '')+r'\fontsize{%fbp}{%fbp}\selectfont '%(pt,pt*1.42)+line+r'\par}')
        else:L.append(line+r'\par')
    L.append(r'\immediate\closeout\mf\end{document}')
    (work/'reference.tex').write_text('\n'.join(L),encoding='utf8')
    from measure import measure
    return measure(L,work,opt,forms)

def size_run(pr,pt,cn=None,latin=None):
    if latin:prop(pr,'w:rFonts',first=True,ascii=latin,hAnsi=latin,cs=latin,eastAsia=cn or latin)
    for f in ('sz','szCs'):prop(pr,'w:'+f,val=round(pt*2))
def math_style(p,pt,display):
    # Keep the matrix and condition columns editable. Use a lower limit for display extrema.
    for sub in xp(p,'.//m:sSub'):
        base=get(sub,'m:e')
        if display and base is not None and txt(base) in ('min','max'):
            low=E.Element(q('m:limLow'));low.append(base);lim=get(sub,'m:sub');lim.tag=q('m:lim');low.append(lim);sub.getparent().replace(sub,low)
    for m in xp(p,'.//m:m'):
        if not display:continue
        pr=prop(m,'m:mPr',first=True)
        if get(pr,'m:rSpRule') is None:
            pos=next((j for j,x in enumerate(pr)if tag(x) in ('cGpRule','cGp','mcs','ctrlPr')),len(pr))
            sp=E.Element(q('m:rSpRule'));sp.set(q('m:val'),'3');pr.insert(pos,sp)
            sp=E.Element(q('m:rSp'));sp.set(q('m:val'),'96');pr.insert(pos+1,sp)
    for r in xp(p,'.//m:r'):
        t=txt(r)
        prev=r.getprevious()
        if t in ('exp','ln') and prev is not None and tag(prev) in ('r','sSub','sSup') and re.search(r'[0-9a-zA-Z)]\Z',txt(prev)):
            r.addprevious(mr('\u2009'))
        if t in ('ln','log','max') and r.getnext() is not None and not txt(r.getnext()).startswith((' ','\u2009')):
            r.addnext(mr('\u2009'))
        pr=get(r,'w:rPr')
        if pr is None:
            pr=E.Element(q('w:rPr'));r.insert(1 if get(r,'m:rPr') is not None else 0,pr)
        size_run(pr,pt,'宋体' if re.search('[\u4e00-\u9fff]',t) else 'Cambria Math','Cambria Math')
        if t.strip() in ('exp','min','max','log','ln','sin','cos','SSE','d','dx') and (t.strip()!='d' or display):
            prop(prop(r,'m:rPr',first=True),'m:sty',val='p')
        for x in xp(r,'m:t'):
            if x.text:x.text=x.text.replace('-','−')
    for pr in xp(p,'.//m:ctrlPr/w:rPr'):size_run(pr,pt,'Cambria Math','Cambria Math')
def sortpr(e):
    order={'pPr':'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange',
    'rPr':'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'}
    seq=order[tag(e)].split()
    if all(tag(x) in seq for x in e):e[:]=sorted(e,key=lambda x:seq.index(tag(x)))
def typeset(root,opt,metrics):
    width,leading,indent=metrics['body'];base=opt.get('size',12);stats={}
    for i,p in enumerate(root[0]):
        k=role(i,p,opt)
        if tag(p)!='p' or k in ('keep','code','image') or i in opt.get('protect',[]):continue
        pr=prop(p,'w:pPr',first=True)
        prop(pr,'w:snapToGrid',val='0')
        prop(pr,'w:widowControl',val='1')
        if str(i) in opt.get('breaks',[]):prop(pr,'w:pageBreakBefore',val='1')
        if i in opt.get('keep_next',[]):prop(pr,'w:keepNext',val='1')
        def space(before,after,line,rule='atLeast'):
            sp=prop(pr,'w:spacing');sp.attrib.clear()
            prop(pr,'w:spacing',before=round(before*20),after=round(after*20),line=round(line*20) if rule!='auto' else round(line),lineRule=rule)
        def first(n):
            ind=prop(pr,'w:ind')
            for a in ('firstLineChars','hanging','hangingChars'):ind.attrib.pop(q('w:'+a),None)
            ind.set(q('w:firstLine'),str(round(n*20)))
        if k=='display':
            wd,ht,dp=metrics[str(i)+'.0'];small=i in opt.get('compact',[])
            pt=opt.get('math_sizes',{}).get(str(i),min(base+0.5,math.floor(base*width*0.943/max(wd,1)*2)/2))
            if pt<base-2:raise ValueError('Long display needs a semantic line break at block '+str(i))
            prop(pr,'w:keepLines',val=1);prop(pr,'w:jc',val='center');first(0)
            if xp(p,'.//m:oMathPara'):
                for e in xp(p,'.//m:oMathPara'):prop(prop(e,'m:oMathParaPr',first=True),'m:jc',val='center')
            for group in opt.get('align_groups',[]):
                if i not in group:continue
                if max(metrics[str(a)+'.0'][0] for a in group)>width*0.87:continue
                scale=max(metrics[str(a)+'.0'][0] for a in group)
                pt=min(opt.get('group_size',base),math.floor(base*width*0.935/max(scale,1)*2)/2)
                if pt<base-2:raise ValueError('Break long formula group before fitting')
                prop(pr,'w:ind',left=max(0,round((width-scale*pt/base)*10)))
                prop(pr,'w:jc',val='left')
                for e in xp(p,'.//m:oMathPara'):prop(prop(e,'m:oMathParaPr',first=True),'m:jc',val='left')
            space(2.4 if small else 4,2.4 if small else 5,max(18,min((ht+dp)*pt/base+1,25)))
            size_run(prop(pr,'w:rPr'),pt,'Cambria Math','Cambria Math')
            math_style(p,pt,True)
            stats[i]=[round(wd,1),round(ht+dp,1),pt]
        elif k in ('body','label'):
            if not xp(pr,'w:numPr|w:ind[@w:hanging]'):first(indent if k=='body' and i not in opt.get('no_indent',[]) else 0)
            if i in opt.get('hanging',[]):
                ind=prop(pr,'w:ind');ind.attrib.clear();prop(pr,'w:ind',left=round(1.5*indent*20),hanging=round(1.5*indent*20))
            prop(pr,'w:jc',val='both')
            space(0,1.5 if k=='label' else opt.get('after',2),leading)
            for r in xp(p,'./w:r[w:t]'):
                rpr=prop(r,'w:rPr',first=True)
                if val(get(rpr,'w:rFonts'),'w:ascii') in ('Consolas','Courier New'):continue
                if xp(rpr,'w:rStyle|w:vertAlign'):continue
                size_run(rpr,base,'宋体','Times New Roman')
                if str(i) in opt.get('tracking',{}):prop(rpr,'w:spacing',val=opt['tracking'][str(i)])
            math_style(p,base,False)
        elif k in ['title','h1','h2','h3','caption']:
            pt,bef,aft,ln={'title':(18,0,9,27),'h1':(15,8,5,23),'h2':(13,5,3,19),'h3':(12,3,2,18),'caption':(10.5,2.5,4.5,15)}[k]
            if k=='caption':prop(pr,'w:jc',val='center')
            if not xp(pr,'w:numPr'):first(0)
            space(bef,aft,ln)
            if k!='caption':prop(pr,'w:keepNext',val=int(i not in opt.get('standalone',[])))
            if k in ('h1','h2'):prop(pr,'w:outlineLvl',val=0 if k=='h1' else 1)
            for r in xp(p,'./w:r[w:t]'):
                rp=prop(r,'w:rPr',first=True);size_run(rp,pt,'宋体' if k=='caption' else '黑体','Times New Roman')
                if k!='caption':prop(rp,'w:b',val=1)
        else:raise ValueError('Unknown role '+k)
        if str(i) in opt.get('spacing',{}):space(*opt['spacing'][str(i)])
        if i in opt.get('release_next',[]):prop(pr,'w:keepNext',val='0')
        for rpr in xp(p,'.//w:rPr'):sortpr(rpr)
        sortpr(pr)
    return stats
def verify(a,b,opt):
    src=zipfile.ZipFile(a);out=zipfile.ZipFile(b)
    assert set(src.namelist())==set(out.namelist()) and out.testzip() is None
    assert all(src.read(k)==out.read(k) for k in src.namelist() if k!='word/document.xml')
    u,v=[E.fromstring(z.read('word/document.xml')) for z in (src,out)]
    counts={}
    for path in ('w:tbl','w:drawing','w:instrText','w:t','m:oMath','m:oMathPara','w:sectPr'):
        aa=xp(u,'.//'+path);bb=xp(v,'.//'+path);counts[path]=len(bb)
        assert len(aa)==len(bb),path
        if path in ('w:t','w:instrText'):assert [t.text for t in aa]==[t.text for t in bb]
        if path in ('w:tbl','w:drawing','w:sectPr'):assert [E.tostring(t) for t in aa]==[E.tostring(t) for t in bb]
    for i in opt.get('protect',[]):assert E.tostring(u[0][i])==E.tostring(v[0][i]),i
    assert not v.xpath('.//*[namespace-uri()="http://www.w3.org/1998/Math/MathML"]')
    return counts
def build(src,folder,config=None,prior=None,incremental=False):
    src=Path(src).resolve(strict=True);folder=Path(folder);folder.mkdir(parents=True,exist_ok=False)
    opt=json.loads(Path(config).read_text('utf-8-sig')) if config else {}
    if any(k.startswith('_') for k in opt):raise ValueError('Reserved option')
    opt['_source']=sha(src);opt['_prior']=prior;opt['_incremental']=incremental
    if config:shutil.copyfile(config,folder/'config.json')
    with zipfile.ZipFile(src) as z:
        d=E.fromstring(z.read('word/document.xml'));forms=resolve(d,opt);metrics=reference(d,z,folder,opt,forms)
        display=typeset(d,opt,metrics)
        dst=folder/'typeset.docx'
        with zipfile.ZipFile(dst,'x') as out:
            for part in z.infolist():
                data=z.read(part)
                if part.filename=='word/document.xml':data=E.tostring(d,encoding='UTF-8',xml_declaration=True,standalone=True)
                out.writestr(part,data)
    result={'measure':opt['_stats'],'reference_reused':opt.get('_hit',False),'source':str(src),'sha256':opt['_source'],'word_sha256':sha(dst),'formulas':forms,'reference_bp':metrics,'display_sizes':display,'invariants':verify(src,dst,opt)}
    assert sha(src)==opt['_source']
    (folder/'layout.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf8')
    print(dst,result['measure'],flush=True)
    return result
if __name__=='__main__':
    import argparse
    ar=argparse.ArgumentParser()
    ar.add_argument('src');ar.add_argument('folder')
    ar.add_argument('config',nargs='?');ar.add_argument('prior',nargs='?')
    ar.add_argument('--incremental',action='store_true')
    build(**vars(ar.parse_args()))
