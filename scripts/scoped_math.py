"""Single-formula edits, with a local width/height check for display math."""
from pathlib import Path
import json,re
from layout import E,xp,txt,q,get,val,equation,math_style,sortpr,sha,header
from measure import measure

def choose(root,i,j):
    i,j=int(i),int(j)
    if min(i,j)<0 or root[0][i].tag!=q('w:p'):raise ValueError('Choose a body paragraph and non-negative formula number')
    p=root[0][i]
    e=xp(p,'.//m:oMath')[j]
    if xp(e,'ancestor::w:ins|ancestor::w:del|ancestor::w:sdt[w:sdtPr/w:lock]|.//w:ins|.//w:del'):
        raise ValueError('Handle tracked or locked equation separately')
    return p,e

def digits(root,i,j,old,new):
    if not re.fullmatch('[0-9]+',old) or not re.fullmatch('[0-9]+',new) or len(old)!=len(new):
        raise ValueError('Use --formula for changes in length or structure')
    p,e=choose(root,i,j)
    pattern=re.compile(r'(?<![0-9])'+old+r'(?![0-9])')
    hits=[t for t in xp(e,'.//m:t') if pattern.search(t.text or '')]
    if len(hits)!=1 or len(pattern.findall(hits[0].text))!=1:raise ValueError('Need exactly one matching digit string')
    hits[0].text=pattern.sub(new,hits[0].text)
    return e

def replace(root,src,out,job,i,j,s,metrics=None):
    p,e=choose(root,i,j)
    key=f'{int(i)}.{int(j)}'
    display=bool(xp(e,'ancestor::m:oMathPara'))
    runs=xp(e,'.//m:r/w:rPr/w:sz/@w:val')
    sizes=runs or xp(p,'w:pPr/w:rPr/w:sz/@w:val') or xp(p,'.//w:r/w:rPr/w:sz/@w:val')
    if not sizes or len(set(sizes))>1:raise ValueError('No unambiguous equation size. Check inherited or mixed styles.')
    pt=int(sizes[0])/2
    if xp(e,'.//w:rPr/w:color|.//w:rPr/w:highlight|.//w:rPr/w:b|.//w:rPr/w:rStyle|.//w:rPr/w:rFonts[@w:ascii and @w:ascii!="Cambria Math"]'):
        raise ValueError('Custom equation style. Preserve its runs in a scoped edit.')
    obj=equation(s)
    math_style(obj,pt,display)
    for pr in xp(obj,'.//w:rPr'):sortpr(pr)
    oldcols=xp(e,'.//m:mcJc/@m:val')
    if oldcols and xp(obj,'.//m:m') and oldcols!=xp(obj,'.//m:mcJc/@m:val'):
        raise ValueError('Matrix alignment changed. Specify matching LaTeX array columns.')
    if display:
        if len(xp(root,'.//w:sectPr'))!=1 or len(xp(p,'.//m:oMath'))!=1:
            raise ValueError('Check section or multiple formula widths together')
        opt={}
        if job:
            job=Path(job)
            meta=json.loads((job/'layout.json').read_text('utf8'))
            if meta['word_sha256']!=sha(src):raise ValueError('Stale job for this Word file')
            if (job/'config.json').exists():opt=json.loads((job/'config.json').read_text('utf-8-sig'))
            if int(i) in opt.get('protect',[]):raise ValueError('Protected block')
        lines,width=header(root,opt)
        lines+=[r'\measure{'+key+'}{'+s+'}',r'\immediate\closeout\mf\end{document}']
        work=Path(str(out)+'.metrics')
        work.mkdir(exist_ok=False)
        (work/'reference.tex').write_text('\n'.join(lines),'utf8')
        opt.update(_prior=metrics or job,_incremental=True)
        m=measure(lines,work,opt,{key:s})
        w,h,d=(n*pt/opt.get('size',12) for n in m[key])
        left=sum(float(x)/20 for x in xp(p,'w:pPr/w:ind/@w:left|w:pPr/w:ind/@w:right'))
        print('Check',key,'size',pt,'width',round(w,2),'height',round(h+d,2),opt['_stats'])
        if w>0.95*(width-left):raise ValueError('Width risk. Refit the display or its alignment group and inspect Word.')
        if job:
            for group in opt.get('align_groups',[]):
                if int(i) not in group:continue
                old=[meta['reference_bp'][str(k)+'.0'][0] for k in group]
                new=[m[key][0] if k==int(i) else meta['reference_bp'][str(k)+'.0'][0] for k in group]
                if max(old)!=max(new) and min(max(old),max(new))<=width*.87:
                    raise ValueError('Group alignment would move. Refit the group explicitly.')
        elif left and xp(p,'w:pPr/w:jc[@w:val="left"]'):
            raise ValueError('Aligned group needs its matching job metadata')
        if xp(p,'w:pPr/w:spacing[@w:lineRule="exact"]') and h+d+1>float(xp(p,'w:pPr/w:spacing/@w:line')[0])/20:
            raise ValueError('Height exceeds fixed line height')
    e.getparent().replace(e,obj)
    return obj

def masked(root,i,j):
    p,e=choose(root,i,j)
    e.getparent().replace(e,E.Element(q('m:oMath')))
    return E.tostring(root)
