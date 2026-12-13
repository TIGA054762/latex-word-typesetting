"""Job-scoped XeLaTeX measurements. No shared writable cache or stale reference PDFs."""
import hashlib, json, math, os, re, shutil, subprocess
from pathlib import Path

def find_xelatex():
    path=os.environ.get('XELATEX_EXE') or shutil.which('xelatex')
    if not path or not Path(path).is_file():
        raise FileNotFoundError('Add xelatex to PATH or set XELATEX_EXE to its full path')
    return Path(path).resolve()
def digest(data):return hashlib.sha256(data).hexdigest()
def hashfile(path):return digest(path.read_bytes())
def datahash(obj):return digest(json.dumps(obj,sort_keys=True,ensure_ascii=False).encode())
def stamp(p):
    s=p.stat()
    return [s.st_size,s.st_mtime_ns]
def environment():
    # Font installation, TeX search paths, engine and recorded inputs affect measurements.
    files=[find_xelatex(),Path(os.environ['WINDIR'])/'Fonts',Path(os.environ['LOCALAPPDATA'])/'Microsoft/Windows/Fonts']
    env={k:v for k,v in os.environ.items() if k.upper().startswith(('TEX','XETEX','FONTCONFIG','KPATHSEA'))}
    return datahash([3,env,[(str(p),stamp(p)) for p in files if p.exists()]])
def dependencies(folder,name):
    files={}
    for line in (folder/(name+'.fls')).read_text('utf8',errors='replace').splitlines():
        if not line.startswith('INPUT '):continue
        p=Path(line[6:])
        if not p.is_absolute():p=folder/p
        p=p.absolute()
        if p.is_file() and not p.is_relative_to(folder.absolute()):files[str(p)]=stamp(p)
    return files
def valid(m):
    try:
        return (m['env']==environment() and m['inputs'] and all(stamp(Path(p))==v for p,v in m['inputs'].items()))
    except (KeyError,OSError,ValueError):return False
def load(prior):
    if not prior:return {}
    try:
        file=Path(prior)/'measure.json'
        m=json.loads(file.read_text('utf8'))
        check=m.pop('checksum')
        return m if datahash(m)==check and valid(m) else {}
    except (KeyError,OSError,ValueError,TypeError,AttributeError):return {}
def compile_tex(folder,name,partial=False):
    flags=['-no-pdf'] if partial else []
    with (folder/'compile.txt').open('w',encoding='utf8') as log:
        subprocess.run([str(find_xelatex()),'-recorder','-no-shell-escape','-halt-on-error','-interaction=nonstopmode',*flags,name+'.tex'],
                       cwd=folder,stdout=log,stderr=subprocess.STDOUT,check=True,timeout=180)
    rows={}
    for row in (folder/'layout.tsv').read_text().splitlines():
        key,*v=row.replace('pt','pt ').split()
        if key in rows or len(v)!=3 or any(not u.endswith('pt') for u in v):raise ValueError(row)
        rows[key]=[round(float(u[:-2])*72/72.27,3) for u in v]
        if not all(math.isfinite(x) for x in rows[key]):raise ValueError(row)
    return rows,dependencies(folder,name)
def measure(lines,work,opt,forms):
    header=lines[:next(i+1 for i,x in enumerate(lines) if x.startswith(r'\immediate\write\mf{body '))]
    ctx=datahash(header)
    keys=[s.split('{',1)[1].split('}',1)[0] for s in lines if s.startswith(r'\measure{')]
    ids={k:datahash([ctx,'display',forms[k]]) for k in keys}
    whole=datahash([hashfile(work/'reference.tex'),[(p.name,hashfile(p)) for p in sorted(work.glob('fig*'))]])
    prev=load(opt.get('_prior'))
    if prev.get('context')!=ctx:prev={}
    hit=prev.get('entries',{})
    todo={}
    for k,h in ids.items():
        if h not in hit:todo.setdefault(h,k)
    pdf=work/'reference.pdf'
    match=prev.get('whole')==whole and prev.get('pdf') and not todo
    if match:
        old=Path(opt['_prior'])/pdf.name
        match=old.is_file() and hashfile(old)==prev['pdf']
    mode='full'
    if match:
        shutil.copyfile(old,pdf)
        mode='exact'
    elif prev and opt.get('_incremental'):
        mode='delta'
    if mode=='full':
        rows,inputs=compile_tex(work,'reference')
        used=len(keys)
    else:
        inputs=prev['inputs'].copy()
        used=len(todo)
        if todo:
            delta=header+[r'\measure{'+k+'}{'+forms[k]+'}' for k in todo.values()]+[lines[-1]]
            (work/'delta.tex').write_text('\n'.join(delta),'utf8')
            part,deps=compile_tex(work,'delta',True)
            if part['body']!=prev['body']:raise ValueError('TeX base metrics changed. Run without prior.')
            inputs.update(deps)
            hit.update({h:part[k] for h,k in todo.items()})
        rows={'body':prev['body'],**{k:hit[h] for k,h in ids.items()}}
        (work/'layout.tsv').write_text(''.join(k+' '+' '.join(f'{n*72.27/72:.8f}pt' for n in v)+'\n' for k,v in rows.items()),'ascii')
    if set(rows)!={'body',*keys}:raise ValueError('Missing or unexpected TeX metrics')
    # Keep previous measurements for undo/redo, without persisting unrelated report text.
    entries={**hit,**{h:rows[k] for k,h in ids.items()}}
    m=dict(env=environment(),context=ctx,whole=whole,inputs=inputs,body=rows['body'],
           entries=entries,pdf=hashfile(pdf) if pdf.exists() else None)
    m['checksum']=datahash(m)
    (work/'measure.json').write_text(json.dumps(m,ensure_ascii=False),'utf8')
    opt['_hit']=mode=='exact'
    opt['_stats']=dict(mode=mode,display_count=len(keys),measured=used,
                       cached=sum(h in prev.get('entries',{}) for h in ids.values()) if mode=='exact' else
                       (len(keys)-sum(h in todo for h in ids.values()) if mode=='delta' else 0),
                       full_pdf=pdf.exists())
    return rows
