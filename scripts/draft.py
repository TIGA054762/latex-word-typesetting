"""Build a fresh, simple A4 DOCX draft from UTF-8 JSON blocks."""
from pathlib import Path
import sys,math,re,json
from docx import Document
from docx.shared import Mm,Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from layout import equation,sha,xp,txt
def make(source,folder):
    source=Path(source).resolve();folder=Path(folder);folder.mkdir(parents=True,exist_ok=False)
    inp=json.loads(source.read_text('utf-8-sig'))
    d=Document()
    section=d.sections[0];section.page_width=Mm(210);section.page_height=Mm(297)
    section.left_margin=section.right_margin=Mm(27)
    section.top_margin=section.bottom_margin=Mm(25)
    for node in d.styles['Title'].element.xpath('./w:pPr/w:pBdr'):
        node.getparent().remove(node)
    normal=d.styles['Normal'];normal.font.name='Times New Roman';normal.font.size=Pt(12)
    normal.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'宋体')
    footer=section.footer.paragraphs[0];footer.alignment=1
    field=OxmlElement('w:fldSimple');field.set(qn('w:instr'),'PAGE');footer._p.append(field)
    cfg={'roles':{},'math':{},'protect':[],'keep_next':[],'size':12,'leading':20}
    for block in inp['blocks']:
        role=block.get('role','body');text=block.get('text','');idx=len(d._element.body)-1
        if role=='tbl':
            cells=block['rows'];t=d.add_table(rows=len(cells),cols=len(cells[0]));t.style='Normal Table'
            borders=OxmlElement('w:tblBorders')
            for edge in ('top','bottom','insideH','insideV','left','right'):
                v=OxmlElement('w:'+edge)
                v.set(qn('w:val'),'single' if edge in ('top','bottom') else 'nil')
                v.set(qn('w:sz'),'9');v.set(qn('w:color'),'333333');borders.append(v)
            t._tbl.tblPr.append(borders)
            header=OxmlElement('w:tblHeader');t.rows[0]._tr.get_or_add_trPr().append(header)
            for ri,(row,values) in enumerate(zip(t.rows,cells)):
                if len(row.cells)!=len(values):raise ValueError('Row width')
                for c,v in zip(row.cells,values):
                    par=c.paragraphs[0];par.alignment=1
                    par.paragraph_format.space_before=Pt(2);par.paragraph_format.space_after=Pt(2)
                    run=par.add_run(str(v));run.bold=ri==0;run.font.size=Pt(10.5)
                    if not ri:
                        bar=OxmlElement('w:tcBorders');rule=OxmlElement('w:bottom')
                        rule.set(qn('w:val'),'single');rule.set(qn('w:sz'),'5');bar.append(rule);c._tc.get_or_add_tcPr().append(bar)
            continue
        if role=='code':
            for line in text.split('\n'):
                n=len(d._element.body)-1;p=d.add_paragraph();r=p.add_run(line)
                r.font.name='Consolas';r.font.size=Pt(10);p.paragraph_format.space_after=Pt(0)
                cfg['roles'][str(n)]='code';cfg['protect'].append(n)
            continue
        p=d.add_paragraph(style={'title':'Title','h1':'Heading 1','h2':'Heading 2','h3':'Heading 3','caption':'Caption'}.get(role,'Normal'))
        cfg['roles'][str(idx)]=role
        if role=='image':
            p.add_run().add_picture(str(source.parent/block['path']),width=Mm(min(155,block.get('width_mm',140))))
            p.alignment=1;p.paragraph_format.keep_with_next=True
        elif role=='display':
            m=OxmlElement('m:oMathPara');m.append(equation(text));p._p.append(m)
            cfg['math'][str(idx)+'.0']={'tex':text}
        else:
            spans=text.split('$')
            if len(spans)%2==0:raise ValueError('Unpaired inline $')
            for j,part in enumerate(spans):
                if j%2:
                    p._p.append(equation(part));cfg['math'][str(idx)+'.'+str(j//2)]={'tex':part}
                elif part:p.add_run(part)
            if role in ('caption','title'):p.alignment=1
            if role in ('title','h1','h2','h3','caption'):
                for r in p.runs:r.font.color.rgb=__import__('docx').shared.RGBColor(0,0,0)
        if block.get('keep'):cfg['keep_next'].append(idx)
    dst=folder/'draft.docx';d.save(dst);cfg['source_sha256']=sha(dst)
    (folder/'layout.json').write_text(json.dumps(cfg,ensure_ascii=False,indent=2),encoding='utf8')
    print(dst)
if __name__=='__main__':make(*sys.argv[1:])
