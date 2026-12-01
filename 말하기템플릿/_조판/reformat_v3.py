import sys, copy
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
src,dst=sys.argv[1],sys.argv[2]
d=Document(src)
def alltext(doc): return "\n".join(p.text for p in doc.paragraphs)+"\n#T#"+"\n".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
before=alltext(d)
def set_rpr(rPr,size_pt):
    for tag,val in (('w:spacing',str(round(-0.03*size_pt*20))),('w:w','100')):
        e=rPr.find(qn(tag))
        if e is None: e=OxmlElement(tag); rPr.append(e)
        e.set(qn('w:val'),val)
# 스타일: 본문(Normal) 배수 1.5, 양쪽 정렬, 글자 단위 줄 나눔, 자간/장평
N=d.styles['Normal']; pf=N.paragraph_format
pf.line_spacing_rule=WD_LINE_SPACING.MULTIPLE; pf.line_spacing=1.5; pf.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
nsz=N.font.size.pt
set_rpr(N.element.get_or_add_rPr(),nsz)
pPr=N.element.get_or_add_pPr(); ww=pPr.find(qn('w:wordWrap'))
if ww is None: ww=OxmlElement('w:wordWrap'); pPr.append(ww)
ww.set(qn('w:val'),'0')
for s in ('Heading 1','Heading 2'):
    st=d.styles[s]; st.paragraph_format.line_spacing_rule=WD_LINE_SPACING.MULTIPLE; st.paragraph_format.line_spacing=1.5
# 단락 직접 서식에서 고정 줄 간격 제거 → 스타일(배수 1.5)을 따르게
body=d.element.body
for p in d.paragraphs:
    sp=p._p.pPr.find(qn('w:spacing')) if p._p.pPr is not None else None
    if sp is not None:
        for a in ('w:line','w:lineRule'):
            if sp.get(qn(a)) is not None: del sp.attrib[qn(a)]
    for r in p.runs:
        sz=r.font.size.pt if r.font.size else nsz
        set_rpr(r._r.get_or_add_rPr(),sz)
# 제목 스타일: 장 제목=제목1, 소제목=제목2
H2_TEXT={'써 보기','나의 첫 문장'}
for p in d.paragraphs:
    t=p.text.strip()
    if p.style.name=='Heading 2' and not t.endswith('첫 문장 카드'): p.style=d.styles['Heading 1']
    elif p.style.name=='Heading 1': pass
    if t in H2_TEXT or t.startswith('첫 문장 카드 ·'): p.style=d.styles['Heading 2']
    if t.endswith('첫 문장 카드') and p.style.name.startswith('Heading'): p.style=d.styles['Heading 1']
# 수동 쪽 나눔 → '단락 앞에서 쪽 나누기'
def is_break_only(p):
    return p.text=='' and any(br.get(qn('w:type'))=='page' for br in p._p.iter(qn('w:br')))
paras=list(d.paragraphs); i=0; carry=False
for idx,p in enumerate(paras):
    if is_break_only(p):
        for br in list(p._p.iter(qn('w:br'))):
            if br.get(qn('w:type'))=='page': br.getparent().remove(br)
        nxt=paras[idx+1] if idx+1<len(paras) else None
        if nxt is not None: nxt.paragraph_format.page_break_before=True
        if not p.paragraph_format.page_break_before:
            p._p.getparent().remove(p._p)
d.save(dst)
after=alltext(Document(dst))
print('TEXT_IDENTICAL' if before.replace('\n','')==after.replace('\n','') else 'TEXT_CHANGED')
