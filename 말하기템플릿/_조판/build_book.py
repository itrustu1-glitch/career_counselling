# 신국판(152x225mm) 조판용 docx 생성 + 쪽수 측정
import re, glob, sys
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
root, out = sys.argv[1], sys.argv[2]
BODY='NanumMyeongjo'; HEAD='NanumBarunGothic'
PARTS=[("1부","설명 없는 말","1부_설명없는말","나보다 말 잘하는 에이전트 앞에서"),
       ("2부","역할 없는 말","2부_역할없는말","경험 없는 데이터 앞에서"),
       ("3부","수고 없는 말","3부_수고없는말","대면 없는 깔끔함 앞에서")]
def clean(t): return re.sub(r'<!--.*?-->','',t,flags=re.S)
def parse(path):
    t=clean(open(path,encoding='utf-8').read()); title=None; body=[]; work=[]; cur=body
    for block in re.split(r'\n\s*\n',t):
        b=block.strip()
        if not b: continue
        if b.startswith('# '): 
            if title is None: title=b[2:].strip()
            continue
        if b.startswith('## '): title=re.sub(r'\s*\(가제\)','',b[3:].splitlines()[0]).strip(); continue
        if b.startswith('### 써 보기'): cur=work; continue
        cur.append(b)
    return title, body, work
doc=Document()
def font(run,name,size,bold=False):
    run.font.name=name; run.font.size=Pt(size); run.bold=bold
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),name)
st=doc.styles['Normal']; st.font.name=BODY; st.font.size=Pt(10.5)
st.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),BODY)
pf=st.paragraph_format; pf.line_spacing_rule=WD_LINE_SPACING.EXACTLY; pf.line_spacing=Pt(21)
pf.space_after=Pt(0); pf.space_before=Pt(0)
sec=doc.sections[0]; sec.page_width=Mm(152); sec.page_height=Mm(225)
sec.top_margin=Mm(25); sec.bottom_margin=Mm(28); sec.left_margin=Mm(25); sec.right_margin=Mm(25)
sec.footer_distance=Mm(10)
s=doc.settings.element; m=OxmlElement('w:mirrorMargins'); s.append(m)
# page numbers
fp=sec.footer.paragraphs[0]; fp.alignment=WD_ALIGN_PARAGRAPH.CENTER
r=fp.add_run(); 
for tag,txt in (('begin',None),(None,'PAGE'),('end',None)):
    if tag: e=OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'),tag)
    else: e=OxmlElement('w:instrText'); e.text=txt
    r._element.append(e)
font(r,BODY,8)
def odd():
    doc.add_section(WD_SECTION.ODD_PAGE)
def pb():
    p=doc.add_paragraph(); p.add_run().add_break(WD_BREAK.PAGE)
def blank(n=1):
    for _ in range(n): doc.add_paragraph()
def line(text,name=BODY,size=10,bold=False,align=None,indent=False):
    p=doc.add_paragraph(); 
    if align: p.alignment=align
    if indent: p.paragraph_format.first_line_indent=Pt(10.5)
    font(p.add_run(text),name,size,bold); return p
def body(paras):
    for x in paras:
        if x.startswith('>'):
            blank(); line(x.lstrip('> ').strip(),BODY,10.5,True,WD_ALIGN_PARAGRAPH.CENTER); blank()
        else:
            p=line(x.replace('\n',' '),BODY,10.5,indent=True); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
def head(text,level,size,align=None):
    p=doc.add_paragraph(style=f'Heading {level}')
    if align: p.alignment=align
    pf=p.paragraph_format; pf.space_before=Pt(0); pf.space_after=Pt(0); pf.keep_with_next=True
    r=p.add_run(text); font(r,HEAD,size,True); r.font.color.rgb=RGBColor(0,0,0); return p
def opener(label,title):
    blank(4); line(label,HEAD,9,False); head(title,2,15); blank(2)
def workpage(work):
    pb(); blank(2); line('써 보기',HEAD,11,True); blank()
    for x in work:
        if x.startswith('>'): line(x.lstrip('> ').strip(),BODY,10.5,True)
        else:
            for l in x.splitlines(): line(l.lstrip('- ').strip() if l.startswith('- ') else l)
        blank()
    pb(); blank(1); line('나의 첫 문장',HEAD,10,True); blank()
    for _ in range(17): line('_'*34,BODY,10.5)
# 앞부속
blank(8); line('말하기 템플릿',HEAD,16,True,WD_ALIGN_PARAGRAPH.CENTER); pb(); pb()
blank(6); line('말하기 템플릿',HEAD,24,True,WD_ALIGN_PARAGRAPH.CENTER); blank()
line('AI보다 덜 똑똑한 인간의 말하기 연습',BODY,11,False,WD_ALIGN_PARAGRAPH.CENTER); blank(6)
line('권기선 지음',BODY,11,False,WD_ALIGN_PARAGRAPH.CENTER); pb()
blank(18); line('말하기 템플릿',BODY,8); line('© 권기선, 2027',BODY,8); line('(판권 정보 자리)',BODY,8); pb()
blank(4); line('일러두기',HEAD,11,True); blank()
body(["이 책에 실린 장면은 저자가 상담실·강의실·교육 현장에서 만난 사람들의 이야기를 바탕으로 하되, 개인을 알아볼 수 없도록 여러 사례를 섞고 세부를 바꾸어 재구성했다. 등장인물의 나이·직업·상황은 실제와 다르며, 이름은 쓰지 않았다.",
      "각 글의 끝에는 '써 보기' 쪽을 두었다. 그 장의 첫 문장을 자기 말로 바꿔 써 보는 자리다."])
pb()
blank(2); line('차례',HEAD,13,True); blank(); line('이 책을 읽는 법'); line('프롤로그 — 말해야 산다')
for n,name,d,_ in PARTS:
    blank(); line(f'{n} {name}',HEAD,10,True); line(f'    {n}를 열며')
    for f in sorted(glob.glob(f'{root}/{d}/0[1-9]_*.md')): line('    '+parse(f)[0])
    line('    첫 문장 카드')
# 이 책을 읽는 법
pb(); t,b,w=parse(f'{root}/00_이책을읽는법.md'); blank(2); head(t,1,13); blank(); body(b)
# 프롤로그
pb(); t,b,w=parse(f'{root}/00_프롤로그_말해야산다_초고.md'); blank(4); line('PROLOGUE',HEAD,9,False); head('프롤로그 — '+t.replace('프롤로그 — ',''),1,15); blank(2); body(b)
for n,name,d,sub in PARTS:
    pb(); blank(9); line(n,HEAD,11,False,WD_ALIGN_PARAGRAPH.CENTER); head(f'{n} {name}' if False else name,1,20,WD_ALIGN_PARAGRAPH.CENTER)
    blank(); line(sub,BODY,10,False,WD_ALIGN_PARAGRAPH.CENTER); pb()
    t,b,w=parse(f'{root}/{d}/_여는글.md'); pb(); blank(2); head(t,2,13); blank(); body(b)
    for f in sorted(glob.glob(f'{root}/{d}/0[1-9]_*.md')):
        t,b,w=parse(f); pb(); num,_,tt=t.partition('. '); opener(f'{n} · {num}',tt); body(b)
        if w: workpage(w)
    pb(); blank(9); head(f'{n} 첫 문장 카드',2,15,WD_ALIGN_PARAGRAPH.CENTER); blank()
    line('필요할 때 꺼내 쓰고, 내 말로 바꿔 써 보세요.',BODY,10,False,WD_ALIGN_PARAGRAPH.CENTER)
    bank=open(glob.glob(f'{root}/{d}/00_*.md')[0],encoding='utf-8').read().split('첫 문장 카드')[1].split('\n## ')[0]
    for l in bank.splitlines():
        if l.startswith('|') and '---' not in l and '대상' not in l:
            a,c=[x.strip() for x in l.strip('|').split('|')][:2]
            pb(); blank(5); line(f'첫 문장 카드 · {a}',HEAD,9,True,WD_ALIGN_PARAGRAPH.CENTER); blank(2)
            line(c,BODY,12,True,WD_ALIGN_PARAGRAPH.CENTER); blank(3)
            line('내 말로 바꾸면',HEAD,9,False,WD_ALIGN_PARAGRAPH.CENTER); blank()
            for _ in range(4): line('_'*34,BODY,10.5,False,WD_ALIGN_PARAGRAPH.CENTER)
cp=doc.core_properties; cp.title='말하기 템플릿'; cp.author='권기선'; cp.subject='AI보다 덜 똑똑한 인간의 말하기 연습'
doc.save(out)
