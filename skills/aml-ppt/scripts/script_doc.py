"""Word speaking script. Use: python script_doc.py <deck>_script.json <folder with 슬라이드N.PNG> <out.docx> [folder of python-docx]"""
import json,re,sys; from pathlib import Path; sys.path[:0]=sys.argv[4:5]; from docx import Document; from docx.shared import Pt,Cm,RGBColor; from docx.oxml.ns import qn; from docx.oxml import OxmlElement; from docx.enum.text import WD_ALIGN_PARAGRAPH as W; from PIL import Image; from deck import sec
IM=Path(sys.argv[2]); J=json.load(open(sys.argv[1],encoding='utf8')); M=J['slides']; PIC={int(re.findall(r'(\d+)\.',f.name)[0]):f for f in IM.iterdir() if re.search(r'\d+\.png$',f.name,re.I)}; import tempfile; TMP=Path(tempfile.mkdtemp()); D=Document(); s=D.sections[0]; s.page_width,s.page_height=Cm(21),Cm(29.7); s.left_margin=s.right_margin=Cm(1.8); s.top_margin=s.bottom_margin=Cm(1.6)
for n in('Normal','Title','Heading 1','Heading 2'):
    f=D.styles[n].font; f.name='맑은 고딕'; f.color.rgb=RGBColor(0,0,0); D.styles[n].element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),'맑은 고딕')
    for a in('asciiTheme','hAnsiTheme','eastAsiaTheme'): D.styles[n].element.rPr.rFonts.attrib.pop(qn('w:'+a),None)
D.styles['Normal'].font.size=Pt(11); D.styles['Heading 1'].font.size=Pt(15); D.styles['Heading 2'].font.size=Pt(11.5); D.styles['Heading 2'].paragraph_format.space_before=Pt(2); D.styles['Title'].font.size=Pt(20)
def par(w,t,size=11,b=False,i=False,c=None,after=4,sp=None): p=w.add_paragraph(); r=p.add_run(t); r.font.size=Pt(size); r.bold=b; r.italic=i; p.paragraph_format.space_after=Pt(after); p.paragraph_format.line_spacing=sp; (setattr(r.font.color,'rgb',RGBColor.from_string(c)) if c else None); return p
def table(rows,ws,head=True):
    t=D.add_table(len(rows),len(ws)); t.style='Table Grid'; t.autofit=False
    for i,r in enumerate(rows):
        for j,v in enumerate(r):
            q=t.cell(i,j); q.width=Cm(ws[j]); p=q.paragraphs[0]; u=p.add_run(v); u.font.size=Pt(10); u.bold=head and i==0; p.paragraph_format.space_after=Pt(1)
            if head and i==0: e=OxmlElement('w:shd'); [e.set(qn('w:'+k),x) for k,x in(('val','clear'),('fill','D9D9D9'))]; q._tc.get_or_add_tcPr().append(e)
    D.add_paragraph().paragraph_format.space_after=Pt(2); return t
mm=lambda L:round(sum(sec(m['ko']) for m in L)/60); short=[m for m in M if m['short']]
D.add_paragraph(J['title'],style='Title'); par(D,J['who'],11,c='595959')
D.add_heading('사용 방법 (How to use)',1); table([['구분','슬라이드','시간 (계산값)'],['전체 발표',f'{len(M)}장',f'약 {mm(M)}분'],['짧은 발표',f'{len(short)}장: '+', '.join(str(m['n']) for m in short),f'약 {mm(short)}분']],[3,10.4,4]); par(D,'시간은 1분에 270자(띄어쓰기 제외)로 읽고, 슬라이드마다 넘기는 시간 5초를 더해 계산했습니다. 실제 속도는 직접 읽어 보고 확인하십시오. 같은 대본이 PowerPoint의 슬라이드 노트에도 들어 있습니다.',10); par(D,'The grey English line tells you the main idea of each slide. "★ 짧은 발표" marks the slides for the short talk.',10,i=True,c='595959')
if J['readings']: R=[list(x) for x in J['readings']]; R+=[['','']]*(len(R)%2); D.add_heading('숫자와 기호 읽는 법',1); table([['표기','읽는 법']*2]+[R[i]+R[i+1] for i in range(0,len(R),2)],[3,5.7,3,5.7])
D.add_page_break(); D.add_heading('슬라이드별 대본',1)
for m in M:
    t=D.add_table(1,2); t.autofit=False; a,b=t.rows[0].cells; a.width,b.width=Cm(5.4),Cm(12); tr=t.rows[0]._tr.get_or_add_trPr(); tr.append(OxmlElement('w:cantSplit')); im=Image.open(PIC[m['n']]).convert('RGB').resize((640,360)); f=TMP/f"{m['n']}.jpg"; im.save(f,quality=85); a.paragraphs[0].add_run().add_picture(str(f),width=Cm(5.1)); par(a,f"약 {sec(m['ko'])}초"+('   ★ 짧은 발표' if m['short'] else ''),9.5,b=True,c='C00000' if m['short'] else '595959')
    b._tc.remove(b.paragraphs[0]._p); h=b.add_paragraph(f"{m['n']}. {m['title']}",style='Heading 2'); h.paragraph_format.space_after=Pt(2); par(b,m['en'],9.5,i=True,c='7F7F7F',after=3); par(b,m['ko'],11,sp=1.3,after=8)
if J['qa']: D.add_page_break(); D.add_heading('예상 질문과 답변',1)
for q,a in J['qa']: par(D,'Q. '+q,11.5,b=True,after=2); par(D,'A. '+a,11,sp=1.25,after=9)
D.core_properties.author='AML'; D.core_properties.title=J['title']; D.save(sys.argv[3]); print('total',mm(M),'short',mm(short),len(short))
