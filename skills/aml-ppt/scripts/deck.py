"""Slide helper for the AML lab style. Units: points on a 960 x 540 (16:9) slide. See references/layouts.md."""
import json
import copy,re; from pathlib import Path; from pptx import Presentation; from pptx.util import Pt; from pptx.dml.color import RGBColor; from pptx.enum.text import PP_ALIGN as AL,MSO_ANCHOR as AN; from pptx.enum.shapes import MSO_SHAPE as S,MSO_CONNECTOR; from pptx.opc.constants import RELATIONSHIP_TYPE as RT; from pptx.oxml import parse_xml; from pptx.oxml.ns import qn; from PIL import Image
A=Path(__file__).resolve().parent.parent/'assets'; NS='xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'; F='맑은 고딕'; TNR='Times New Roman'
HEX=dict(bk='000000',wh='FFFFFF',bl='0066FF',tb='0070C0',rd='FF0000',dr='C00000',gy='7F7F7F',pu='7030A0',lg='F2F2F2',hd='BFBFBF',sl='6C8CCB',dk='2F528F',tx='595959')
rgb=lambda c:RGBColor.from_string(HEX.get(c,c)); A3=dict(l=AL.LEFT,c=AL.CENTER,r=AL.RIGHT); V3=dict(t=AN.TOP,m=AN.MIDDLE,b=AN.BOTTOM)
def fill(s,c): (s.fill.background() if c is None else (s.fill.solid(),setattr(s.fill.fore_color,'rgb',rgb(c))))
def line(s,c,w=1.0,dash=None):
    if c is None: s.line.fill.background(); return
    s.line.fill.solid(); s.line.color.rgb=rgb(c); s.line.width=Pt(w)
    if dash: s.line._get_or_add_ln().append(parse_xml(f'<a:prstDash {NS} val="{dash}"/>'))
def put(tf,text,size=13,c='bk',b=False,al='l',sp=None,after=0,font=None,tick=False):
    """**bold**  !!red bold!!  [[blue bold]]"""
    tf.word_wrap=True
    for i,q in enumerate(text if isinstance(text,list) else [text]):
        q,o=q if isinstance(q,tuple) else (q,{}); p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.alignment=A3[o.get('al',al)]; p.space_after=Pt(o.get('after',after)); 
        if sp: p.line_spacing=sp
        if o.get('tick',tick): pr=p._p.get_or_add_pPr(); pr.set('marL','203200'); pr.set('indent','-203200'); pr.append(parse_xml(f'<a:buFont {NS} typeface="Wingdings" pitchFamily="2" charset="2"/>')); pr.append(parse_xml(f'<a:buChar {NS} char="ü"/>'))
        for s in re.split(r'(\*\*.+?\*\*|!!.+?!!|\[\[.+?\]\])',q):
            if not s: continue
            m=s[:2] in('**','!!','[['); r=p.add_run(); r.text=s[2:-2] if m else s; r.font.size=Pt(o.get('size',size)); r.font.bold=True if m else o.get('b',b); r.font.color.rgb=rgb({'!!':'rd','[[':'tb'}.get(s[:2],o.get('c',c)) if m else o.get('c',c))
            if font: r.font.name=font; r._r.get_or_add_rPr().append(parse_xml(f'<a:ea {NS} typeface="{F}"/>'))
sec=lambda t:int(round((len(re.sub(r'\s','',t))/270*60+5)/5)*5)  # 270 letters a minute + 5 s to change the slide
class Deck:
    def __init__(d,title,school=None,lab=None):
        """school, lab: own logo files (default: TUK and AML)"""
        d.school,d.lab_=Path(school or A/'tuk.jpg'),Path(lab or A/'aml.png')
        d.p=Presentation(); d.p.slide_width,d.p.slide_height=Pt(960),Pt(540); d.p.core_properties.title=title; d.p.core_properties.author='AML'; m=d.p.slide_master; th=m.part.part_related_by(RT.THEME); x=th.blob.decode('utf8')
        for k,v in dict(dk1='000000',lt1='FFFFFF',dk2='595959',lt2='F2F2F2',accent1='0066FF',accent2='C00000',accent3='7030A0',accent4='0070C0',accent5='70AD47',accent6='7F7F7F').items(): x=re.sub(rf'<a:{k}>.*?</a:{k}>',f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>',x,flags=re.S)
        for k in('majorFont','minorFont'): x=re.sub(rf'(<a:{k}>\s*<a:latin typeface=)"[^"]*"([^>]*>\s*<a:ea typeface=)"[^"]*"',rf'\1"{F}"\2"{F}"',x)
        th._blob=x.encode('utf8'); L=list(d.p.slide_layouts); d.body,d.blank=L[5],L[6]; d.meta=[]
        for l in L:
            if l not in(d.body,d.blank): d.p.slide_layouts.remove(l)
        d.body.name,d.blank.name='Content','Cover'
        for l in(d.body,d.blank):
            for s in list(l.placeholders):
                if s.placeholder_format.type!=1 or l is d.blank: s._element.getparent().remove(s._element)
        for s in list(m.placeholders):
            if s.placeholder_format.type in(13,15,16): s._element.getparent().remove(s._element)
        t=d.body.placeholders[0]; t.left,t.top,t.width,t.height=Pt(33),Pt(36),Pt(780),Pt(34); b=t.text_frame._txBody; bp=b.find(qn('a:bodyPr')); [bp.set(k,'0') for k in('lIns','rIns','tIns','bIns')]; bp.set('anchor','ctr'); [bp.remove(e) for e in list(bp)]; ls=b.find(qn('a:lstStyle')); [ls.remove(e) for e in list(ls)]; ls.append(parse_xml(f'<a:lvl1pPr {NS} algn="l"><a:defRPr sz="2400" b="1"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr>'))
        d.body.shapes._spTree.append(parse_xml(f'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" {NS}><p:nvSpPr><p:cNvPr id="90" name="Subtitle"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="13"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{Pt(33)}" y="{Pt(71)}"/><a:ext cx="{Pt(880)}" cy="{Pt(22)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="l"><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/><a:defRPr sz="1500" b="1"><a:solidFill><a:srgbClr val="7F7F7F"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr lang="ko-KR"/><a:t>소제목</a:t></a:r></a:p></p:txBody></p:sp>'))
        q=d.p.slides.add_slide(d.blank); d.s=q; d.slash([(42,34),(66,0),(81,0),(57,34)]); d.slash([(796,540),(822,508),(847,508),(821,540)]); d.img(d.school,838,6,w=110,alt='학교 로고'); d.img(d.lab_,10,506,w=78,alt='연구실 로고')
        n=d.text('',880,512,50,18,11,'gy',al='r'); n.text_frame.paragraphs[0]._p.append(parse_xml(f'<a:fld {NS} id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum"><a:rPr lang="ko-KR" sz="1100"><a:solidFill><a:srgbClr val="7F7F7F"/></a:solidFill></a:rPr><a:t>‹#›</a:t></a:fld>'))
        for s in list(q.shapes):
            e=copy.deepcopy(s._element)
            for bl in e.iter(qn('a:blip')): bl.set(qn('r:embed'),d.body.part.relate_to(q.part.related_part(bl.get(qn('r:embed'))),RT.IMAGE))
            d.body.shapes._spTree.append(e)
        i=d.p.slides._sldIdLst; d.p.part.drop_rel(i[0].get(qn('r:id'))); i.remove(i[0])
    def note(d,title,en,ko,short): d.s.notes_slide.notes_text_frame.text=f"[약 {sec(ko)}초{' · 짧은 발표에 포함' if short else ''}]\n{ko}"; d.meta.append(dict(n=len(d.p.slides),title=title,en=en,ko=ko,short=short))
    def blank_slide(d,title,en,ko,short=True): d.s=d.p.slides.add_slide(d.blank); d.note(title,en,ko,short); return d
    def new(d,num,title,sub,en,ko,short=False):
        d.s=d.p.slides.add_slide(d.body); t=d.s.shapes.title.text_frame.paragraphs[0]; r=t.add_run(); r.text=num+' '; r.font.color.rgb=rgb('bl'); t.add_run().text=title; d.s.placeholders[13].text_frame.text=sub; d.note(f'{title}: {sub}',en,ko,short); return d
    def slash(d,pts): return d.poly(pts,'sl','000000',.75)
    def poly(d,pts,f,l=None,w=1): b=d.s.shapes.build_freeform(Pt(pts[0][0]),Pt(pts[0][1]),1.0); b.add_line_segments([(Pt(x),Pt(y)) for x,y in pts[1:]],close=True); s=b.convert_to_shape(); fill(s,f); line(s,l,w); s.shadow.inherit=False; return s
    def text(d,t,x,y,w,h,size=13,c='bk',b=False,al='l',an='t',**k):
        s=d.s.shapes.add_textbox(Pt(x),Pt(y),Pt(w),Pt(h)); f=s.text_frame; f.margin_left=f.margin_right=f.margin_top=f.margin_bottom=0; f.vertical_anchor=V3[an]; put(f,t,size,c,b,al,**k); return s
    def ul(d,items,x,y,w,h,size=13,after=6,**k): return d.text(items,x,y,w,h,size,after=after,tick=True,**k)
    def box(d,x,y,w,h,f='wh',l='bk',t=None,size=12,c='bk',b=False,al='c',an='m',lw=1,shape=S.RECTANGLE,m=5,adj=None,dash=None,**k):
        s=d.s.shapes.add_shape(shape,Pt(x),Pt(y),Pt(w),Pt(h)); fill(s,f); line(s,l,lw,dash); s.shadow.inherit=False
        if adj is not None: s.adjustments[0]=adj
        tf=s.text_frame; tf.margin_left=tf.margin_right=Pt(m); tf.margin_top=tf.margin_bottom=Pt(2); tf.vertical_anchor=V3[an]
        if t: put(tf,t,size,c,b,al,**k)
        return s
    def lab(d,t,x,y,w,h=20,f='pu',size=11): return d.box(x,y,w,h,f,'bk',t,size,'wh',lw=.75,m=2)
    def out(d,x,y,w,h,c='rd',lw=2,dash=None): return d.box(x,y,w,h,None,c,lw=lw,dash=dash)
    def ln(d,x1,y1,x2,y2,c='pu',w=1.75,dash=None,head=True,tail=False):
        s=d.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Pt(x1),Pt(y1),Pt(x2),Pt(y2)); line(s,c,w,dash); e=s.line._get_or_add_ln()
        for k,v in(('headEnd',tail),('tailEnd',head)):
            if v: e.append(parse_xml(f'<a:{k} {NS} type="triangle" w="med" len="med"/>'))
        return s
    def img(d,f,x,y,w=None,h=None,alt='',border=None):
        s=d.s.shapes.add_picture(str(f),Pt(x),Pt(y),Pt(w) if w else None,Pt(h) if h else None); s._element.nvPicPr.cNvPr.set('descr',alt)
        if border: line(s,border,1.5)
        return s
    def cap(d,t,x,y,w): return d.text(f'< {t} >',x,y,w,17,11.5,al='c')
    def fig(d,f,cap,x=33,y=98,w=894,h=345):
        """returns the exact rectangle of the picture (x,y,w,h)"""
        a=Image.open(f); r=a.width/a.height; ww=min(w,h*r); hh=ww/r; xx=x+(w-ww)/2; d.img(f,xx,y,w=ww,alt=cap); d.cap(cap,x,y+hh+2,w); return xx,y,ww,hh
    def tab(d,x,y,w,cols,rows,rh=26,hh=26,size=12,best=None,left=(),bold0=True,merge=()):
        g=d.s.shapes.add_table(len(rows)+1,len(cols),Pt(x),Pt(y),Pt(w),Pt(hh+rh*len(rows))); t=g.table; tp=t._tbl.tblPr; tp.set('bandRow','0'); tp.find(qn('a:tableStyleId')).text='{5940675A-B579-460E-94D1-54222C63F5DA}'; tot=sum(c[1] for c in cols)
        for j,(n,v) in enumerate(cols): t.columns[j].width=Pt(w*v/tot)
        for i in range(len(rows)+1):
            t.rows[i].height=Pt(hh if i==0 else rh)
            for j in range(len(cols)):
                q=t.cell(i,j); v=cols[j][0] if i==0 else rows[i-1][j]; q.margin_left=q.margin_right=Pt(5); q.margin_top=q.margin_bottom=Pt(1); q.vertical_anchor=AN.MIDDLE; bst=i>0 and i-1==best; put(q.text_frame,v,size,'wh' if bst else 'bk',i==0 or bst or (j==0 and bold0),'l' if j in left and i>0 else 'c',font=TNR); q.fill.solid(); q.fill.fore_color.rgb=rgb('hd' if i==0 else 'tb' if bst else 'lg' if j==0 else 'wh')
        for (r1,c1,r2,c2) in merge: t.cell(r1,c1).merge(t.cell(r2,c2))
        return t
    # ---------- ready-made slides and blocks
    def cover(d,title,subtitle,info,en,ko,photo=None):
        """title: list of 1-2 lines (max ~18 Korean letters each); info: list such as [lab, name, date]"""
        d.blank_slide('표지',en,ko); d.img(photo or A/'cover.jpg',0,0,w=960,h=540,alt='표지 사진'); d.slash([(700,540),(905,212),(960,212),(960,290),(804,540)]); d.box(44,38,300,46,'wh',None); d.img(d.school,50,44,w=140,alt='학교 로고'); d.img(d.lab_,214,42,w=112,alt='연구실 로고')
        d.text(title,48,190,600,90,30,'0000FF',True); d.text(subtitle,48,290,430,50,17); d.text(info,48,430,380,80,12.5,after=3); return d
    def contents(d,items,en,ko,icon=None):
        """ring with 4-8 rounded boxes, clockwise from the top; items: 'Line 1\nLine 2'"""
        import math; d.blank_slide('CONTENTS',en,ko); d.img(d.school,48,34,w=140,alt='학교 로고'); d.img(d.lab_,800,36,w=100,alt='연구실 로고'); d.text('CONTENTS',50,140,260,50,34); d.slash([(20,400),(190,200),(262,200),(92,400)])
        d.box(430,78,390,390,None,'hd',lw=17,shape=S.OVAL); d.poly([(505,96),(549,87),(530,128)],'hd'); d.img(icon or A/'robot_icon.png',545,190,w=165,alt='아이콘'); n=len(items)
        for i,t in enumerate(items): a=2*math.pi*i/n; d.box(625+215*math.sin(a)-75,273-195*math.cos(a)-28,150,56,'wh','bk',t.split('\n'),14.5,'5B5BD6',True,shape=S.ROUNDED_RECTANGLE,lw=1.25)
        return d
    def end(d,line,en,ko):
        d.blank_slide('감사합니다',en,ko); d.img(A/'end.jpg',0,0,w=960,h=540,alt='배경'); d.slash([(700,540),(905,212),(960,212),(960,290),(804,540)]); d.text('감사합니다',70,190,400,60,40,'0000FF',True); d.box(66,262,240,60,'wh',None); d.img(d.school,76,266,w=212,alt='학교 로고'); d.box(66,330,150,40,'wh',None); d.img(d.lab_,80,333,w=100,alt='연구실 로고'); d.text(line,70,388,500,24,15,b=True); return d
    def chain(d,items,y,h=58,size=13,x=45,w=868):
        """coloured process boxes with grey arrows; items: 'Head\n(detail)'"""
        C5=[('FFF2CC','BF9000'),('E2EFDA','548235'),('DEEBF7','2E75B6'),('E2D5EE','7030A0'),('F8CBAD','C00000'),('EDEDED','7F7F7F')]; n=len(items); g=28; bw=(w-g*(n-1))/n
        for i,t in enumerate(items):
            f,l=C5[i%6]; d.box(x+i*(bw+g),y,bw,h,f,l,t.split('\n'),size,b=True,shape=S.ROUNDED_RECTANGLE,lw=1.5)
            if i<n-1: d.box(x+i*(bw+g)+bw+3,y+h/2-9,22,18,'7F7F7F',None,shape=S.RIGHT_ARROW)
    def goals(d,items,y=104,step=62):
        """numbered grey tabs; items: (head, one-line detail), up to 4 with step 62"""
        for i,(h,t) in enumerate(items): v=y+i*step; d.box(45,v,52,step-4,'E7E9F0',None,str(i+1),18,b=True,shape=S.FLOWCHART_OFFPAGE_CONNECTOR); d.text(h,118,v+4,780,20,15,'tb',True); d.text(t,118,v+27,790,20,14)
    def stairs(d,items,y=108):
        """limitations: (problem, solution), up to 5 descending coloured bars"""
        for i,(a,b) in enumerate(items): f=('1F3864','2E75B6','548235','BF9000','C00000')[i%5]; x,v=45+i*42,y+i*66; d.box(x,v,390,46,f,None,a,16,'wh',True); d.box(x+398,v+13,34,20,'7F7F7F',None,shape=S.RIGHT_ARROW); d.box(x+440,v,262,46,'wh',f,b,13,b=True,lw=1.5)
    def timeline(d,items,y=372):
        """road map with 3-5 points, text up and down in turn; items: (head, [line1, line2])"""
        d.ln(50,y,915,y,'7F7F7F',1.5); n=len(items); g=860/n
        for i,(h,t) in enumerate(items): x=50+g*(i+.5); up=i%2==0; d.ln(x,y-26 if up else y+12,x,y-12 if up else y+28,'7F7F7F',1.25,head=False); d.box(x-14,y-14,28,28,'E7E9F0','7F7F7F',str(i+1),13,b=True,shape=S.OVAL,m=0); d.text([(h,dict(size=15,b=True,c='tb'))]+[(q,{}) for q in t],x-125,y-84 if up else y+32,250,58,13,al='c')
    def save(d,pptx,readings=(),qa=(),title='발표 대본',who=''):
        """writes the PowerPoint and <name>_script.json for script_doc.py. readings: (sign, how to say it); qa: (question, answer)"""
        pptx=Path(pptx); d.p.save(pptx); j=pptx.with_name(pptx.stem+'_script.json'); json.dump(dict(title=title,who=who,slides=d.meta,readings=list(readings),qa=list(qa)),open(j,'w',encoding='utf8'),ensure_ascii=False,indent=1); print(len(d.meta),'slides,',round(sum(sec(m['ko']) for m in d.meta)/60),'min; short',sum(m['short'] for m in d.meta),'slides,',round(sum(sec(m['ko']) for m in d.meta if m['short'])/60),'min;',j)
