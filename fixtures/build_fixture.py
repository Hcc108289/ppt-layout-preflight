#!/usr/bin/env python3
"""Build the editable, four-slide font portability fixture. Does not install fonts."""
from __future__ import annotations
import argparse, io, subprocess, zipfile
from datetime import datetime
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE

HERE = Path(__file__).resolve().parent
W,H = 864,486
PAPER, INK, MUTE, BLUE, LIME, LINE, OLD, CREAM = 'F6F4ED','172F36','465C60','234F55','D8EA84','C7CFC8','D2DAC5','FFFFFF'
CN, TEXT, NARROW = 'Noto Sans CJK SC', 'Liberation Sans', 'Barlow Condensed'

def color(v): return RGBColor.from_string(v)
def rect(s,x,y,w,h,fill):
    el=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Pt(x),Pt(y),Pt(w),Pt(h));el.fill.solid();el.fill.fore_color.rgb=color(fill);el.line.fill.background()
    return el
def ellipse(s,x,y,d,fill):
    el=s.shapes.add_shape(MSO_SHAPE.OVAL,Pt(x-d/2),Pt(y-d/2),Pt(d),Pt(d));el.fill.solid(); el.fill.fore_color.rgb=color(fill);el.line.fill.background()
    return el
def stroke(s,points,width,fill):
    for (x,y),(x2,y2) in zip(points,points[1:]):
        el=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Pt(x),Pt(y),Pt(x2),Pt(y2)); el.line.color.rgb=color(fill);el.line.width=Pt(width)
def txt(s,name,v,x,y,w,h,pt,face=CN,c=INK,bold=False,wrap=False,align=PP_ALIGN.LEFT):
    el=s.shapes.add_textbox(Pt(x),Pt(y),Pt(w),Pt(h));el.name=name
    tf=el.text_frame;tf.clear();tf.auto_size=MSO_AUTO_SIZE.NONE;tf.word_wrap=wrap;tf.vertical_anchor=MSO_ANCHOR.TOP
    tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=Pt(0)
    p=tf.paragraphs[0];p.alignment=align;p.space_before=p.space_after=Pt(0)
    r=p.add_run();r.text=v;r.font.name=face;r.font.size=Pt(pt);r.font.color.rgb=color(c);r.font.bold=bold
    rp=r._r.get_or_add_rPr();rp.set('lang','zh-CN' if face==CN else 'en-US')
    for role in ['ea','cs']:
        q=OxmlElement('a:'+role);q.set('typeface',face);rp.append(q)
    return el
def bg(s,v=PAPER):
    s.background.fill.solid();s.background.fill.fore_color.rgb=color(v)
def spine(s,n):
    rect(s,38,437,788,0.9,LINE);txt(s,'Footer label','校园夜行试验 · 演示样本',38,448,365,20,10,c=MUTE)
    txt(s,'Slide ID',f'{n:02d} / 04',713,449,112,22,12,TEXT,c=MUTE,align=PP_ALIGN.RIGHT)
def intro(s,n,v):
    bg(s);spine(s,n);txt(s,'Section label','校园夜行试验',38,30,300,26,15,c=MUTE)
    txt(s,'Section number',f'FIELD NOTES     {n:02d}',635,33,190,18,12,TEXT,c=MUTE,align=PP_ALIGN.RIGHT)
    txt(s,'Slide title',v,38,76,783,56,34,bold=True)
def route(s,x,y,scale=1):
    coords=[(15,203),(63,203),(115,151),(115,110),(162,63),(222,63),(257,28)]
    pts=[(x+a*scale,y+b*scale) for a,b in coords];stroke(s,pts,max(2,5*scale),LIME)
    for k,(a,b) in enumerate(pts):
        if k in [0,2,4,6]:
            ellipse(s,a,b,16*scale,LIME);ellipse(s,a,b,7*scale,BLUE)
def first(p):
    s=p.slides.add_slide(p.slide_layouts[6]);bg(s)
    rect(s,490,0,374,486,BLUE)
    txt(s,'Series mark','校园夜行试验',38,31,445,30,15,c=MUTE)
    txt(s,'Risk title','Mobility after midnight',38,157,397,113,46,NARROW,wrap=True)
    txt(s,'Subtitle anchor','深夜里的最后一班校园巴士',40,224,455,36,20,c=MUTE)
    rect(s,39,313,403,1,LINE)
    txt(s,'Programme time','16:10',39,331,118,51,35,TEXT,bold=True)
    txt(s,'Programme location','大学生活动中心',174,333,257,32,16)
    txt(s,'Programme room','一层 · 报告厅',174,361,257,28,13,c=MUTE)
    txt(s,'Cover caption','课程答辩 · 项目演示样本',39,449,390,21,10,c=MUTE)
    for j in range(5): stroke(s,[(517,127+58*j),(838,127+58*j)],.55,'396066')
    for j in range(5): stroke(s,[(542+66*j,105),(542+66*j,380)],.55,'396066')
    route(s,532,109,1.09)
    txt(s,'Route number','N / 07',520,33,215,39,21,TEXT,c=LIME,bold=True)
    txt(s,'Map legend','林荫线',520,399,163,41,24,c='F8F8ED',bold=True)
    txt(s,'Map annotation','NIGHT ROUTE',655,417,176,18,13,TEXT,c=LIME,align=PP_ALIGN.RIGHT)
def second(p):
    s=p.slides.add_slide(p.slide_layouts[6]);intro(s,2,'校园夜班车时刻表')
    txt(s,'Page deck','沿林荫线，夜间也能从图书馆坐车回宿舍。',39,145,775,37,19,c=MUTE)
    rect(s,39,202,787,1,LINE)
    for i,(t,place,detail) in enumerate([('21:40','图书馆西门','末场自习结束后发车'),('21:48','活动中心','站台在剧场入口对面'),('22:02','北区宿舍','终点站')]):
        y=223+i*65
        txt(s,'Departure '+str(i),t,39,y,153,43,25,TEXT,bold=True)
        txt(s,'Station '+str(i),place,226,y+1,263,38,20)
        txt(s,'Notes '+str(i),detail,516,y+3,306,37,16,c=MUTE)
        if i<2: rect(s,39,y+46,786,.7,LINE)
def fontfile(family):
    found = subprocess.check_output(['fc-match','-f','%{family}\n%{file}\n',family],text=True).splitlines()
    if len(found)<2 or family.casefold() not in found[0].casefold().split(','): raise RuntimeError(f'Please install {family}; fontconfig found {found!r}.')
    return found[1]
def picture_card():
    # Single self-authored raster diagram: no external photos or font licensing payload.
    mult=2; im=Image.new('RGB',(W*mult,H*mult),'#'+BLUE);d=ImageDraw.Draw(im)
    def xy(pair):return tuple(round(x*mult) for x in pair)
    def line(p,col,w):d.line([xy(pt) for pt in p],fill='#'+col,width=round(w*mult),joint='curve')
    def circle(x,y,r,col):d.ellipse(xy((x-r,y-r))+xy((x+r,y+r)),fill='#'+col)
    face,latin=fontfile(CN),fontfile(TEXT)
    def put(i,s,pt,fg=CREAM,f=face):
        fo=ImageFont.truetype(f,pt*mult);d.text(xy(i),s,font=fo,fill='#'+fg,anchor='lt')
    put((39,34),'校园夜行试验',15,'D1E3D3');put((39,80),'林荫线夜间路线',33)
    put((40,147),'从图书馆到北区宿舍，三站到家。',18,'D1E3D3')
    for i in range(6):line([(30,223+31*i),(829,223+31*i)],'365D62',1)
    pts=[(70,362),(221,362),(314,269),(463,269),(522,328),(625,328),(720,232),(795,232)]
    line(pts,LIME,6)
    for i,(x,y) in enumerate((pts[0],pts[3],pts[-1])):
        circle(x,y,10,LIME);circle(x,y,4,BLUE)
        labels=['图书馆','活动中心','北区宿舍'];put((x-24 if i<2 else x-42,y+20),labels[i],15)
    line([(39,437),(825,437)],'729394',1)
    put((40,453),'林荫线 · 路线示意',11,'D1E3D3');put((762,453),'03 / 04',12,'D1E3D3',latin)
    b=io.BytesIO();im.save(b,'PNG',compress_level=9);b.seek(0);return b
def third(p):
    s=p.slides.add_slide(p.slide_layouts[6]);s.shapes.add_picture(picture_card(),Pt(0),Pt(0),Pt(W),Pt(H)).name='Flat diagram; image-only control'
def fourth(p):
    s=p.slides.add_slide(p.slide_layouts[6]);intro(s,4,'当天的值班信息')
    txt(s,'Summary','末班车出发前，按值班表联系站务员。',40,146,750,43,20,c=MUTE)
    rect(s,41,222,787,1,LINE)
    txt(s,'Contact role','图书馆西门',40,248,367,49,27,bold=True)
    txt(s,'Duty','21:25 到岗',41,315,345,36,19,c=MUTE)
    txt(s,'Contact role 2','活动中心',457,248,340,49,27,bold=True)
    txt(s,'Duty 2','21:35 到岗',458,315,345,36,19,c=MUTE)
    txt(s,'Tiny label','B7',799,36,25,13,8.5,NARROW,c=MUTE)
    # The top-right department code occupies its own reserved white space.
    el=next(x for x in s.shapes if x.name=='Section number');el.left=Pt(538);el.width=Pt(223)
def build(out):
    p=Presentation();p.slide_width=Pt(W);p.slide_height=Pt(H)
    for fx in [first,second,third,fourth]:fx(p)
    p.core_properties.title='校园夜行试验：缺字体复现样例';p.core_properties.author='PPT 字体预检 · 示例'
    p.core_properties.subject='Editable font-environment regression fixture; no affiliations or real transport schedules.'
    p.core_properties.created=p.core_properties.modified=datetime(2024,1,1)
    b=io.BytesIO();p.save(b);b.seek(0)
    out.parent.mkdir(parents=True,exist_ok=True)
    with zipfile.ZipFile(b) as src, zipfile.ZipFile(out,'w',compression=zipfile.ZIP_DEFLATED) as dst:
        for old in sorted(src.namelist()):
            zi=zipfile.ZipInfo(old,(2024,1,1,0,0,0));zi.compress_type=zipfile.ZIP_DEFLATED;zi.external_attr=0o644<<16;dst.writestr(zi,src.read(old))
    print(out)
if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--out',type=Path,default=HERE/'font-switch.pptx');build(ap.parse_args().out)
