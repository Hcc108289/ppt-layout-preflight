#!/usr/bin/env python3
"""Crop the actual LibreOffice PDFs to an at-a-glance evidence graphic (no mock UI)."""
import argparse, subprocess, tempfile
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from build_fixture import CN, fontfile

def make(src,output):
    w,h=1392,622;im=Image.new('RGB',(w,h),'#F6F4ED');d=ImageDraw.Draw(im)
    fpath=fontfile(CN);gh=lambda s:ImageFont.truetype(fpath,s)
    def txt(x,y,t,size,color):
        d.text((x,y),t,font=gh(size),fill=color,anchor='lt')
    txt(55,40,'换一台电脑，英文标题可能会压住副标题',40,'#142D32')
    txt(56,106,'同一个 PPTX，在 LibreOffice 中实际渲染两次。仅第二次屏蔽 Barlow Condensed。',22,'#49616A')
    for i,(k,title,extra) in enumerate([('base','原字体可用','标题保持一行'),('target','目标环境缺字体','midnight 换行，与下方中文叠在一起')]):
        l=53+i*657;top=173
        d.rounded_rectangle((l,top,l+630,top+353),radius=12,fill='#FFFFFF',outline='#CAD3CE',width=2)
        d.text((l+24,top+22),title,font=gh(27),fill='#183F43',anchor='lt')
        d.line((l+24,top+72,l+605,top+72),fill='#DBDFDA',width=2)
        with tempfile.TemporaryDirectory() as td:
            pre=Path(td)/k
            subprocess.run(['pdftoppm','-r','144','-f','1','-l','1','-singlefile','-png',str(src/(k+'.pdf')),str(pre)],check=True)
            with Image.open(pre.with_suffix('.png')) as p:
                # Coordinates in points, doubled for this 144-dpi raster.
                part=p.crop(tuple(2*x for x in (29,140,476,283))).convert('RGB')
            part=part.resize((582,186),Image.Resampling.LANCZOS)
            im.paste(part,(l+24,top+91))
        txt(l+24,top+298,extra,21,'#306C67' if i==0 else '#944C36')
    txt(56,559,'证据范围：静态字体兼容性模拟，未在 PowerPoint 或 WPS 真机上验证。',20,'#4F6365')
    im.save(output,'PNG',optimize=True)
if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('render_dir',type=Path);p.add_argument('output',type=Path);a=p.parse_args();make(a.render_dir,a.output)
