#!/usr/bin/env python3
"""Compare two slide-PDF exports locally. Requires Poppler CLI and Pillow.

python compare_render.py BASE.pdf TARGET.pdf REPORT.html [--render-meta render.json]
Optional: --json FILE, --thumb-size 800, --max-pages 400. Nothing is uploaded.
Page correspondence is by page index, not a guess based on content.
"""
from __future__ import annotations

import argparse
import base64
import difflib
import html
import io
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from dataclasses import dataclass
from itertools import accumulate
from bisect import bisect_right
from pathlib import Path

try:
    from PIL import Image, ImageChops, ImageFilter, ImageOps
except ImportError:
    raise SystemExit("缺少 Pillow，请先安装：python -m pip install Pillow")

PRIORITY = ("未见明显差异", "建议复核", "版式差异", "页面结构差异")
ESC = lambda s: html.escape(str(s), quote=True)
INVISIBLE = dict.fromkeys(map(ord, "\u00ad\u061c\u200b\u200c\u200d\u200e\u200f\u202a\u202b\u202c\u202d\u202e\u2066\u2067\u2068\u2069\ufeff"), None)


def norm(s):
    return "".join(unicodedata.normalize("NFKC", s).translate(INVISIBLE).split())


def cut(s, n=44):
    return s if len(s) <= n else s[:n-1] + "…"


def say(kind, message, level, notes):
    notes.append({"kind":kind, "level":level, "text":message})


def runpop(tool, args, timeout=90):
    path = shutil.which(tool)
    if not path:
        raise ValueError(f"找不到 {tool}；请安装 Poppler 并将其 bin 目录加入 PATH。")
    try:
        proc = subprocess.run([path, *map(str, args)], stdin=subprocess.DEVNULL,
                              stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout, check=False)
    except subprocess.TimeoutExpired:
        raise ValueError(f"{tool} 超时；请检查 PDF 或拆分后重试。") from None
    if proc.returncode != 0:
        msg = proc.stderr.decode("utf-8","replace").strip().replace("\n", " ")
        raise ValueError(f"{tool} 处理失败（{proc.returncode}）：{cut(msg,300)}")
    return proc.stdout


@dataclass
class Line:
    text: str
    key: str
    box: tuple


@dataclass
class Page:
    width: float
    height: float
    lines: list


def read_pages(path, limit):
    # Do not decompress or execute embedded PDF contents. Poppler extracts the
    # user-provided PDF in a separate process; render by page, at bounded resolution.
    data = runpop("pdftotext", ["-enc","UTF-8","-cropbox","-bbox-layout","-l",limit+1,path,"-"])
    # Poppler can occasionally emit disallowed C0 characters from broken ToUnicode maps.
    data = data.translate(None, bytes(i for i in range(32) if i not in (9,10,13)))
    tree = ET.fromstring(data)
    result = []
    for p in tree.findall(".//{*}page"):
        w, h = float(p.get("width","0")), float(p.get("height","0"))
        if not all(map(math.isfinite,(w,h))) or min(w,h)<=0:
            raise ValueError("PDF 页面尺寸无效。")
        lines = []
        for ln in p.findall(".//{*}line"):
            words = [x for x in ln.findall("./{*}word") if x.text is not None]
            text = " ".join(x.text or "" for x in words).strip()
            key = norm(text)
            if not key: continue
            try:
                rect = tuple(float(ln.attrib[k]) for k in ("xMin","yMin","xMax","yMax"))
            except (ValueError, KeyError):
                continue
            if not all(map(math.isfinite,rect)): continue
            lines.append(Line(text,key,rect))
        result.append(Page(w,h,lines))
    if len(result) > limit:
        raise ValueError(f"页数超过本次上限 {limit}；可拆分 PDF，或明确提高 --max-pages。没有生成部分报告。")
    if not result:
        raise ValueError("未读出 PDF 页，可能是加密文件或格式损坏。")
    return result


def render_page(path, idx, prefix, size):
    runpop("pdftoppm", ["-f",idx+1,"-l",idx+1,"-singlefile","-cropbox","-scale-to",size,"-png",path,prefix])
    with Image.open(str(prefix)+".png") as im:
        return im.convert("RGB")


def uri(img, heat=False):
    buf = io.BytesIO()
    # Preserving pure line art is important for detecting glyph problems; use PNG
    # unless it is much larger than the JPEG alternative (e.g. a photo-heavy deck).
    img.save(buf,format="PNG")
    png = buf.getvalue()
    if heat or len(png)<50000:
        fmt,raw = "png",png
    else:
        buf=io.BytesIO(); img.save(buf,format="JPEG",quality=89,subsampling=0,optimize=True)
        jpg=buf.getvalue()
        fmt,raw = ("jpeg",jpg) if len(jpg)<len(png)*0.72 else ("png",png)
    return f"data:image/{fmt};base64,{base64.b64encode(raw).decode('ascii')}"


def diff_image(a,b):
    """Compare at a common pixel scale. Tolerate hairline rasterizer noise;
    treat the result as supporting visual evidence, never proof of reflow."""
    if a.size != b.size:
        # Equal-aspect 1px rounding is OK; different aspects must not be stretched.
        delta=abs((a.width/a.height)/(b.width/b.height)-1)
        if delta < .005:
            b=b.resize(a.size,Image.Resampling.LANCZOS)
        else:
            w,h=max(a.width,b.width),max(a.height,b.height)
            def padded(i):
                out=Image.new("RGB",(w,h),"white"); out.paste(i,(0,0)); return out
            a,b=padded(a),padded(b)
    # Use max RGB-channel difference: similar-luminance colour swaps still register.
    def blur(i): return i.filter(ImageFilter.GaussianBlur(1.0))
    bands=ImageChops.difference(blur(a),blur(b)).split()
    d=ImageChops.lighter(ImageChops.lighter(bands[0],bands[1]),bands[2])
    mask=d.point(lambda v: 255 if v>=23 else 0)
    hist=mask.histogram()
    changed=hist[255]/(a.width*a.height)
    # Pale context with bright magenta overlay. Heat is not a location of certain error.
    back=Image.blend(ImageOps.grayscale(a).convert("RGB"),Image.new("RGB",a.size,"white"),.70)
    emphasize=mask.filter(ImageFilter.MaxFilter(3)).point(lambda v: 200 if v else 0)
    shown=Image.composite(Image.new("RGB",a.size,"#d22161"),back,emphasize)
    return changed, shown


def metrics(p):
    return {"sizePt":[round(p.width,2),round(p.height,2)],"textLines":len(p.lines),
            "normalizedChars":sum(len(i.key) for i in p.lines)}

def as_relative(l,p):
    x0,y0,x1,y1=l.box
    return x0/p.width,y0/p.height,x1/p.width,y1/p.height

def pair(a,b):
    # Only identical normalized line texts are candidates. For duplicates match the
    # nearest surviving placement, not a random identically named footnote/label.
    groups=defaultdict(list)
    for ib,l in enumerate(b.lines): groups[l.key].append(ib)
    taken=set()
    def candidates(ia,la):
        al=as_relative(la,a)
        def cost(ib):
            br=as_relative(b.lines[ib],b)
            return abs(al[0]-br[0])+abs(al[1]-br[1])+0.05*abs((ia+.5)/len(a.lines)-(ib+.5)/len(b.lines))
        options=[ib for ib in groups[la.key] if ib not in taken]
        if options:
            j=min(options,key=cost); taken.add(j); return j
    for ia,l in enumerate(a.lines):
        ib=candidates(ia,l)
        if ib is not None: yield ia,ib


def reconstruct(big,small,un_big,un_small):
    """One whole original line must equal all pieces, in order, in the
    same physical area. Ignore already matched labels between those pieces
    (PDF text layer reading order can interleave across overlapping boxes).
    Restrict tiny ambiguous tokens and search breadth on dense diagrams.
    """
    available=set(un_small);result=[]
    by_first=defaultdict(list)
    for idx in un_small: by_first[small.lines[idx].key[0]].append(idx)
    for bi in sorted(un_big,key=lambda j:-len(big.lines[j].key)):
        line=big.lines[bi];key=line.key
        if len(key)<5:continue
        br=as_relative(line,big)
        def feasible(si,prev):
            sr=as_relative(small.lines[si],small)
            height=max(.012,br[3]-br[1],sr[3]-sr[1])
            # Centered and left-aligned text can shift horizontally when wrapped.
            if min(sr[2],br[2])-max(sr[0],br[0])<=0 and abs(sr[0]-br[0])>.035:return False
            if prev is None:
                return abs(sr[1]-br[1])<min(.16,max(.055,height*1.9))
            pr=as_relative(small.lines[prev],small)
            return sr[1]>pr[1]+.002 and sr[1]-pr[3]<max(.055,height*.95)
        def search(pos,path):
            if pos==len(key):return path if len(path)>=2 else None
            if len(path)>=8:return None
            cand=[]
            for j in by_first.get(key[pos],()):
                if j not in available or j in path:continue
                part=small.lines[j].key
                if len(part)>=len(key) or not key.startswith(part,pos) or not feasible(j,path[-1] if path else None):continue
                rr=as_relative(small.lines[j],small)
                distance=abs(rr[1]-(as_relative(small.lines[path[-1]],small)[3] if path else br[1]))+abs(rr[0]-br[0])*.25
                cand.append((distance,j))
            for _,j in sorted(cand)[:3]:
                found=search(pos+len(small.lines[j].key),path+[j])
                if found:return found
            return None
        g=search(0,[])
        if g:
            available.difference_update(g);result.append((bi,g))
    return result


def text_compare(a,b,changed):
    notes=[]
    sa,sb=metrics(a),metrics(b)
    info={"base":sa,"target":sb,"matchedLines":0,"pixelChangedPercent":round(changed*100,3)}
    if abs(a.width-b.width)>1 or abs(a.height-b.height)>1:
        say("page_size",f"版面尺寸由 {a.width:.1f} × {a.height:.1f} pt 变为 {b.width:.1f} × {b.height:.1f} pt。",3,notes)
    aa,bb="".join(l.key for l in a.lines),"".join(l.key for l in b.lines)
    if not aa or not bb:
        info["textStatus"]="absent_both" if not aa and not bb else "absent_one"
        if not aa and not bb:
            say("no_text","两份都没有可提取的文字层（可能是图片、轮廓或空白页）；只比较画面，不能判断换行或缺字。",0,notes)
        else:
            side="基准 PDF" if not aa else "对照 PDF"
            say("no_text",f"{side}没有可提取的文字层。文字转曲、图片化或编码问题均可能造成此现象，不能据此断言漏字。",1,notes)
        if changed >= .0035:
            say("visual","画面有可见变化；没有足够的文字依据归因于跑版。",1,notes)
        return info,notes
    info["textStatus"]="available"
    # Compare boundaries in unchanged runs, rather than equating a different
    # extracted line count (or an added footer) with wrapping.
    ka=[len(x.key) for x in a.lines]; kb=[len(x.key) for x in b.lines]
    ca,cb=set(accumulate(ka[:-1])),set(accumulate(kb[:-1]))
    ma,mb=len(aa),len(bb)
    if aa==bb:
        blocks=[(0,0,ma)]; coverage=1
    elif max(ma,mb)<=9000 and min(ma,mb)>0:
        blocks=[(m.a,m.b,m.size) for m in difflib.SequenceMatcher(None,aa,bb,autojunk=max(ma,mb)>1800).get_matching_blocks() if m.size>=5]
        coverage=sum(x[2] for x in blocks)/max(ma,mb)
    else:
        blocks=[]; coverage=0
    added=[]; removed=[]
    for i,j,n in blocks:
        # In a partial match, require neighbours on each side to avoid a cut
        # exactly at a removed/added text fragment.
        margin=0 if aa==bb else 2
        x={k-i for k in ca if i+margin<k<i+n-margin}
        y={k-j for k in cb if j+margin<k<j+n-margin}
        added.extend(j+v for v in y-x); removed.extend(i+v for v in x-y)
    matches=list(pair(a,b))
    unmatched_a=set(range(len(ka)))-{i for i,_ in matches}
    unmatched_b=set(range(len(kb)))-{j for _,j in matches}
    splits=reconstruct(a,b,unmatched_a,unmatched_b)
    merges=reconstruct(b,a,unmatched_b-{j for _,parts in splits for j in parts},unmatched_a-{i for i,_ in splits})
    ends_a=list(accumulate(ka)); ends_b=list(accumulate(kb))
    added=sorted(set(added)|{ends_b[j] for _,parts in splits for j in parts[:-1]})
    removed=sorted(set(removed)|{ends_a[i] for _,parts in merges for i in parts[:-1]})
    info.update({"matchedTextCoverage":round(coverage,4),"newBreaks":len(added),"removedBreaks":len(removed),
                 "reconstructedSplits":[{"original":cut(a.lines[i].text,100),"parts":[cut(b.lines[j].text,80) for j in parts]} for i,parts in splits[:8]]})
    one=[]; width=[]; minor_width=[]; edges=[]; outside=[]; origins=defaultdict(set)
    # Map matched excerpts back to their original lines, including rewrapped
    # continuations. This is necessary to tell new intersections from intentional
    # pre-existing layered labels or separate PDF text runs belonging to one line.
    ends_a=list(accumulate(ka)); ends_b=list(accumulate(kb))
    for i,j,n in blocks:
        if n<3: continue
        pos=j
        while pos<j+n:
            ai=bisect_right(ends_a,i+pos-j); bi=bisect_right(ends_b,pos)
            if ai>=len(ka) or bi>=len(kb):break
            stop=min(j+n,j+ends_a[ai]-i,ends_b[bi])
            if stop>pos: origins[bi].add(ai)
            pos=max(stop,pos+1)
    for si,parts in splits:
        for j in parts:origins[j]={si}
    for j,parts in merges:origins[j]=set(parts)
    for ai,bi in matches:
        info["matchedLines"]+=1
        la,lb=a.lines[ai],b.lines[bi]
        ar,br=as_relative(la,a),as_relative(lb,b)
        ax,ay,ax2,ay2=ar; bx,by,bx2,by2=br
        # Visual centerline is relatively stable across fonts despite ascender/descender changes.
        dx=(bx-ax)*b.width; dy=(by+by2-ay-ay2)/2*b.height
        wdelta=((bx2-bx)-(ax2-ax))*b.width
        if abs(dx)>max(5,.009*b.width) or abs(dy)>max(4,.013*b.height):
            one.append((max(abs(dx)/b.width,abs(dy)/b.height),la.text,dx,dy))
        if abs(wdelta)>max(6,.014*b.width,.085*((ax2-ax)*b.width)):
            width.append((abs(wdelta),la.text,wdelta))
        elif changed>0 and abs(wdelta)>max(1.7,.16*(ax2-ax)*b.width):
            minor_width.append((abs(wdelta),la.text,wdelta))
        # Newly entering the edge band is a warning, not a proof of clipping.
        ad=min(ax*b.width,ay*b.height,(1-ax2)*b.width,(1-ay2)*b.height)
        bd=min(bx*b.width,by*b.height,(1-bx2)*b.width,(1-by2)*b.height)
        if bd<-1 and ad>=-0.8: outside.append((bd,la.text))
        elif bd<=max(3,.012*min(b.width,b.height)) and ad-bd>max(3,.006*min(b.width,b.height)):
            edges.append((bd,la.text))
        origins[bi].add(ai)
    def overlaps(r,s):
        dx=min(r[2],s[2])-max(r[0],s[0]); dy=min(r[3],s[3])-max(r[1],s[1])
        return dx>max(3,.18*min(r[2]-r[0],s[2]-s[0])) and dy>max(2,.31*min(r[3]-r[1],s[3]-s[1]))
    collides=[]
    ordered=sorted(origins,key=lambda i:b.lines[i].box[1])
    active=[]
    for ti in ordered:
        r=b.lines[ti].box
        active=[u for u in active if b.lines[u].box[3]>r[1]+2]
        for tj in active:
            old_i,old_j=origins[ti],origins[tj]
            if old_i&old_j or not overlaps(r,b.lines[tj].box): continue
            if not any(overlaps(a.lines[i].box,a.lines[j].box) for i in old_i for j in old_j):
                collides.append((b.lines[tj].text,b.lines[ti].text))
        active.append(ti)
    info["newOverlapPairs"]=len(collides)
    if collides:
        x,y=collides[0]
        say("overlap",f"{len(collides)} 对文字行的提取框现在相交，例如「{cut(x,22)}」和「{cut(y,22)}」。这是文字遮挡线索，需用画面确认。",2 if changed>=.00065 else 1,notes)
    if added or removed:
        # Text-layer grouping alone can change even for indistinguishable visuals.
        priority=2 if changed>=.00065 else 1
        desc=[]
        if splits:
            i,parts=splits[0]
            before=cut(a.lines[i].text,45);after=" ｜ ".join(cut(b.lines[j].text,30) for j in parts[:4])
            desc.append(f"「{before}」由一行变成 {len(parts)} 行：「{after}」")
        elif added:
            p=min(added); desc.append(f"新分行 {len(added)} 处，例如「{bb[max(0,p-10):p]}｜{bb[p:p+10]}」")
        if removed: desc.append(f"原分行合并 {len(removed)} 处")
        say("line_break",f"相同文字片段的分行位置不同（提取行数 {len(ka)} → {len(kb)}）：{'；'.join(desc)}。",priority,notes)
    elif len(ka)!=len(kb):
        say("line_count",f"可提取行数 {len(ka)} → {len(kb)}；未能从相同片段确认是改行还是提取差异。",1,notes)
    if one:
        m=max(one)
        say("position",f"{len(one)} 个对应文字行的位置变化明显。例如「{cut(m[1],28)}」左边界 {m[2]:+.1f} pt，纵向中心 {m[3]:+.1f} pt。",2 if changed>=.00065 else 1,notes)
    if width:
        m=max(width)
        say("width",f"{len(width)} 个对应文字行宽度变化明显。例如「{cut(m[1],28)}」宽度 {m[2]:+.1f} pt。字宽变化本身不等于溢出。",1,notes)
    if minor_width and not width:
        m=max(minor_width)
        say("minor_width",f"「{cut(m[1],28)}」这样的短文字行只有轻微宽度变化（{m[2]:+.1f} pt）；这条证据单独不算跑版。",0,notes)
    if outside:
        m=min(outside)
        say("outside",f"「{cut(m[1],28)}」的提取文字框超出页边约 {-m[0]:.1f} pt；核对画面是否裁切。",2,notes)
    if edges:
        m=min(edges)
        say("near_edge",f"{len(edges)} 个对应文字行新靠近页边，例如「{cut(m[1],28)}」距最近页边 {max(0,m[0]):.1f} pt；不代表已经被裁切。",1,notes)
    missing=Counter(aa)-Counter(bb); additional=Counter(bb)-Counter(aa)
    suspect=(bb.count("\ufffd")-aa.count("\ufffd"),bb.count("□")-aa.count("□"))
    if max(suspect)>0:
        say("suspect_glyph","对照 PDF 的文本层新增替换字符或空心方框；可能是原文符号、字体字形或 PDF 编码，需对照实图。",1,notes)
    if missing:
        n=sum(missing.values()); examples=", ".join(f"U+{ord(c):04X}" if not c.isprintable() else c for c,_ in missing.most_common(8))
        say("text_symbols",f"基准 PDF 提取到的 {n} 个字符实例在另一份文本计数中未匹配（例：{examples}）。这不是肉眼可见的缺字结论。",1,notes)
    elif additional:
        say("extra_text",f"对照 PDF 的文本层多出 {sum(additional.values())} 个字符实例；请检查是否来自字体的 Unicode 映射或两份内容本就不同。",1,notes)
    if changed>=.0035:
        say("visual","画面存在差异。字形、色彩、插图和背景都可能产生热区，不能仅按热区判为跑版。",1 if not any(x["level"] for x in notes) else 0,notes)
    info.update({"movedLines":len(one),"widthChangedLines":len(width),"minorWidthChangedLines":len(minor_width),"nearEdgeLines":len(edges),"outsideLines":len(outside),
                 "unmatchedBaseCharCount":sum(missing.values()),"unmatchedTargetCharCount":sum(additional.values())})
    return info,notes


CSS = """
:root{color-scheme:light;--ground:#f1f4f0;--paper:#fff;--ink:#182c24;--sub:#51645d;--line:#d6e1da;--accent:#156653;--warn:#a45d17;--risk:#9b3741;font-family:system-ui,-apple-system,"Segoe UI","Microsoft YaHei","Noto Sans CJK SC",sans-serif}
*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:var(--ground);color:var(--ink);line-height:1.55}
main{max-width:1200px;margin:auto;padding:clamp(18px,4vw,46px) clamp(12px,3vw,38px) 60px}header{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:12px 18px;margin-bottom:18px}h1,h2,h3,p{margin:0}
h1{font-size:clamp(27px,4vw,42px);line-height:1.15;letter-spacing:-.045em;margin:5px 0 8px}h2{font-size:20px;letter-spacing:-.03em}h3{font-size:clamp(18px,2.6vw,23px)}
.eyebrow,.tiny{font-size:12px;color:var(--sub)}.eyebrow{font-weight:650;letter-spacing:.07em}.tiny,.mono{font-variant-numeric:tabular-nums}
.lede,.mini,.meta p{color:var(--sub)}.lede{font-size:15px}.pill{align-self:start;border:1px solid #bcd4c6;color:var(--accent);background:#e9f4ed;padding:4px 10px;border-radius:99px;font-weight:650;font-size:12px}
.summary{display:flex;flex-wrap:wrap;gap:0;border:1px solid var(--line);background:var(--paper);border-radius:13px;margin:12px 0;overflow:hidden}
.stat{flex:1;min-width:95px;padding:12px 16px}.stat+.stat{border-left:1px solid var(--line)}.stat b{font-size:24px;font-weight:700;line-height:1;display:block;margin-bottom:5px}
.meta{color:var(--sub);margin:15px 0;font-size:13px}.meta summary{cursor:pointer;color:var(--accent);width:fit-content;font-weight:650}.meta p{margin:6px 0}.meta b{color:var(--ink)}
.mode{margin:8px 0;padding-left:10px;border-left:3px solid #98b5a5;font-size:14px}.toolbar{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;margin:22px 0 12px}
button,select{font:inherit;color:inherit}button,select{border:1px solid var(--line);border-radius:7px;background:var(--paper);padding:6px 10px;cursor:pointer}
button:focus-visible,select:focus-visible,a:focus-visible,summary:focus-visible{outline:3px solid #2386a0;outline-offset:2px}.tools{display:flex;gap:6px;flex-wrap:wrap}.tools label{font-size:12px;color:var(--sub)}select{font-size:13px}
#pages{display:flex;flex-direction:column;gap:12px}.slide{background:var(--paper);border:1px solid var(--line);border-radius:12px;padding:15px clamp(12px,2vw,22px) 13px;scroll-margin-top:12px}
.slide-heading{display:flex;align-items:center;justify-content:space-between;gap:9px;flex-wrap:wrap}.eyenum{font-size:12px;letter-spacing:.08em;color:var(--sub);font-weight:600;margin:1px 0 3px}
.level{border-radius:20px;padding:3px 10px;font-size:12px;font-weight:650;color:#255744;background:#e5f1e8}.level.l1{background:#fff1d8;color:#84510a}.level.l2,.level.l3{color:#832d38;background:#f9e3e5}
.figures{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;margin-top:12px}figure{min-width:0;margin:0;display:flex;flex-direction:column;gap:5px}.pic,.empty{background:#eef1ee;min-height:65px;border:1px solid var(--line);border-radius:5px;width:100%;overflow:hidden}
.pic{display:block;padding:0;cursor:zoom-in;line-height:0}.pic img{width:100%;height:auto;display:block}.empty{display:grid;place-items:center;color:var(--sub);font-size:14px}
figcaption{font-size:12px;font-weight:600;color:var(--sub)}.row{display:flex;align-items:center;justify-content:space-between;gap:6px;flex-wrap:wrap;margin-top:8px}.metric{font-size:12px;color:var(--sub);font-variant-numeric:tabular-nums}.metrics{padding:7px 0 0}
.findings{padding-left:18px;margin:8px 0 0;font-size:14px}.findings li{margin-bottom:2px;overflow-wrap:anywhere}.heat{margin-top:9px;font-size:13px}.heat summary{width:fit-content;cursor:pointer;color:var(--accent);font-weight:650}.heat figure{max-width:620px;margin:8px 0}
#empty{border:1px dashed var(--line);padding:18px;background:#fff;border-radius:12px}dialog{border:0;padding:10px;border-radius:10px;background:var(--paper);max-width:96vw;max-height:95vh;text-align:right;color:var(--ink)}
dialog::backdrop{background:rgba(13,25,25,.72)}dialog img{display:block;max-width:90vw;max-height:80vh;margin:7px auto 0}.dialoghead{display:flex;align-items:center;justify-content:space-between;gap:12px;text-align:left;font-size:14px}

.clean-head{display:flex;flex-wrap:wrap;align-items:baseline;justify-content:space-between;gap:5px;margin-bottom:6px}
.clean-head h1{font-size:clamp(26px,5vw,40px);margin:0}
.clean-tools{margin:8px 0 10px;justify-content:flex-end;font-size:.88rem}.clean-tools select{min-height:35px;min-width:110px;line-height:1.45;padding:3px 8px}
.meta{margin:9px 0;font-size:.86rem}
.slide-heading{border:2px solid #d6e1da;border-radius:8px;padding:clamp(9px,2vw,16px);background:#f3f7f3}
.slide[data-level="2"] .slide-heading,.slide[data-level="3"] .slide-heading{border-color:#a1464d;background:#fbeded;color:#77212a}
.slide[data-level="1"] .slide-heading{border-color:#bb8a49;background:#fcf2e0;color:#694a21}
.slide-heading h3{font-size:clamp(22px,4.1vw,37px);line-height:1.23;font-weight:790}
.figures figcaption{font-size:clamp(13px,2vw,17px);color:#203c30;font-weight:720}
.details{margin-top:9px;color:var(--sub)}.details summary{color:var(--accent);cursor:pointer;font-size:.88rem;width:fit-content}
footer{margin-top:21px;color:var(--sub);font-size:12px} [hidden]{display:none!important}.first{color:var(--accent);text-decoration:underline;text-underline-offset:2px}
@media(max-width:620px){header:not(.clean-head){display:block}.pill{display:none}.stat{padding:9px;min-width:70px}.stat b{font-size:20px}.figures{gap:5px}.slide{padding:12px}.findings{font-size:13px}main{padding:16px 10px 32px}.toolbar{margin-top:18px}.tools{width:100%}}
@media print{body{background:white}main{max-width:none;padding:0}.tools,.pill,.heat,dialog{display:none!important}.slide{break-inside:avoid;margin-bottom:8px}.toolbar{margin-top:8px}.pic{border-color:#aaa}}
@media(prefers-reduced-motion:reduce){html{scroll-behavior:auto}}
"""

JS = """
(function(){
var host=document.getElementById('pages'),empty=document.getElementById('empty'),order=document.getElementById('sort'),filter=document.getElementById('filter'),dialog=document.getElementById('zoom'),preview=document.getElementById('big'),caption=document.getElementById('zoom-label');
function refresh(){var cards=Array.from(host.querySelectorAll('article'));cards.sort(function(a,b){return Number(a.dataset[order.value])-Number(b.dataset[order.value]);});var seen=0;cards.forEach(function(card){host.appendChild(card);var lvl=Number(card.dataset.level);card.hidden=filter.value==='check'&&lvl===0||filter.value==='layout'&&lvl<2;if(!card.hidden)seen++;});empty.hidden=seen!==0;}
order.addEventListener('change',refresh);filter.addEventListener('change',refresh);host.addEventListener('click',function(e){var button=e.target.closest('button.pic');if(!button)return;var image=button.querySelector('img');if(!image||typeof dialog.showModal!=='function')return;preview.src=image.src;caption.textContent=image.alt;dialog.showModal();});
refresh();document.getElementById('close').addEventListener('click',function(){dialog.close()});dialog.addEventListener('click',function(e){if(e.target===dialog)dialog.close()});dialog.addEventListener('close',function(){preview.removeAttribute('src')});
})();
"""


def tagged(meta,keys,default):
    for k in keys:
        v=meta.get(k)
        if isinstance(v,str) and v.strip(): return cut(v.strip(),250)
    return default


def provenance(meta):
    # Show only selected fields; render logs, local paths and system inventory
    # are not suitable for a report the user might forward.
    engine=tagged(meta,("engine","renderer","render_engine"),"")
    mode=tagged(meta,("source","mode","type"),"").lower()
    ispair=mode in ("user_pdf_pair","manual","pair","pdf_pair")
    sim=bool(meta) and not ispair and ("libreoffice" in engine.lower() or "simulate" in mode or "font" in mode or any(k in meta for k in ("profiles","hidden_fonts","hide_font","target_profile","font_substitutions","base","target","hidden_font")))
    left=tagged(meta,("baseline_label","base_label"),"原字体环境" if sim else "基准 PDF")
    right=tagged(meta,("target_label",),"缺字体模拟" if sim else "对照 PDF")
    explanation=("同一个 LibreOffice 渲染引擎在两套字体环境各导出一次。这是受控模拟，不是对真实 PowerPoint 或另一台电脑的复现。" if sim else
                 "直接比较提供的两份 PDF。工具未参与它们的原始导出，不把差异自动归因于某种字体、电脑或 PowerPoint。")
    if ispair:
        explanation="比较两份实际导出的 PDF；工具未参与两台电脑的原始导出，不会把差异自动归咎于字体。"
    extras=[]
    if engine and len(engine)<120:
        version=tagged(meta,("engine_version",),"")
        extras.append(("导出引擎",version or engine))
    font=tagged(meta,("hide_font","hidden_font","requested_font","suppress_family"),"")
    if font:extras.append(("模拟缺失字体",font))
    missing=meta.get("hidden_fonts")
    if isinstance(missing,list) and not font:
        vals=[str(x)[:90] for x in missing[:8] if isinstance(x,str)]
        if vals:extras.append(("模拟缺失字体","、".join(vals)))
    diff=meta.get("font_diff")
    if isinstance(diff,dict):
        for key,label in (("removed","仅在基准 PDF 里出现的字体"),("added","仅在对照 PDF 里出现的字体")):
            names=diff.get(key)
            if isinstance(names,list):
                public=[str(x)[:90] for x in names[:12] if isinstance(x,str)]
                if public:extras.append((label,"、".join(public)))
        if any(isinstance(diff.get(k),list) and diff[k] for k in ("added","removed")):
            extras.append(("字体证据","两份 PDF 的字体清单不同，不证明某一文字框具体用了哪种替代字体。"))
    return left,right,explanation,extras


def figure(label,src,pg,heat=False):
    lab=ESC(label)
    if not src:return f'<figure><figcaption>{lab}</figcaption><div class="empty">这一侧无对应页</div></figure>'
    alt=ESC(f"第 {pg} 页 · {label}")
    return f'<figure><figcaption>{lab}</figcaption><button class="pic" title="放大查看" aria-label="放大：{alt}"><img loading="lazy" decoding="async" alt="{alt}" src="{src}"></button></figure>'


def card(r,images,left,right,rank):
    pg=r["page"];lvl=r["level"]; d=r["metrics"];notes=r["findings"]
    title=next((f["text"] for f in notes if f["level"]>=2),None)
    if title:
        # The most actionable reason is called out, not repeated as a headline.
        present={f["kind"] for f in notes if f["level"]>=2}
        typ=next((kind for kind in ("count","page_size","line_break","outside","overlap","position") if kind in present),next(iter(present)))
        title={"page_size":"页面尺寸变了","line_break":"文字换行，疑似叠字" if "overlap" in present else "文字换行了","position":"文字位置变了","outside":"文字可能被裁掉","overlap":"文字可能叠在一起","count":"两份文档缺少对应页"}.get(typ,"版式有变化")
    elif lvl==1:title="这页值得对照一次"
    elif d.get("minorWidthChangedLines"):title="未见明显跑版"
    elif d.get("textStatus")=="absent_both":title="无可提取文字，画面未见明显差异"
    else:title="未检出明显的版式差异"
    flag=f'<span class="level l{lvl}">{PRIORITY[lvl]}</span>'
    numerical=[]
    if "base" in d and "target" in d: numerical.append(f'可提取文字行 {d["base"]["textLines"]} → {d["target"]["textLines"]}')
    if "pixelChangedPercent" in d: numerical.append(f'视觉差异面积 {d["pixelChangedPercent"]:.2f}%')
    if "matchedLines" in d and d.get("textStatus")=="available": numerical.append(f'同文匹配 {d["matchedLines"]} 行')
    desc=''.join(f'<li>{ESC(x["text"])}</li>' for x in sorted(notes,key=lambda n:-n["level"]) if x["kind"]!='visual' or x["level"]>0)
    if not desc: desc='<li>在本次文件和检测阈值下，未发现需要标记的变化。</li>'
    heat=""
    if images[2]:
        heat='<details class="heat"><summary>看差异热图</summary>'+figure("品红表示像素变化，灰色是定位用底图",images[2],pg,True)+'</details>'
    return (f'<article id="page-{pg}" class="slide" data-page="{pg}" data-rank="{rank}" data-level="{lvl}">'
            f'<div class="slide-heading"><h3>第 {pg} 页：{ESC(title)}</h3></div>'
            f'<div class="figures">{figure(left,images[0],pg)}{figure(right,images[1],pg)}</div>'
            f'<details class="details"><summary>查看检测依据</summary><ul class="findings">{desc}</ul><div class="metric">{"　·　".join(numerical)}</div>{heat}</details></article>')


def write_html(out,report,images,left,right,explanation,extras):
    rows=report["pages"]; totals=Counter(r["level"] for r in rows)
    ranking=report["rankedPages"]
    first=next((i for i in ranking if rows[i-1]["level"]>0),None)
    lead=(f'<a class="first" href="#page-{first}">先看第 {first} 页</a>；完整报告按影响程度排列。' if first else '本次未发现明显差异。请在演示前打开关键页复核。')
    countwarn=('<p><b>两份页数不同：</b>本报告按页码顺序对应，不推断插页、删页或重排发生的位置，页码错位会影响后续对照。</p>' if report["basePages"]!=report["targetPages"] else '')
    more=''.join(f'<p><b>{ESC(k)}：</b>{ESC(v)}</p>' for k,v in extras)
    data=json.dumps(report,ensure_ascii=False,separators=(",",":")).replace('<','\\u003c').replace('>','\\u003e').replace('&','\\u0026')
    def stat(n,label):return f'<div class="stat"><b>{n}</b><span class="tiny">{label}</span></div>'
    head=('<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
          '<meta name="referrer" content="no-referrer"><title>PPT 换电脑预检 · 逐页差异报告</title>'
          '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; style-src \'unsafe-inline\'; script-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">'
          '<style>'+CSS+'</style></head><body><main>'
          '<header class="clean-head"><h1>PPT 检查结果</h1><p class="lede">'+(f'发现 <strong>{totals[2]+totals[3]+totals[1]}</strong> 页需要看。' if first else '这次未发现明显跑版。')+'</p></header>'+countwarn+
          '<details class="meta"><summary>检查环境与限制</summary><p>'+ESC(explanation)+'</p>'+
          f'<p><b>文件：</b>{ESC(report["baseFile"])}（{report["basePages"]} 页） ↔ {ESC(report["targetFile"])}（{report["targetPages"]} 页）。</p>'+more+
          '<p>逐页匹配相同文字的分行、边界框、靠边位置，辅以经过滤噪的固定分辨率画面对照。热区只表示像素变化；即使字宽改变，也不等于溢出或裁切。裁切外的字、没有文本层的页和提取编码异常无法可靠判缺字。不检查动画、切换、音视频、计时或放映驱动。</p>'
          '<p>图片按钮可放大。报告内含幻灯片图像和摘录；文件未上传，请按原演示文稿的保密级别分享。</p></details>'
          '<div class="toolbar clean-tools"><select id="sort" aria-label="排序" hidden><option value="rank">优先异常</option><option value="page">原页码</option></select>'
          '<label>显示 <select id="filter"><option value="all">所有页面</option><option value="check"'+(' selected' if first else '')+'>需关注的页</option><option value="layout">仅明显跑版</option></select></label></div><section id="pages" aria-label="页对页报告">')
    tail=('</section><p id="empty" hidden>没有符合筛选条件的页。</p><footer>标记供复核，不是兼容性保证。前往现场前，最好用实际电脑与播放器检查最关键的页。</footer></main>'
          '<dialog id="zoom"><div class="dialoghead"><span id="zoom-label"></span><button id="close">关闭</button></div><img id="big" alt="放大图"></dialog>'
          f'<script type="application/json" id="report-data">{data}</script><script>{JS}</script></body></html>')
    # Atomic replace avoids a half-written report in case of interruption.
    out.parent.mkdir(parents=True,exist_ok=True)
    draft=None
    try:
        with tempfile.NamedTemporaryFile("w",encoding="utf-8",newline="\n",dir=out.parent,delete=False) as fp:
            draft=Path(fp.name)
            fp.write(head)
            for rank,pg in enumerate(ranking): fp.write(card(rows[pg-1],images[pg-1],left,right,rank))
            fp.write(tail)
        os.replace(draft,out)
    finally:
        if draft and draft.exists(): draft.unlink()


def difference(base,target,out,meta=None,jsonout=None,thumb_size=850,max_pages=400):
    base,target,out=map(lambda s:Path(s).resolve(),(base,target,out))
    for p in (base,target):
        if not p.is_file():raise ValueError(f"找不到输入 PDF：{p.name}")
    if jsonout:jsonout=Path(jsonout).resolve()
    occupied={base,target}
    if out in occupied or (jsonout is not None and (jsonout in occupied or jsonout==out)):
        raise ValueError("输出路径不能覆盖输入 PDF，HTML 与 JSON 不能使用同一路径。")
    if not 240<=thumb_size<=1600 or not 1<=max_pages<=2000:raise ValueError("--thumb-size 需在 240–1600，--max-pages 需在 1–2000。")
    ap,bp=read_pages(base,max_pages),read_pages(target,max_pages)
    if meta is None:meta={}
    if not isinstance(meta,dict):raise ValueError("render.json 顶层应为一个 JSON 对象。")
    left,right,explanation,extras=provenance(meta)
    rows=[];images=[]
    with tempfile.TemporaryDirectory(prefix="ppt-pdf-diff-") as tmp:
        folder=Path(tmp)
        for i in range(max(len(ap),len(bp))):
            a=ap[i] if i<len(ap) else None;b=bp[i] if i<len(bp) else None
            im0=render_page(base,i,folder/"a",thumb_size) if a else None
            im1=render_page(target,i,folder/"b",thumb_size) if b else None
            heat=None
            if a and b:
                changed,heat=diff_image(im0,im1)
                info,notes=text_compare(a,b,changed)
            else:
                info={"textStatus":"page_unmatched",**({"base":metrics(a)} if a else {}),**({"target":metrics(b)} if b else {})}
                source=left if a else right
                notes=[];say("count",f"只有「{source}」存在第 {i+1} 页序；请核实是末尾页、插页、删页，还是顺序改变。",3,notes)
            rows.append({"page":i+1,"level":max([0]+[n["level"] for n in notes]),"findings":notes,"metrics":info})
            images.append((uri(im0) if im0 else None,uri(im1) if im1 else None,uri(heat,True) if heat else None))
    weights={"count":10,"page_size":10,"outside":9,"overlap":8,"line_break":8,"position":6,"near_edge":5,"suspect_glyph":4,"text_symbols":3,"width":2,"visual":1}
    def key(row):
        w=max([0]+[weights.get(n["kind"],0) for n in row["findings"] if n["level"]>0])
        return (-row["level"],-w,-row["metrics"].get("pixelChangedPercent",0),row["page"])
    ranked=[r["page"] for r in sorted(rows,key=key)]
    report={"schemaVersion":1,"baseFile":base.name,"targetFile":target.name,"basePages":len(ap),"targetPages":len(bp),
            "thumbnailMaxPx":thumb_size,"provenance":explanation,"rankedPages":ranked,"pages":rows}
    write_html(out,report,images,left,right,explanation,extras)
    if jsonout is not None:
        jsonout.parent.mkdir(parents=True,exist_ok=True)
        jsonout.write_text(json.dumps(report,ensure_ascii=False,indent=2)+"\n",encoding="utf-8")
    return report


def main(argv=None):
    p=argparse.ArgumentParser(description="在本机逐页比较两份 PDF 的版式与影像；生成自包含 HTML。")
    p.add_argument("baseline",metavar="BASE.pdf");p.add_argument("target",metavar="TARGET.pdf");p.add_argument("out",metavar="OUT.html")
    p.add_argument("--render-meta",type=Path,help="可选，提供导出环境的 render.json")
    p.add_argument("--json",type=Path,help="可选，独立保存可机读的逐页差异摘要")
    p.add_argument("--thumb-size",type=int,default=850,help="页图最长边像素数（默认 850）")
    p.add_argument("--max-pages",type=int,default=400,help="每个 PDF 的最大页数，超限明确报错，不静默截断")
    v=p.parse_args(argv)
    try:
        if v.render_meta and (Path(v.out).resolve()==v.render_meta.resolve() or v.json and v.json.resolve()==v.render_meta.resolve()):
            raise ValueError("输出不能覆盖输入环境记录。")
        meta=json.loads(v.render_meta.read_text(encoding="utf-8")) if v.render_meta else None
        r=difference(v.baseline,v.target,v.out,meta,v.json,v.thumb_size,v.max_pages)
    except (OSError,ValueError,ET.ParseError) as e:
        p.exit(2,"无法生成报告："+str(e)+"\n")
    print(f"已生成 {len(r['pages'])} 页离线对照报告：{Path(v.out).name}")
    return 0


if __name__=="__main__":
    raise SystemExit(main())
