#!/usr/bin/env python3
"""Select one installed font actually referenced by slide text, for a quick stress-test."""
from collections import Counter
import re
import subprocess
import xml.etree.ElementTree as ET
from zipfile import ZipFile,BadZipFile

A="{http://schemas.openxmlformats.org/drawingml/2006/main}"
slide=re.compile(r"^ppt/slides/slide\d+\.xml$",re.I)
theme=re.compile(r"^ppt/theme/theme\d+\.xml$",re.I)
def choose_font(ppt):
    p=subprocess.run(["fc-list","-f","%{family}\n"],capture_output=True,check=True,timeout=12)
    u=p.stdout.decode("utf-8","replace")
    installed={f.strip().casefold():f.strip() for line in u.splitlines() for f in line.split(",") if f.strip()}
    score=Counter(); theme_score=Counter()
    try:
        with ZipFile(ppt) as z:
            targets=[i for i in z.infolist() if slide.fullmatch(i.filename) or theme.fullmatch(i.filename)]
            if len(targets)>320 or sum(i.file_size for i in targets)>20_000_000:raise ValueError("幻灯片内容太多，无法自动选字体。请拆分 PPT，或在两台电脑导出 PDF 后按相同页码范围分批比较，每次最多 100 页。")
            for i in targets:
                raw=z.read(i)
                if b"<!DOCTYPE" in raw or b"\0" in raw: continue
                el=ET.fromstring(raw)
                if slide.fullmatch(i.filename):
                    for it in el.iter(A+"r"):
                        content=it.findtext(A+"t") or ""
                        props=it.find(A+"rPr")
                        if props is None or not content.strip():continue
                        for tag in ("latin","ea","cs"):
                            f=props.find(A+tag)
                            family=(f.get("typeface","").strip() if f is not None else "").casefold()
                            if family in installed:score[family]+=max(1,min(100,len(content.strip())))
                    for t in el.iter():
                        if t.tag in (A+"latin",A+"ea",A+"cs"):
                            family=t.get("typeface","").strip().casefold()
                            if family in installed:score[family]+=1
                else:
                    for t in el.iter():
                        if t.tag in (A+"latin",A+"ea"):
                            family=t.get("typeface","").strip().casefold()
                            if family in installed:theme_score[family]+=1
    except (BadZipFile,ET.ParseError) as e:
        raise ValueError("无法读取该 PPT 的文字字体；请确认文件没有损坏。") from e
    if score:
        # A quick stress-test, not a target-device font inventory. Prefer authored
        # non-default fonts over common system/template fonts when there is a choice.
        common=("noto ","liberation ","dejavu ","arial","calibri","aptos","simsun","microsoft yahei","times new roman","system")
        order=sorted(score,key=lambda f:(any(f.startswith(x) for x in common),-score[f],f))
        return installed[order[0]]
    if theme_score:return installed[theme_score.most_common(1)[0][0]]
    raise ValueError("没找到本机能用于对照的原字体。请在首页展开「对比两台电脑导出的 PDF」；如需手选本机已安装的字体，见 README 的 Linux 命令行 --hide-font。")

