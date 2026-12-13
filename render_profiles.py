#!/usr/bin/env python3
"""Render exactly one PPTX twice in isolated Linux font profiles, without changing the source."""
from __future__ import annotations
import argparse
import collections
import ctypes
import errno
import hashlib
import json
import os
import posixpath
import re
import shutil
import signal
import socket
import subprocess
import sys
import tempfile
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

MIB = 1024 * 1024
MAX_FILE, MAX_INFLATED, MAX_XML, MAX_SLIDES = 100*MIB, 250*MIB, 12*MIB, 200
FONTS_CONF = Path("/etc/fonts/fonts.conf")
DML = "http://schemas.openxmlformats.org/drawingml/2006/main"
PRINTER_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.printersettings"
EXPORT = 'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
DRAWING_FONTS = {f"{{{DML}}}{name}" for name in ("latin","ea","cs","font")}
DENY_REL = {"oleobject","activexcontrol","control","package","externallink","attachedtemplate","vbaproject","webextension"}
OUTNAMES = ("base.pdf", "target.pdf", "render.json")

class Problem(Exception):
    """An actionable failure, not a valid comparison."""

def sha(p):
    h = hashlib.sha256()
    with open(p,"rb") as f:
        for b in iter(lambda:f.read(1024*1024),b""): h.update(b)
    return h.hexdigest()

def profile_source(p):
    """Strict subset: do not hand active content, remote relationships or attachments to Impress."""
    if p.suffix.lower() != ".pptx" or not p.is_file():
        raise Problem("只接受本地、未加密的 .pptx 文件。")
    if p.stat().st_size > MAX_FILE:
        raise Problem("PPTX 超过 100 MiB，请拆分。")
    direct = collections.Counter()
    styles = collections.Counter()
    with zipfile.ZipFile(p) as z:
        entries = z.infolist()
        names = {i.filename for i in entries if not i.is_dir()}
        if len(entries)>5000 or sum(i.file_size for i in entries)>MAX_INFLATED:
            raise Problem("压缩包超过安全上限（5000 项／250 MiB 解压大小）。")
        if not {"[Content_Types].xml","_rels/.rels","ppt/presentation.xml"} <= names:
            raise Problem("不是有效的 PowerPoint 演示文稿。")
        keys=set(); printer_parts=set(); printer_refs=set(); bin_default=""; overrides={}; slides=0
        for it in entries:
            name=it.filename; key=name.casefold(); parts=key.rstrip("/").split("/")
            if (key in keys or it.flag_bits & 1 or any(x in {"",".",".."} for x in parts)
                    or "\\" in name or ":" in name or "\x00" in name):
                raise Problem("拒绝加密、重复或路径异常的演示文稿。")
            keys.add(key)
            if key.endswith(".bin"): printer_parts.add(key)
            if (set(parts) & {"embeddings","activex","_xmlsignatures","webextensions","externallinks"}
                    or (key.endswith(".bin") and not re.fullmatch(r"ppt/printersettings/printersettings\d+\.bin",key))
                    or key.endswith((".exe",".dll",".jar",".odc",".xsl",".svgz"))):
                raise Problem("此版不渲染宏、嵌入文档／OLE、活动控件或其他主动内容。可在演示软件导出 PDF 后进行对比。")
        for it in entries:
            name=it.filename; key=name.casefold()
            if not key.endswith((".xml",".rels",".svg")): continue
            if it.file_size > MAX_XML: raise Problem("单个 XML 超过 12 MiB，请拆分演示文稿。")
            raw=z.read(it)
            normalized=raw.replace(b"\x00",b"").lower()
            if b"<!doctype" in normalized or b"<!entity" in normalized or b"<?xml-stylesheet" in normalized:
                raise Problem("拒绝包含 DTD／实体声明的演示文稿。")
            root=ET.fromstring(raw)
            if key=="ppt/presentation.xml":
                ns="{http://schemas.openxmlformats.org/presentationml/2006/main}"
                slides=len(root.findall(f"{ns}sldIdLst/{ns}sldId"))
            if key.endswith(".svg"):
                if b"@import" in normalized or b"\\" in normalized:
                    raise Problem("SVG 依赖外部样式或转义样式；此渲染器只支持自包含图像。")
                for value in re.findall(br"url\(\s*([^)]*?)\s*\)",normalized):
                    if not value.strip(b" \"'").startswith(b"#"):
                        raise Problem("SVG 包含外部图像／样式引用，已停止。")
            for node in root.iter():
                tag=node.tag.rsplit("}",1)[-1].casefold()
                if tag in {"oleobj","oleobject","webextension","embeddedfont","script","foreignobject"}:
                    raise Problem("不支持活动对象、脚本或内嵌字体；请用原程序导出 PDF。")
                if tag in {"override","default"}:
                    ct=node.get("ContentType","").casefold()
                    if key=="[content_types].xml":
                        if tag=="default" and node.get("Extension","").casefold()=="bin": bin_default=ct
                        if tag=="override": overrides[node.get("PartName","").lstrip("/").casefold()]=ct
                    if any(x in ct for x in ("macroenabled","activex","vbaproject","oleobject","webextension")):
                        raise Problem("拒绝包含宏或活动内容的演示文稿。")
                if tag=="relationship":
                    ref=node.get("Target",""); url=urllib.parse.urlsplit(urllib.parse.unquote(ref))
                    if (node.get("TargetMode","internal").casefold()!="internal" or url.scheme or url.netloc
                            or "\\" in ref or node.get("Type","").rsplit("/",1)[-1].casefold() in DENY_REL):
                        raise Problem("此文件含外部链接、嵌入对象或主动内容；安全模式不会打开它，请先移除或直接比较两份 PDF。")
                    if url.path:
                        parent=posixpath.dirname(posixpath.dirname(name))
                        path=posixpath.normpath(posixpath.join("/",parent,url.path)).lstrip("/")
                        if path.casefold() in printer_parts:
                            if node.get("Type","").rsplit("/",1)[-1]!="printerSettings": raise Problem("打印机资源关联类型不正确。")
                            printer_refs.add(path.casefold())
                        if path not in names:
                            raise Problem("文件有未打包的关联资源；为避免访问外部位置，已停止。")
                if tag.startswith("hlink") and node.get("action"):
                    a=node.get("action","").casefold()
                    if not (a.startswith("ppaction://hlinkshowjump") or a=="ppaction://hlinksldjump"
                            or a.startswith("ppaction://customshow") or a=="ppaction://noaction"):
                        raise Problem("此版不运行活动超链接。")
                if key.endswith(".svg"):
                    for attr,val in node.attrib.items():
                        loc=attr.rsplit("}",1)[-1].casefold()
                        if (loc.startswith("on") or loc=="base" or (loc=="href" and not val.startswith("#") and not re.match(r"data:image/(?:png|jpeg|gif|webp);base64,",val,re.I))):
                            raise Problem("SVG 图像含脚本或外部资源，已停止。")
                if node.tag in DRAWING_FONTS:
                    family=node.get("typeface","").strip()
                    if family and not family.startswith("+"):
                        (direct if re.fullmatch(r"ppt/slides/slide\d+\.xml",key) else styles)[family]+=1
        if printer_refs!=printer_parts or any(overrides.get(n,bin_default)!=PRINTER_TYPE for n in printer_parts):
            raise Problem("拒绝未标为标准打印设置、或没有合法引用的二进制文件。")
        if not (1<=slides<=MAX_SLIDES): raise Problem("需要 1 至 200 页的 PPTX。")
    return slides,list(dict.fromkeys([x for x,_ in direct.most_common()]+[x for x,_ in styles.most_common()]))

def _os_guard():
    """Inherited process-level limits. Only Unix-domain IPC is needed by headless Impress."""
    import resource
    for which, cap in ((resource.RLIMIT_CORE,0),(resource.RLIMIT_FSIZE,192*MIB),(resource.RLIMIT_NOFILE,1024)):
        _,hard=resource.getrlimit(which)
        actual=cap if hard == resource.RLIM_INFINITY else min(cap,hard)
        resource.setrlimit(which,(actual,actual))
    libc=ctypes.CDLL(None,use_errno=True)
    if libc.prctl(38,1,0,0,0) != 0: raise OSError("no_new_privs")
    sec=ctypes.CDLL("libseccomp.so.2",use_errno=True)
    class Cmp(ctypes.Structure):
        _fields_=[("arg",ctypes.c_uint),("op",ctypes.c_int),("a",ctypes.c_uint64),("b",ctypes.c_uint64)]
    sec.seccomp_init.argtypes=[ctypes.c_uint32]; sec.seccomp_init.restype=ctypes.c_void_p
    sec.seccomp_release.argtypes=[ctypes.c_void_p]
    sec.seccomp_syscall_resolve_name.argtypes=[ctypes.c_char_p]
    sec.seccomp_rule_add_array.argtypes=[ctypes.c_void_p,ctypes.c_uint32,ctypes.c_int,ctypes.c_uint,ctypes.POINTER(Cmp)]
    sec.seccomp_load.argtypes=[ctypes.c_void_p]
    ctx=sec.seccomp_init(0x7fff0000) # SCMP_ACT_ALLOW
    if not ctx: raise OSError("init seccomp")
    try:
        # SCMP_CMP_NE(1); no inherited network descriptors (Popen close_fds=True).
        cmp=Cmp(0,1,socket.AF_UNIX,0)
        for call,n,ptr in [(b"socket",1,ctypes.byref(cmp)),(b"socketpair",1,ctypes.byref(cmp)),
                            (b"io_uring_setup",0,None),(b"socketcall",0,None)]:
            nr=sec.seccomp_syscall_resolve_name(call)
            if nr>=0 and sec.seccomp_rule_add_array(ctx,0x00050000|errno.EPERM,nr,n,ptr)!=0: raise OSError("seccomp rule")
        if sec.seccomp_load(ctx)!=0: raise OSError("load seccomp")
    finally: sec.seccomp_release(ctx)

def run(args,env,tm=30,guard=False):
    p=subprocess.Popen([str(a) for a in args],stdin=subprocess.DEVNULL,stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,env=env,cwd=env["HOME"],start_new_session=True,close_fds=True,
        preexec_fn=_os_guard if guard else None)
    try: out,err=p.communicate(timeout=tm)
    except (subprocess.TimeoutExpired,KeyboardInterrupt) as e:
        try: os.killpg(p.pid,signal.SIGKILL)
        except ProcessLookupError: pass
        p.communicate()
        if isinstance(e,KeyboardInterrupt): raise
        raise Problem(f"{Path(args[0]).name} 超时（{tm} 秒），未发布不完整报告。")
    if p.returncode:
        msg=(err or out).decode(errors="replace").strip()[-400:]
        raise Problem(f"{Path(args[0]).name} 未完成（退出值 {p.returncode}）。{msg}")
    return out.decode(errors="replace")

def build_profile(tmp,name,hide,dirs):
    folder=tmp/name
    for d in ("home","cache","tmp","out","run","data","config"):
        (folder/d).mkdir(exist_ok=True,parents=True,mode=0o700)
    cfg=ET.Element("fontconfig")
    ET.SubElement(cfg,"cachedir").text=str(folder/"cache")
    ET.SubElement(cfg,"include",{"ignore_missing":"no"}).text=str(FONTS_CONF)
    for d in dirs: ET.SubElement(cfg,"dir").text=str(d)
    if hide:
        reject=ET.SubElement(ET.SubElement(cfg,"selectfont"),"rejectfont")
        for family in hide:
            pat=ET.SubElement(reject,"pattern")
            ET.SubElement(ET.SubElement(pat,"patelt",{"name":"family"}),"string").text=family
    conf=folder/"fonts.conf"; ET.ElementTree(cfg).write(conf,encoding="utf-8",xml_declaration=True)
    env={"HOME":str(folder/"home"),"PATH":os.environ.get("PATH","/usr/bin:/bin"),
         "LC_ALL":"C.UTF-8","LANG":"C.UTF-8","TZ":"UTC","SAL_USE_VCLPLUGIN":"svp",
         "TMPDIR":str(folder/"tmp"),"XDG_CACHE_HOME":str(folder/"cache"),"XDG_CONFIG_HOME":str(folder/"config"),
         "XDG_DATA_HOME":str(folder/"data"),"XDG_RUNTIME_DIR":str(folder/"run"),"FONTCONFIG_FILE":str(conf)}
    ux=folder/"lo"/"user"; ux.mkdir(parents=True)
    # Level 3 = Very High; private profile has no trusted document locations.
    (ux/"registrymodifications.xcu").write_text(
       '<oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
       '<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item></oor:items>',encoding="utf-8")
    return folder,env

def inventory(tools,env):
    lst=run([tools["fc-list"],"--format=%{family}\\n"],env)
    return {f.strip().casefold():f.strip() for line in lst.splitlines() for f in line.split(",") if f.strip()}

def font_prediction(tools,env,families):
    out={}
    for f in families:
        # Use literal family in fc-pattern syntax rather than treating the user's name as a pattern.
        val=re.sub(r"([\\,:=\-])",r"\\\1",f)
        ans=run([tools["fc-match"],"--format=%{family}|%{style}","--",val],env)
        family,_,style=ans.partition("|"); out[f]={"family":family,"style":style}
    return out

def pdf_evidence(pdf,tools,env):
    if not pdf.is_file() or pdf.stat().st_size<50 or pdf.stat().st_size>192*MIB:
        raise Problem("LibreOffice 没有导出预期大小的 PDF。")
    info=run([tools["pdfinfo"],pdf],env,guard=True)
    m=re.search(r"^Pages:\s+(\d+)",info,re.M)
    if not m or not 1<=int(m.group(1))<=MAX_SLIDES: raise Problem("PDF 页数校验失败。")
    font_data=run([tools["pdffonts"],pdf],env,guard=True)
    fonts=set(); embedded=set()
    for line in font_data.splitlines()[2:]:
        cols=line.rsplit(None,5)
        if len(cols)!=6 or cols[1] not in {"yes","no"}: continue
        font=re.sub(r"^[A-Z]{6}\+","",cols[0].split()[0])
        fonts.add(font)
        if cols[1]=="yes": embedded.add(font)
    return {"pages":int(m.group(1)),"pdf_fonts":sorted(fonts),"embedded_fonts":sorted(embedded),"sha256":sha(pdf)}

def render(src,out,requested,dirs,timeout=90):
    if sys.platform!="linux" or not FONTS_CONF.is_file():
        raise Problem("两套真实字体环境当前需要 Linux；Windows／macOS 可手动导出两份 PDF 再对比。")
    for d in dirs:
        if not d.is_dir(): raise Problem(f"额外字体目录不存在：{d}")
    cmd={k:shutil.which(k) for k in ("fc-list","fc-match","pdffonts","pdfinfo")}
    cmd["soffice"]=shutil.which("libreoffice") or shutil.which("soffice")
    missing=[k for k,v in cmd.items() if not v]
    if missing: raise Problem("缺少本地程序："+", ".join(missing)+"。参见 renderer/README.md。")
    try: ctypes.CDLL("libseccomp.so.2")
    except OSError: raise Problem("需要 libseccomp2 来限制网络访问；未启动渲染器。")
    if not src.is_file() or src.suffix.casefold()!=".pptx" or src.stat().st_size>MAX_FILE:
        raise Problem("需要不超过 100 MiB 的本地 .pptx。")
    if any((out/n).exists() for n in OUTNAMES): raise Problem("输出目录已有同名结果。请使用新的目录，旧报告不会被覆盖。")
    with tempfile.TemporaryDirectory(prefix="ppt-font-render-") as td:
        tmp=Path(td).resolve(); copy=tmp/"slide.pptx"; shutil.copyfile(src,copy)
        expected,declared=profile_source(copy); input_hash=sha(copy)
        base,be=build_profile(tmp,"base",[],dirs); allfonts=inventory(cmd,be)
        hidden=[]
        for raw in requested:
            f=raw.strip()
            if f.casefold() not in allfonts: raise Problem(f"基准环境本来就没有字体「{f}」；请指定已安装的字体，或用 --font-dir 加入合法本地字体。")
            if allfonts[f.casefold()] not in hidden: hidden.append(allfonts[f.casefold()])
        if not hidden:
            hidden=[allfonts[f.casefold()] for f in declared if f.casefold() in allfonts][:1]
            if not hidden: raise Problem("没有找到文稿声明且基准环境可用的字体。请用 --hide-font 指定已安装的字体，或用 --font-dir 加入字体。")
        if len(hidden)>24: raise Problem("一次最多模拟 24 个字体族。")
        target,te=build_profile(tmp,"target",hidden,dirs)
        visible=inventory(cmd,te)
        if any(f.casefold() in visible for f in hidden): raise Problem("目标 Fontconfig 没有成功移除指定字体；不会输出误导性报告。")
        version=run([cmd["soffice"],f"-env:UserInstallation={(base/'lo').as_uri()}","--version"],be,guard=True).strip()
        profiles={}
        for name,folder,env in (("base",base,be),("target",target,te)):
            pdf=folder/"out"/"slide.pdf"
            run([cmd["soffice"],f"-env:UserInstallation={(folder/'lo').as_uri()}","--headless","--nologo",
                 "--nodefault","--norestore","--convert-to",EXPORT,"--outdir",folder/"out",copy],env,timeout,guard=True)
            ev=pdf_evidence(pdf,cmd,env)
            ev.update({"pdf":name+".pdf","fontconfig_match":font_prediction(cmd,env,hidden)})
            profiles[name]=ev
        if profiles["base"]["pages"]!=profiles["target"]["pages"]:
            raise Problem("两次导出的页数不一致，不能可靠地将页码对应。")
        sizes={k:profiles[k]["pages"] for k in profiles}
        if expected!=sizes["base"]:
            raise Problem("导出页数与源演示文稿的幻灯片顺序表不一致（可能是转换器不支持导出隐藏页），未发布可能错位的报告。")
        diff={}
        for k,field in (("","pdf_fonts"),("embedded_","embedded_fonts")):
            a,b=(set(profiles[p][field]) for p in ("base","target"))
            diff[k+"removed"]=sorted(a-b); diff[k+"added"]=sorted(b-a)
        evidence=bool(diff["added"] or diff["removed"]); notes=[]
        if not evidence: notes.append("两份 PDF 的实际字体名称清单相同；未观察到字体清单变化。这既不证明版式完全相同，也不证明存在风险，请查看视觉或换行证据。")
        notes.append("只比较同一 LibreOffice 渲染器在两套字体目录下的静态导出；不是 PowerPoint/WPS 或目标电脑的实测。动画、播放、视频与演讲者视图不在测试范围。")
        data={"schema_version":1,"method":"same-input-isolated-fontconfig","engine":"LibreOffice Impress",
              "engine_version":version,"native_powerpoint":False,"source_sha256":input_hash,"source_slide_count":expected,
              "pages":sizes["base"],"hidden_fonts":hidden,"declared_fonts":declared,"font_selection":"explicit" if requested else "first-installed-declaration",
              "baseline":"本机对渲染器可见的系统字体及显式指定的字体目录；不代表演示稿作者电脑。",
              "target_description":"同样的可见字体目录，仅在此进程配置中屏蔽所选字体族。",
              "base":profiles["base"],"target":profiles["target"],"font_diff":diff,"pdf_font_inventory_changed":evidence,
              "network":"Linux seccomp blocks creation of non-Unix sockets in renderer processes","warnings":notes}
        manifest=tmp/"render.json"; manifest.write_text(json.dumps(data,indent=2,ensure_ascii=False)+"\n",encoding="utf-8")
        out.mkdir(exist_ok=True,parents=True)
        created=[]
        try:
            for dest,original in [(out/"base.pdf",base/"out/slide.pdf"),(out/"target.pdf",target/"out/slide.pdf"),(out/"render.json",manifest)]:
                # Exclusive creation protects existing reports on concurrent runs, including across filesystems.
                with open(dest,"xb") as w:
                    created.append(dest)
                    with open(original,"rb") as r: shutil.copyfileobj(r,w)
        except BaseException:
            for dest in created: dest.unlink(missing_ok=True)
            raise
    return data

def main(argv=None):
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input",type=Path); parser.add_argument("output_directory",type=Path)
    parser.add_argument("--hide-font",action="append",default=[],metavar="FAMILY",help="字体族，可重复。默认选择文稿声明的首个已安装字体。")
    parser.add_argument("--font-dir",type=Path,action="append",default=[],metavar="DIR",help="两种配置均可用的额外本地字体目录，不会安装字体。")
    parser.add_argument("--timeout",type=int,default=90,help="每次转换最长秒数（10–300）。")
    args=parser.parse_args(argv)
    if not 10<=args.timeout<=300: parser.error("--timeout 需要介于 10–300 秒")
    try:
        d=render(args.input.resolve(),args.output_directory.resolve(),args.hide_font,[p.resolve() for p in args.font_dir],args.timeout)
    except (Problem,OSError,RuntimeError,ValueError,subprocess.SubprocessError,zipfile.BadZipFile,ET.ParseError) as e:
        print("渲染未完成："+str(e),file=sys.stderr); return 2
    print(f"成功：同一 PPTX，两种字体环境，{d['pages']} 页。"+str(args.output_directory/"render.json"))
    return 0

if __name__=="__main__": sys.exit(main())
