#!/usr/bin/env python3
"""Local-only frontend for PPT font preflight. Start with python launcher.py."""
import argparse
import importlib.util
import json
import os
from pathlib import Path
import platform
import secrets
import shutil
import subprocess
import sys
import tempfile
import threading
import uuid
import webbrowser
from urllib.parse import urlsplit
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

ROOT=Path(__file__).resolve().parent
MAX_BYTES=96*1024*1024
TOKEN=secrets.token_hex(20)
LOCK=threading.Lock()
REPORTS={}
def configure_windows():
    """Scope optional local Poppler to the launcher and its own child processes."""
    if sys.platform!="win32":return
    root=ROOT/".runtime"
    shared=ROOT.parent/"runtime"
    if not (root/"poppler").is_dir() and Path(sys.executable).resolve().parent==(shared/"python").resolve():root=shared
    if not (root/"poppler").is_dir():return
    bins=[p.parent for p in (root/"poppler").rglob("pdftotext.exe")
          if all((p.parent/(n+".exe")).is_file() for n in ("pdfinfo","pdftoppm"))]
    if len(bins)!=1:raise SystemExit("Local Poppler is incomplete or ambiguous: need pdftotext.exe, pdftoppm.exe and pdfinfo.exe in the same folder. See README.md.")
    os.environ["PATH"]=str(bins[0])+os.pathsep+os.environ.get("PATH","")
    os.environ["PYTHONUTF8"]="1"
def find_libreoffice():
    return shutil.which("soffice") or shutil.which("libreoffice")
def capabilities():
    missing=[x for x in ("pdftoppm","pdftotext","pdfinfo") if not shutil.which(x)]
    if importlib.util.find_spec("PIL") is None:missing.append("Pillow")
    system=platform.system()
    extras=[]
    if system=="Linux":
        import ctypes
        if not find_libreoffice():extras.append("LibreOffice")
        extras.extend(x for x in ("fc-list","fc-match","pdffonts") if not shutil.which(x))
        try:ctypes.CDLL("libseccomp.so.2")
        except OSError:extras.append("libseccomp2")
    else:extras.append("Linux")
    return {"modePpt":not missing and not extras,"pdfTools":not missing,"system":system,
            "pdfNotice":"缺少："+"、".join(missing)+"。请按 README 配置后重启。" if missing else "",
            "pptNotice":"单份 PPT 预演需要："+"、".join(extras)+"。仍可对比两份 PDF。" if extras else ""}
def run(*args,timeout=180):
    p=subprocess.run([sys.executable,*map(str,args)],cwd=ROOT,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,timeout=timeout)
    if p.returncode: raise ValueError(p.stdout.decode("utf-8","replace").strip()[-1400:] or f"步骤退出：{p.returncode}")
class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args): pass
    def okay_host(self):
        return self.headers.get("Host") == f"127.0.0.1:{self.server.server_port}"
    def send(self,data,content="application/json; charset=utf-8",status=200,extra=None):
        if isinstance(data,dict):data=json.dumps(data,ensure_ascii=False).encode()
        elif isinstance(data,str):data=data.encode()
        self.send_response(status);self.send_header("Content-Type",content);self.send_header("Content-Length",str(len(data)))
        self.send_header("Cache-Control","no-store");self.send_header("X-Content-Type-Options","nosniff");self.send_header("Referrer-Policy","no-referrer")
        self.send_header("Content-Security-Policy","default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'")
        for k,v in (extra or {}).items():self.send_header(k,v)
        self.end_headers()
        try:self.wfile.write(data)
        except (BrokenPipeError,ConnectionResetError):pass
    def do_GET(self):
        if not self.okay_host():return self.send({"error":"Not local"},status=403)
        path=urlsplit(self.path).path
        if path=="/":
            return self.send((ROOT/"local-ui.html").read_text(encoding="utf-8").replace("__SESSION_TOKEN__",TOKEN),
                             "text/html; charset=utf-8")
        if path=="/capabilities":return self.send(capabilities())
        if path in ("/example","/example-download"):
            p=ROOT/"example"/"sample-report.html"
            if not p.is_file(): return self.send({"error":"预装演示不存在"},status=404)
            return self.send(p.read_bytes(),"text/html; charset=utf-8",extra={"Content-Disposition":'attachment; filename="ppt-example.html"'} if path.endswith("download") else None)
        bits=path.split("/")
        if len(bits)==3 and bits[1] in ("report","download","result") and bits[2] in REPORTS:
            p=REPORTS[bits[2]]
            if bits[1]=="result" and p.is_file():
                key=bits[2]
                html=p.read_text(encoding="utf-8")
                nav='<nav aria-label="报告操作" style="padding:10px 18px;background:#e8f2eb;color:#174738;display:flex;gap:14px;align-items:center"><a style="color:#174738" href="/">← 检查另一份</a><a style="color:#174738" href="/download/'+key+'">下载离线报告</a></nav>'
                html=html.replace('<body>', '<body>'+nav,1)
                return self.send(html,"text/html; charset=utf-8")
            if p.is_file():return self.send(p.read_bytes(),"text/html; charset=utf-8",
                extra={"Content-Disposition":'attachment; filename="ppt-font-preflight.html"'} if bits[1]=="download" else None)
        return self.send({"error":"没有该结果。"},status=404)
    def do_POST(self):
        if not self.okay_host() or self.headers.get("X-Preflight-Token")!=TOKEN:return self.send({"error":"本地验证失败"},status=403)
        path=urlsplit(self.path).path
        if path not in ("/ppt","/pdf-pair"):return self.send({"error":"找不到操作"},status=404)
        caps=capabilities()
        if not caps["pdfTools"]:return self.send({"error":caps["pdfNotice"]},status=400)
        if path=="/ppt" and not caps["modePpt"]:return self.send({"error":caps["pptNotice"]},status=400)
        try:n=int(self.headers.get("Content-Length","0"))
        except ValueError:n=0
        if not 0<n<=MAX_BYTES:return self.send({"error":"文件为空或累计超过 96 MiB。"},status=400)
        if not LOCK.acquire(blocking=False):return self.send({"error":"正在分析上一份文件。"},status=429)
        folder=None
        try:
            if len(REPORTS)>=12:return self.send({"error":"本次启动已生成 12 份报告；下载需要的报告后重启工具。"},status=400)
            incoming=self.rfile.read(n)
            if len(incoming)!=n: raise ValueError("文件未读取完整。")
            key=uuid.uuid4().hex;folder=Path(self.server.work)/key;folder.mkdir()
            if path=="/ppt":
                if incoming[:4]!=b"PK\x03\x04":raise ValueError("请选择本地 .pptx 文件。")
                font=self.headers.get("X-Target-Font","")
                from urllib.parse import unquote
                font=unquote(font).strip()
                if len(font)>120 or any(ord(x)<32 for x in font):raise ValueError("请输入要模拟缺失的字体名称。")
                ppt=folder/"input.pptx";ppt.write_bytes(incoming)
                if not font:
                    from inspect_fonts import choose_font
                    font=choose_font(ppt)
                run(ROOT/"render_profiles.py",ppt,folder,"--hide-font",font)
                meta=folder/"render.json"
            else:
                if len(incoming)<12:raise ValueError("请选择两份 PDF。")
                split=int.from_bytes(incoming[:4],"big");base=incoming[4:4+split];target=incoming[4+split:]
                if not base.lstrip().startswith(b"%PDF-") or not target.lstrip().startswith(b"%PDF-"):raise ValueError("两份文件都需要是 PDF。")
                (folder/"base.pdf").write_bytes(base);(folder/"target.pdf").write_bytes(target)
                meta=folder/"render.json"
                meta.write_text(json.dumps({"source":"user_pdf_pair","baseline_label":"原机导出的 PDF","target_label":"目标机导出的 PDF","limitation":"工具没有参与两台电脑渲染；只比较用户选入的两个 PDF，不能自动把差异归因于字体。"},ensure_ascii=False),encoding="utf-8")
            report=folder/"report.html"
            run(ROOT/"compare_render.py",folder/"base.pdf",folder/"target.pdf",report,"--render-meta",meta,"--json",folder/"metrics.json","--max-pages","100")
            if not report.is_file() or not report.stat().st_size:raise ValueError("比较器未生成报告。")
            REPORTS[key]=report
            self.send({"path":"/report/"+key,"download":"/download/"+key})
        except (ValueError,OSError,subprocess.TimeoutExpired,subprocess.CalledProcessError) as e:
            if folder:shutil.rmtree(folder,ignore_errors=True)
            self.send({"error":str(e)},status=400)
        finally:LOCK.release()
def check(smoke=False):
    if sys.version_info<(3,10):raise SystemExit("Python 3.10+ required.")
    caps=capabilities()
    if not caps["pdfTools"]:raise SystemExit(caps["pdfNotice"])
    try:
        from PIL import Image, ImageChops, ImageFilter, ImageOps, __version__ as version
        if not (10,3)<=tuple(map(int,version.split(".")[:2]))<(14,0):
            raise ValueError("Need Pillow >=10.3,<14")
        for cmd in ("pdftotext","pdftoppm","pdfinfo"):
            subprocess.run([shutil.which(cmd),"-v"],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=8,check=True)
        print("PDF tools ready. Python "+platform.python_version()+" / Pillow "+version)
        if smoke:
            with tempfile.TemporaryDirectory(prefix="ppt-test-") as test:
                tmp=Path(test)
                for src,name in (("baseline.pdf","base.pdf"),("shifted.pdf","target.pdf")):
                    shutil.copyfile(ROOT/"example"/src,tmp/name)
                run(ROOT/"compare_render.py",tmp/"base.pdf",tmp/"target.pdf",tmp/"report.html","--json",tmp/"results.json")
                rows=json.loads((tmp/"results.json").read_text(encoding="utf-8"))["pages"]
                if len(rows)!=4 or rows[0]["level"]<2 or any(r["level"]>=2 for r in rows[1:]) or not (tmp/"report.html").stat().st_size:
                    raise ValueError("Sample mismatch. Verify the local PDF tools.")
                print("Self-test passed: one changed slide flagged out of four.")
    except (ImportError,ValueError,OSError,subprocess.SubprocessError) as e:
        raise SystemExit("Check failed: "+str(e))
def main():
    configure_windows()
    ap=argparse.ArgumentParser();ap.add_argument("--port",type=int,default=0);ap.add_argument("--no-open",action="store_true")
    ap.add_argument("--check",action="store_true",help="Check installed PDF tools without starting the browser")
    ap.add_argument("--self-test",action="store_true",help="Run the bundled four-page PDF comparison")
    args=ap.parse_args()
    if args.check or args.self_test:return check(args.self_test)
    with tempfile.TemporaryDirectory(prefix="ppt-font-preflight-") as work:
        with ThreadingHTTPServer(("127.0.0.1",args.port),Handler) as server:
            server.work=work
            url=f"http://127.0.0.1:{server.server_port}/"
            print(url,flush=True)
            if not args.no_open:webbrowser.open(url)
            try:server.serve_forever()
            except KeyboardInterrupt:pass
if __name__=="__main__":main()

