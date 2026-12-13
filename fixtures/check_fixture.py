#!/usr/bin/env python3
"""Exercise both CLIs and verify their result against an independent PDF/raster oracle."""
from __future__ import annotations
import argparse, hashlib, json, shutil, subprocess, sys, tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from PIL import Image, ImageChops
HERE=Path(__file__).resolve().parent
ROOT=HERE.parent
SOURCE=HERE/'font-switch.pptx'
WORDS=('mobility','after','midnight')
def run(cmd):
    r=subprocess.run([str(t) for t in cmd],capture_output=True,timeout=275)
    if r.returncode:
        raise RuntimeError((r.stderr+r.stdout).decode('utf-8','replace')[-900:] or f'{cmd[0]} exited {r.returncode}')
    return r.stdout
def sha(path):return hashlib.sha256(path.read_bytes()).hexdigest()
def words(pdf):
    tree=ET.fromstring(run(['pdftotext','-enc','UTF-8','-bbox',pdf,'-']))
    result=[]
    for page in tree.findall('.//{*}page'):
        ls=[]
        for w in page.findall('.//{*}word'):
            s=''.join(w.itertext()).strip()
            x0,y0,x1,y1=(float(w.attrib[v]) for v in ('xMin','yMin','xMax','yMax'))
            ls.append((s,x0,y0,x1,y1))
        result.append(ls)
    return result
def title_lines(page):
    # The source defines a unique set of words and bounding box, making these title breaks
    # measurable without using the preflight tool's general reading-order heuristic.
    ws=[w for w in page if w[0].casefold() in WORDS and 25<w[1]<475 and 130<w[2]<290]
    if sorted(w[0].casefold() for w in ws)!=sorted(WORDS):
        raise ValueError(f'Title not wholly extractable in expected region: {ws}')
    result=[]
    for w in sorted(ws,key=lambda v:(v[2],v[1])):
        gs=next((g for g in result if abs(g[0][2]-w[2])<=3.2),None)
        if gs is None: result.append([w])
        else:gs.append(w)
    return [{'text':' '.join(x[0] for x in sorted(g,key=lambda z:z[1])),'y_pt':round(g[0][2],2)} for g in result]
def raster(pdf,page,where):
    prefix=where/'frame'
    run(['pdftoppm','-r','72','-f',str(page),'-l',str(page),'-singlefile','-png',pdf,prefix])
    with Image.open(prefix.with_suffix('.png')) as im: return im.convert('RGB')
def diff_pct(a,b):
    if a.size!=b.size: return 100.
    rs,gs,bs=ImageChops.difference(a,b).split()
    hist=ImageChops.lighter(ImageChops.lighter(rs,gs),bs).histogram()
    return round(100*sum(hist[19:])/sum(hist),6)
def fontname(name):return ''.join(c for c in name.casefold() if c.isalnum())
def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('output',type=Path,help='Use a new results directory; --reuse-pdfs accepts prior real renders.')
    p.add_argument('--reuse-pdfs',action='store_true',help='Use base.pdf, target.pdf and render.json already in OUTPUT; hashes must match.')
    args=p.parse_args();out=args.output.resolve();input_hash=sha(SOURCE)
    for name in ['pdftotext','pdftoppm']:
        if not shutil.which(name):p.exit(2,'缺少 '+name+'（Poppler）。\n')
    if not args.reuse_pdfs:
        if out.exists() and any(out.iterdir()):p.exit(2,'请指定新的空目录，既有输出不会被覆盖。\n')
        run([sys.executable,ROOT/'render_profiles.py',SOURCE,out,'--hide-font','Barlow Condensed','--font-dir',HERE/'fonts'])
    base,target=(out/(f+'.pdf') for f in ('base','target'))
    manifest=json.loads((out/'render.json').read_text(encoding='utf-8'))
    if manifest['source_sha256']!=input_hash or any(manifest[k]['sha256']!=sha(d) for k,d in [('base',base),('target',target)]):
        p.exit(2,'PPTX/PDF 哈希与环境记录不符，不能核验。\n')
    # The same report and JSON filenames are intentionally regenerated in reuse mode only.
    run([sys.executable,ROOT/'compare_render.py',base,target,out/'report.html','--render-meta',out/'render.json','--json',out/'comparison.json'])
    report=json.loads((out/'comparison.json').read_text(encoding='utf-8')); rows=report['pages']
    bp,tp=words(base),words(target)
    if len(bp)!=4 or len(tp)!=4 or len(rows)!=4:p.exit(1,'样例必须包含四页。\n')
    bl,tl=title_lines(bp[0]),title_lines(tp[0])
    with tempfile.TemporaryDirectory() as temp:
        pct=[diff_pct(raster(base,i,Path(temp)),raster(target,i,Path(temp))) for i in range(1,5)]
        q=Path(temp)
        run([sys.executable,ROOT/'compare_render.py',base,base,q/'unchanged.html','--json',q/'same.json'])
        identity=[r['level'] for r in json.loads((q/'same.json').read_text('utf-8'))['pages']]
    inbase=any('barlowcondensed' in fontname(s) for s in manifest['base']['pdf_fonts'])
    intarget=any('barlowcondensed' in fontname(s) for s in manifest['target']['pdf_fonts'])
    checks={
        'same_pptx_bytes_after_both_runs':input_hash==sha(SOURCE),
        'same_four_pages_each':len(bp)==len(tp)==len(rows)==4,
        'baseline_pdf_observed_barlow_condensed_and_target_pdf_did_not':inbase and not intarget,
        'title_was_one_line_then_gained_a_line':len(bl)==1 and len(tl)>=2,
        'raster_corroborates_visible_cover_change':pct[0]>0.3,
        'normal_schedule_page_stable':pct[1]<0.01 and rows[1]['level']==0,
        'image_only_page_unchanged_and_not_called_text_match':not bp[2] and not tp[2] and pct[2]<0.01 and rows[2]['level']==0 and rows[2]['metrics']['textStatus']=='absent_both',
        'tiny_label_changes_but_not_a_layout_alarm':0<pct[3]<0.1 and rows[3]['level']<=1,
        'risk_page_ranked_first_with_line_break':report['rankedPages'][0]==1 and rows[0]['level']>=2 and any(f['kind']=='line_break' for f in rows[0]['findings']),
        'same_pdf_never_flagged_as_changed':identity==[0,0,0,0],
        'report_is_self_contained_html':(out/'report.html').stat().st_size>10000 and 'data:image/' in (out/'report.html').read_text('utf-8'),
    }
    evidence={'passed':all(checks.values()),'test_case':'font-switch-v1','scope':'Two actual static LibreOffice PDF exports from the same PPTX bytes, one controlled missing-font simulation (not a real Windows/PowerPoint or WPS machine).','source_sha256':input_hash,'renderer':manifest.get('engine_version'),'hidden_font':'Barlow Condensed','font_diff_in_actual_pdfs':manifest['font_diff'],'title_base':bl,'title_target':tl,'raster_changed_percent_at_72dpi_max_rgb_delta_gt_18':pct,'report_page_levels':[r['level'] for r in rows],'self_comparison_levels':identity,'checks':checks,'not_tested':['Microsoft PowerPoint','WPS Office','target machine or projector','animations and presenter view']}
    (out/'acceptance.json').write_text(json.dumps(evidence,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(json.dumps(evidence,ensure_ascii=False,indent=2))
    return 0 if evidence['passed'] else 1
if __name__=='__main__':
    try:sys.exit(main())
    except (RuntimeError,ValueError,KeyError,OSError) as exc:sys.exit('验收未通过：'+str(exc))
