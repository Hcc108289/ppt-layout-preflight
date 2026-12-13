'use strict';
const {spawn}=require('node:child_process'),fs=require('node:fs/promises'),path=require('node:path'),assert=require('node:assert/strict'),{chromium}=require('playwright');
(async()=>{
 const [ppt='fixtures/font-switch.pptx',base='example/baseline.pdf',target='example/shifted.pdf',shots]=process.argv.slice(2);
 const srv=spawn(process.env.PREFLIGHT_PYTHON||'python',['launcher.py','--no-open'],{cwd:__dirname,stdio:['ignore','pipe','pipe']});let err='',browser;
 srv.stderr.on('data',d=>err+=String(d));
 try{
 const url=await new Promise((ok,no)=>{const t=setTimeout(()=>no(Error('start timed out '+err)),6000);
 srv.once('exit',x=>{clearTimeout(t);no(Error('server exited '+x+' '+err))});srv.stdout.once('data',v=>{clearTimeout(t);ok(String(v).trim())});});
 browser=await chromium.launch({headless:true,...(process.env.PREFLIGHT_CHROMIUM?{executablePath:process.env.PREFLIGHT_CHROMIUM}:{})});
 const ctx=await browser.newContext({acceptDownloads:true,viewport:{width:900,height:810},deviceScaleFactor:1.5});
 const p=await ctx.newPage(),errs=[],net=[];p.on('pageerror',e=>errs.push(e.message));p.on('request',r=>{if(/^https?:/.test(r.url())&&!r.url().startsWith(url))net.push(r.url());});
 if(shots)await fs.mkdir(shots,{recursive:true});
 await p.goto(url);await p.getByRole('heading',{name:'PPT 换电脑预检'}).waitFor();
 if(shots)await p.screenshot({fullPage:true,path:path.join(shots,'PPT新版·拖拽首页.png')});
 const send=async(name,mime,bytes)=>p.locator('#drop').evaluate((el,{name,mime,bytes})=>{
  const dt=new DataTransfer();dt.items.add(new File([new Uint8Array(bytes)],name,{type:mime}));el.dispatchEvent(new DragEvent('drop',{bubbles:true,cancelable:true,dataTransfer:dt}));
 },{name,mime,bytes:[...bytes]});
 await send('错格式.pdf','application/pdf',Buffer.from('%PDF-'));await p.getByText('请放入一份 .pptx 文件。',{exact:true}).waitFor();
 await send('校园夜行试验.pptx','application/vnd.openxmlformats-officedocument.presentationml.presentation',await fs.readFile(ppt));
 await p.waitForURL('**/result/**',{timeout:150000});await p.getByText('第 1 页：文字换行，疑似叠字',{exact:true}).first().waitFor();
 const whole=await p.locator('body').innerText();assert(whole.includes('第 1 页：文字换行')&&!whole.includes('Mobility after'));
 if(shots){await p.evaluate(()=>window.scrollTo(0,0));await p.screenshot({path:path.join(shots,'PPT新版·自动检查结果.png')});}
 await p.locator('#page-1 .details > summary').click();assert((await p.locator('#page-1').innerText()).includes('Mobility after'));
 const [dl]=await Promise.all([p.waitForEvent('download'),p.getByRole('link',{name:'下载离线报告'}).click()]);
 assert.equal(dl.suggestedFilename(),'ppt-font-preflight.html');assert((await fs.stat(await dl.path())).size>1000);
 await p.getByRole('link',{name:'检查另一份'}).click();
 await p.locator('#more summary').click();await p.locator('#base').setInputFiles(base);await p.locator('#target').setInputFiles(target);
 await p.locator('#pairgo').click();await p.waitForURL('**/result/**',{timeout:150000});
 const c=await ctx.request.post(new URL('ppt',url).href,{data:'unexpected'});assert.equal(c.status(),403);
 const m=await browser.newPage({viewport:{width:390,height:844},isMobile:true,hasTouch:true});
 await m.goto(url);assert(await m.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
 assert.deepEqual(errs,[]);assert.deepEqual(net,[]);
 console.log('PASS offline: actual drop to automatic report, wrong extension feedback, ranked result and download, PDF compatibility mode, mobile layout, no external requests.');
 }finally{if(browser)await browser.close();srv.kill()}
})().catch(e=>{console.error(e);process.exitCode=1});

