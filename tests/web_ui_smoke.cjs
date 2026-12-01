const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const base = process.env.SLIDE_APP_URL || 'http://127.0.0.1:8765';
const path = require('node:path');
const os = require('node:os');
// テンプレート件数は catalog.json から導く(固定値を持たない)
const N = JSON.parse(require('node:fs').readFileSync(path.join(__dirname, '..', 'templates', 'catalog.json'), 'utf8')).length;
(async () => {
 const out = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-ui-check-'));
 console.log('Browser artifacts: ' + out);
 const browser = await chromium.launch({headless:true,env:process.env});
 const context = await browser.newContext({viewport:{width:1440,height:1080},reducedMotion:'reduce'});
 // 下書きはタブごとのキー(v2)。テストは保存日時が最新の下書きを読む
 await context.addInitScript(()=>{window.__latestDraft=()=>Object.keys(localStorage).filter(k=>k.startsWith('slide-studio-draft-v2:')||k==='slide-studio-draft-v1').map(k=>{try{return JSON.parse(localStorage.getItem(k))}catch(e){return null}}).filter(Boolean).sort((a,b)=>(b.savedAt||0)-(a.savedAt||0))[0]||null});
 const page = await context.newPage(); page.setDefaultTimeout(15000);
 const errors=[]; page.on('pageerror',e=>errors.push(e.message));
 const woff=[]; page.on('request',r=>{if(/\/static\/fonts\/.*\.woff2/.test(r.url())) woff.push(r.url())});
 const marks=[]; const mark=x=>{marks.push(x);console.log('PASS '+x)};
 const input=path=>page.locator('[data-path="'+path+'"]');
 const upload=content=>page.locator('#import-file').setInputFiles({name:'test.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(content))});
 const ready=()=>page.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
 try {
 await page.goto(base); await ready();
 await page.locator('.thumb img').evaluateAll(imgs=>Promise.all(imgs.map(i=>i.decode())));
 await page.screenshot({path:out+'/gallery.png',fullPage:true});
 assert.equal(await page.locator('.card').count(),N); mark(N+' template cards and actual cover images');
 const biz=(await (await fetch(base+'/api/templates')).json()).templates.filter(t=>t.category==='business').length;
 await page.getByRole('button',{name:`ビジネス（${biz}）`,exact:true}).click(); assert.equal(await page.locator('.card').count(),biz);
 await page.locator('#search').fill('does-not-exist'); assert.equal(await page.locator('.card').count(),0);
 assert(await page.locator('#gallery-empty').isVisible()); await page.locator('#clear-filter').click(); await ready(); mark('category, search, empty state, clear');
 await page.locator('.card').first().click(); await input('title_top').waitFor();
 assert.equal(await page.locator('.rail-btn').count(),10);
 await input('title_top').fill('営業資料'); assert((await page.locator('#canvas').textContent()).includes('営業資料'));
 await page.reload(); await ready(); await page.locator('[data-view="drafts"]').click();
 await page.getByRole('button',{name:'編集を続ける'}).click(); await input('title_top').waitFor();
 assert.equal(await input('title_top').inputValue(),'営業資料'); mark('live preview and immediate-reload draft recovery');
 await page.locator('[data-view="gallery"]').click(); assert(await page.locator('#cards').isVisible());
 await page.locator('.card').nth(1).click(); await page.waitForFunction(()=>document.querySelector('#editor-title').textContent.includes('ネイビー'));
 assert.equal(await input('title_top').inputValue(),'営業資料'); mark('sidebar navigation and changing template preserves content');
 for(let i=0;i<10;i++) {await page.locator('.rail-btn').nth(i).click(); assert((await page.locator('#fields input,#fields textarea').count())>0); assert((await page.locator('#canvas > *').count())>1);}
 await input('closing_quote').fill('次の一歩を、一緒に');
 const jsonDownload = page.waitForEvent('download'); await page.locator('#export-json').click(); const jsonD=await jsonDownload;
 await jsonD.saveAs(out+'/exported.json'); const content=JSON.parse(await fs.readFile(out+'/exported.json','utf8'));
 assert.equal(content.closing_quote,'次の一歩を、一緒に'); assert.equal(content.title_top,'営業資料'); mark('all 10 page editors and JSON export');
 const imported=structuredClone(content); imported.title_top='企画提案'; await upload(imported);
 await page.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('取り込みました'));
 await page.locator('.rail-btn').first().click(); assert.equal(await input('title_top').inputValue(),'企画提案');
 await upload({sections:[]}); await page.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('取り込めません'));
 assert.equal(await input('title_top').inputValue(),'企画提案'); mark('validated JSON import and rejection keeps existing content');
 await input('title_top').fill('長すぎるタイトル');
 assert.equal(await input('title_top').getAttribute('aria-invalid'),'true');
 await page.reload(); await ready(); await page.locator('[data-view="drafts"]').click(); await page.getByRole('button',{name:'編集を続ける'}).click(); await input('title_top').waitFor();
 assert.equal(await input('title_top').inputValue(),'長すぎるタイトル');
 await page.locator('.rail-btn').last().click(); await page.locator('#export-pptx').click();
 assert(await page.locator('#validation-summary').isVisible()); assert.equal(await page.evaluate(()=>document.activeElement.id),'validation-summary');
 await page.locator('#validation-summary button').first().click(); assert.equal(await page.evaluate(()=>document.activeElement.dataset.path),'title_top');
 await input('title_top').fill('企画提案'); mark('unfinished draft survives reload; export errors focus the correct field');
 await page.locator('#help-open').click(); assert(await page.locator('[role="dialog"]').isVisible()); await page.keyboard.press('Tab'); assert.equal(await page.evaluate(()=>document.activeElement.id),'help-close'); await page.keyboard.press('Escape'); assert.equal(await page.evaluate(()=>document.activeElement.id),'help-open'); mark('keyboard dialog open, focus containment, Escape and focus return');
 // 書体の選択がプレビューに反映される(同梱書体の woff2 は選ぶまで読み込まれない)
 assert.equal(woff.length,0,'woff2 must not load before a font is chosen');
 await page.locator('.rail-btn').first().click();
 const titleFont=()=>page.evaluate(()=>{const els=[...document.querySelectorAll('#canvas foreignObject span, #canvas foreignObject > div > div')].filter(e=>e.children.length===0||e.tagName==='SPAN');const t=els.find(e=>e.textContent.includes('企画提案'));return t?{f:getComputedStyle(t).fontFamily,w:getComputedStyle(t).fontWeight}:null});
 const before=await titleFont(); assert(before,'title element found');
 await page.locator('details.advanced > summary').click();
 const styleNames=await page.locator('#style-select option').allTextContents(); assert.equal(styleNames.length,17); assert(styleNames.some(n=>n.includes('同梱フォント・要インストール'))); assert(styleNames.some(n=>n.includes('Windows 標準')));
 await page.locator('#style-select').selectOption('上品');
 await page.waitForFunction(()=>[...document.querySelectorAll('#canvas foreignObject span, #canvas foreignObject div')].some(e=>e.textContent.includes('企画提案')&&getComputedStyle(e).fontFamily.includes('Shippori')));
 const after=await titleFont(); assert.notEqual(after.f,before.f); assert(after.f.includes('SG Shippori Mincho')); assert.equal(after.w,'700');
 await page.waitForFunction(()=>document.fonts.check('700 16px "SG Shippori Mincho"','あ')); assert(woff.some(u=>u.includes('ShipporiMincho-Bold')),'chosen font woff2 requested');
 assert(!woff.some(u=>u.includes('ZenMaru')),'other fonts stay unloaded');
 assert.equal(await page.locator('#style-note').isHidden(),false);
 await page.locator('#style-samples-wrap > summary').click();
 await page.waitForFunction(()=>document.querySelectorAll('.style-sample').length===17); assert.equal(await page.locator('.style-sample').count(),17); assert(await page.locator('.badge-bundled').count()>=6);
 const sampleFont=await page.locator('.style-sample[data-style="丸ゴシック"] .style-sample-name').evaluate(e=>getComputedStyle(e).fontFamily); assert(sampleFont.includes('Zen Maru Gothic'));
 await page.locator('.style-sample[data-style="ポップ"]').click();
 await page.waitForFunction(()=>[...document.querySelectorAll('#canvas foreignObject span, #canvas foreignObject div')].some(e=>e.textContent.includes('企画提案')&&getComputedStyle(e).fontFamily.includes('Rounded Mplus')));
 assert.equal(await page.locator('#style-select').inputValue(),'ポップ'); await page.screenshot({path:out+'/font-pop.png',fullPage:true});
 await page.locator('#style-select').selectOption(''); await page.waitForFunction(()=>![...document.querySelectorAll('#canvas foreignObject span, #canvas foreignObject div')].some(e=>getComputedStyle(e).fontFamily.includes('SG ')));
 mark('font style choice changes preview text font; woff2 loaded only on choice; samples and badges shown');
  // ウェイト: ナチュラル(游ゴシック Light)はプレビュー本文の font-weight が 300 で、Light のローカル名が先頭に入る
 await page.locator('#style-select').selectOption('ナチュラル');
 await page.waitForFunction(()=>[...document.querySelectorAll('#canvas foreignObject span, #canvas foreignObject div')].some(e=>getComputedStyle(e).fontWeight==='300'&&e.textContent.trim().length>0));
 const lightFam=await page.evaluate(()=>[...document.querySelectorAll('#canvas foreignObject span, #canvas foreignObject div')].find(e=>getComputedStyle(e).fontWeight==='300'&&e.children.length===0).parentElement.style.fontFamily||getComputedStyle(document.querySelector('#canvas foreignObject span')).fontFamily);
 assert(lightFam.includes('Yu Gothic Light'),lightFam);
 assert(!(await page.locator('#style-source-note').textContent()).includes('Office for Mac')); assert((await page.locator('#style-source-note').textContent()).includes('Microsoft 365'));
 await page.locator('#style-select').selectOption('');
 mark('natural style: preview body font-weight 300 with Yu Gothic Light alias; Mac note mentions Microsoft 365');
 // デザイン設定: 既定の書き出しに design キーが無い
 assert(await page.locator('#design-panel').isVisible()); assert.equal(await page.locator('#design-reset').isDisabled(),true); mark('design panel shown; reset disabled at defaults');
 const pptxDownload=page.waitForEvent('download'); await page.locator('#export-pptx').click(); const pptx=await pptxDownload; await pptx.saveAs(out+'/browser-generated.pptx'); assert.equal(pptx.suggestedFilename(),'slides_02_corporate_navy.pptx'); mark('actual PPTX browser download');
 await page.locator('.rail-btn').nth(5).click(); await page.screenshot({path:out+'/editor.png',fullPage:true});
 for(const width of [768,375]) {
  await page.setViewportSize({width,height:900});
  assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth), 'editor overflows '+width);
  await page.screenshot({path:out+'/editor-'+width+'.png',fullPage:true});
  await page.locator('[data-view="gallery"]').click(); await ready();
  assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth), 'gallery overflows '+width);
  await page.screenshot({path:out+'/gallery-'+width+'.png',fullPage:true});
  await page.locator('.card').nth(1).click(); await page.locator('#view-editor:not(.hidden)').waitFor();
 }
 mark('responsive layouts at 1440, 768 and 375 pixels');
 await page.setViewportSize({width:1440,height:1080});
 // Error boundaries use a fresh uncached template.
 await page.locator('#template-change').click();
 await page.route('**/api/templates/03_editorial_terracotta/scene',r=>r.abort());
 await page.locator('.card').nth(2).click(); await page.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('プレビューを読み込めません'));
 assert(await page.locator('#cards').isVisible()); await page.unroute('**/api/templates/03_editorial_terracotta/scene');
 await page.locator('.card').nth(2).click(); await page.locator('#view-editor:not(.hidden)').waitFor();
 await page.route('**/api/validate',r=>r.abort()); await upload(imported);
 await page.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('編集内容は保持されています'));
 await page.unroute('**/api/validate'); mark('scene and import network failures are recoverable');
 // B6: 書き出し失敗の種別ごとの表示(500 は error_id、413、解析不能、ネットワーク断)
 const failExport=async(handler,expected)=>{
  await page.route('**/api/generate',handler);
  await page.evaluate(()=>{document.querySelector('#toasts').textContent=''});
  await page.locator('#export-pptx').click();
  await page.waitForFunction(t=>document.querySelector('#toasts').textContent.includes(t),expected);
  await page.unroute('**/api/generate'); await page.waitForFunction(()=>!document.querySelector('#export-pptx').disabled);
 };
 await failExport(r=>r.fulfill({status:500,contentType:'application/json',body:JSON.stringify({error:'x',error_id:'abc12345'})}),'abc12345');
 await failExport(r=>r.fulfill({status:413,contentType:'application/json',body:JSON.stringify({error:'x'})}),'大きすぎます');
 await failExport(r=>r.fulfill({status:502,contentType:'text/html',body:'<html>bad gateway</html>'}),'サーバー内部でエラー');
 await failExport(r=>r.abort(),'サーバーに接続できません');
 mark('export failures show distinct messages (500 error_id, 413, non-JSON, network)');
 const ver=await page.locator('#app-version').textContent(); assert(/^v\d+\.\d+\.\d+/.test(ver)); mark('version shown in header: '+ver);
 await page.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
 await page.evaluate(()=>localStorage.setItem(document.querySelector('#save-status').dataset.draftKey,JSON.stringify({v:2,savedAt:Date.now(),templateId:'01_minimal_white',content:{},activeSlide:'bad'})));
 await page.reload(); await ready(); await page.locator('.card').first().click(); await input('title_top').waitFor(); await input('title_top').fill('復旧確認');
 assert((await page.locator('#canvas').textContent()).includes('復旧確認')); mark('malformed stored draft recovers without broken fields');
 // 試験的な選択肢(SPEC §11): 動き standard / presenter と配色 alt1〜alt3 に「試験的」バッジと、ホバー/フォーカスで読める説明。選択は従来どおり
 {
  const exp=await page.evaluate(()=>{const r={}; for(const s of ['[data-design-animation]','[data-design-variant]']) for(const b of document.querySelectorAll(s)){const id=b.dataset.designAnimation||b.dataset.designVariant;
    const desc=b.getAttribute('aria-describedby'); r[id]={badge:!!b.querySelector('.exp-badge')&&b.querySelector('.exp-badge').textContent, note:b.dataset.experimental||null, desc:desc?document.getElementById(desc).textContent:null}} return r});
  for (const id of ['standard','presenter']) { assert.equal(exp[id].badge,'試験的',id); assert.equal(exp[id].note,'PowerPoint 実機での表示を検証中です'); assert(exp[id].desc.includes('PowerPoint 実機での表示を検証中です')); }
  for (const id of ['alt1','alt2','alt3']) { assert.equal(exp[id].badge,'試験的',id); assert.equal(exp[id].note,'配色は最終調整中です'); assert(exp[id].desc.includes('配色は最終調整中です')); }
  for (const id of ['none','subtle','default']) { assert.equal(exp[id].badge,false,id); assert.equal(exp[id].note,null); }
  await page.locator('[data-design-animation="presenter"]').hover();
  const tip=await page.locator('[data-design-animation="presenter"]').evaluate(e=>getComputedStyle(e,'::after').content);
  assert(tip.includes('PowerPoint 実機での表示を検証中です'),'note readable on focus: '+tip);
  // 1366px 幅でも吹き出しが画面内に収まる(画面端では左右を反転)
  await page.setViewportSize({width:1366,height:900});
  for (const sel of ['[data-design-animation="standard"]','[data-design-animation="presenter"]','[data-design-variant="alt1"]','[data-design-variant="alt2"]','[data-design-variant="alt3"]']) {
   await page.locator(sel).scrollIntoViewIfNeeded(); await page.locator(sel).hover();
   const box=await page.locator(sel).evaluate(e=>{const s=getComputedStyle(e,'::after'); const w=parseFloat(s.width); const r=e.getBoundingClientRect(); const a=e.dataset.tipAlign;
     const left=a==='end'?r.right-w:a==='start'?r.left:r.left+r.width/2-w/2; return {left,right:left+w,vw:document.documentElement.clientWidth,a,content:s.content}});
   assert(box.content.length>2&&box.left>=0&&box.right<=box.vw,'tooltip inside the viewport at 1366px: '+sel+' '+JSON.stringify(box));
  }
  await page.setViewportSize({width:1440,height:1080});
  mark('experimental badges and hover/focus notes on standard/presenter and alt1-alt3');
 }
 // デザイン変更の race(1): 連続操作が 400 の時は最後に受け付けた設定へ戻り、下書きにも拒否された設定を残さない
 await page.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
 const rejectDesign=r=>r.fulfill({status:400,contentType:'application/json',body:JSON.stringify({error:'x',details:[{path:'design.variant',message:'テスト用に拒否'}]})});
 await page.route(/\/scene\?.*(variant=alt1|density=compact)/,rejectDesign);
 await page.locator('[data-design-variant="alt1"]').click(); await page.locator('[data-design-density="compact"]').click();
 await page.waitForFunction(()=>document.querySelector('[data-design-variant="default"]').getAttribute('aria-checked')==='true'&&document.querySelector('[data-design-density="standard"]').getAttribute('aria-checked')==='true');
 await page.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('この変更はできませんでした'));
 await page.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
 const draftDesign=await page.evaluate(()=>__latestDraft().content.design);
 assert.equal(draftDesign,undefined,'rejected design must not be saved: '+JSON.stringify(draftDesign));
 await page.unroute(/\/scene\?.*(variant=alt1|density=compact)/);
 mark('rejected consecutive design changes roll back to the last accepted design and the draft');
 // (2) 配色変更の scene 応答が保留のまま「発表」を押しても、最新の scene で表示される
 let release; const gate=new Promise(r=>{release=r});
 const holdAlt3=async r=>{await gate; await r.continue()};
 await page.route(/\/scene\?.*variant=alt3/,holdAlt3);
 await page.locator('[data-design-variant="alt3"]').click();
 await page.locator('#present-start').click();
 await page.waitForTimeout(300); assert(await page.locator('#present-stage').isHidden(),'present waits for the pending scene');
 release();
 await page.locator('#present-stage').waitFor({state:'visible'});
 const fills=async()=>page.evaluate(()=>({edit:document.querySelector('#canvas rect').getAttribute('fill'),present:document.querySelector('#present-stage svg rect').getAttribute('fill')}));
 await page.waitForFunction(()=>document.querySelector('#canvas rect').getAttribute('fill')!=='#ffffff');
 const f=await fills(); assert.equal(f.present,f.edit,'present background must match the edit preview: '+JSON.stringify(f)); assert.notEqual(f.present,'#ffffff');
 await page.keyboard.press('Escape'); await page.locator('#present-stage').waitFor({state:'hidden'});
 await page.unroute(/\/scene\?.*variant=alt3/,holdAlt3);
 await page.locator('#design-reset').click(); await page.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
 mark('presenting right after a design change waits for the pending scene and shows the new design');
 // M3-a: 成功した alt1 の後に alt2 が 400 → alt1 のまま。書き出しの design も alt1 だけ
 await page.locator('[data-design-variant="alt1"]').click();
 await page.waitForFunction(()=>document.querySelector('[data-design-variant="alt1"]').getAttribute('aria-checked')==='true'&&document.querySelector('#save-status').textContent==='保存済み');
 await page.route(/\/scene\?.*variant=alt2/,rejectDesign);
 await page.evaluate(()=>{document.querySelector('#toasts').textContent=''});
 await page.locator('[data-design-variant="alt2"]').click();
 await page.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('この変更はできませんでした'));
 assert.equal(await page.locator('[data-design-variant="alt1"]').getAttribute('aria-checked'),'true'); assert.equal(await page.locator('[data-design-variant="alt2"]').getAttribute('aria-checked'),'false');
 const genReq=page.waitForRequest(r=>r.url().includes('/api/generate')&&r.method()==='POST'); await page.locator('#export-pptx').click();
 assert.deepEqual(JSON.parse((await genReq).postData()).content.design,{variant:'alt1'});
 await page.waitForFunction(()=>!document.querySelector('#export-pptx').disabled); await page.unroute(/\/scene\?.*variant=alt2/,rejectDesign);
 mark('M3-a: alt2 rejected after alt1 accepted keeps alt1 (selection and export)');
 // 発表モードの属性(data-slide / data-transition / data-mode / data-design)と overlay
 await page.locator('[data-design-animation="subtle"]').click();
 await page.evaluate(()=>{Element.prototype.requestFullscreen=undefined});
 await page.locator('#present-start').click(); await page.locator('#present-stage').waitFor({state:'visible'});
 const st=()=>page.locator('#present-stage').evaluate(e=>({slide:e.dataset.slide,tr:e.dataset.transition,mode:e.dataset.mode,design:e.dataset.design,rect:JSON.stringify(e.getBoundingClientRect()),vw:innerWidth,vh:innerHeight}));
 let a0=await st(); assert.equal(a0.slide,'0'); assert.equal(a0.mode,'overlay'); assert.equal(JSON.parse(a0.design).variant,'alt1');
 const r0=JSON.parse(a0.rect); assert(r0.width===a0.vw&&r0.height===a0.vh,'overlay fills the viewport');
 await page.keyboard.press('ArrowRight'); await page.waitForFunction(()=>document.querySelector('#present-stage').dataset.slide==='1');
 assert.equal((await st()).tr,'fade');
 await page.keyboard.press('Escape'); await page.locator('#present-stage').waitFor({state:'hidden'});
 await page.locator('[data-design-animation="none"]').click(); await page.locator('#present-start').click(); await page.locator('#present-stage').waitFor({state:'visible'});
 await page.keyboard.press('ArrowRight'); await page.waitForFunction(()=>document.querySelector('#present-stage').dataset.slide==='1'); assert.equal((await st()).tr,'none');
 await page.keyboard.press('Escape'); await page.locator('#present-stage').waitFor({state:'hidden'});
 mark('present stage exposes data-slide / data-transition / data-mode(overlay) / data-design');
 // M3-b: 保留中の scene を待ってから発表し、data-design は alt3
 let release2; const gate2=new Promise(r=>{release2=r}); const slow=async r=>{await new Promise(x=>setTimeout(x,1500)); await r.continue()};
 await page.route(/\/scene\?.*variant=alt3/,slow);
 await page.locator('[data-design-variant="alt3"]').click(); await page.locator('#present-start').click(); await page.locator('#present-stage').waitFor({state:'visible'});
 assert.equal(JSON.parse(await page.locator('#present-stage').getAttribute('data-design')).variant,'alt3');
 await page.keyboard.press('Escape'); await page.locator('#present-stage').waitFor({state:'hidden'}); await page.unroute(/\/scene\?.*variant=alt3/,slow);
 mark('M3-b: data-design is alt3 as soon as the stage is visible');
 // N: 推奨文字数は scene の recommended を使う(compact を card_desc=23 に書き換え)
 await page.route(/\/scene\?.*density=compact/,async r=>{const res=await r.fetch(); const j=await res.json(); j.recommended=Object.assign({},j.recommended,{card_desc:23}); await r.fulfill({response:res,json:j})});
 await page.locator('[data-design-density="compact"]').click(); await page.locator('.rail-btn').nth(5).click();
 await page.waitForFunction(()=>document.querySelector('#fields').textContent.includes('目安23文字'));
 assert(!(await page.locator('#fields').textContent()).includes('目安19文字'),'no hard-coded compact table');
 await page.unroute(/\/scene\?.*density=compact/); await page.locator('#design-reset').click(); await page.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
 mark('recommended character counts come from the scene response');
 const saved=()=>page.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
 const checked=v=>page.waitForFunction(v=>document.querySelector('[data-design-variant="'+v+'"]').getAttribute('aria-checked')==='true',v);
 const toastHas=t=>page.waitForFunction(t=>document.querySelector('#toasts').textContent.includes(t),t);
 const clearToasts=()=>page.evaluate(()=>{document.querySelector('#toasts').textContent=''});
 // 世代: alt1 確定 → alt2 の scene を保留 → variant:alt3 の JSON を取り込む → 保留した alt2 に 400 → 画面も下書きも alt3 のまま
 await page.locator('[data-design-variant="alt1"]').click(); await checked('alt1'); await saved();
 let relB1, doneB1; const gateB1=new Promise(r=>{relB1=r}); const answeredB1=new Promise(r=>{doneB1=r});
 const holdRejectB1=async r=>{await gateB1; await rejectDesign(r); doneB1()};
 await page.route(/\/scene\?.*variant=alt2/,holdRejectB1);
 await page.locator('[data-design-variant="alt2"]').click(); await checked('alt2');
 const sample=(await (await fetch(base+'/api/templates')).json()).sample;
 await clearToasts(); await upload(Object.assign(structuredClone(sample),{design:{variant:'alt3'}})); await toastHas('取り込みました');
 await checked('alt3'); await saved();
 await clearToasts(); relB1(); await answeredB1; await page.waitForTimeout(400);
 assert.equal(await page.locator('[data-design-variant="alt3"]').getAttribute('aria-checked'),'true','stale 400 must not roll back the imported design');
 assert.equal(await page.locator('[data-design-variant="alt1"]').getAttribute('aria-checked'),'false');
 assert(!(await page.locator('#toasts').textContent()).includes('この変更はできませんでした'),'stale failure must be ignored');
 await saved(); assert.deepEqual(await page.evaluate(()=>__latestDraft().content.design),{variant:'alt3'});
 await page.unroute(/\/scene\?.*variant=alt2/,holdRejectB1);
 mark('generation: a stale 400 after JSON import does not roll back the imported design');
 // 書き出しは保留中の design の確定を待つ: alt1 確定 → alt2 保留 → PPTX 書き出し → alt2 に 400 → 生成 POST は alt1、その旨を表示
 await page.locator('[data-design-variant="alt1"]').click(); await checked('alt1'); await saved();
 let relB2; const gateB2=new Promise(r=>{relB2=r}); const holdRejectB2=async r=>{await gateB2; await rejectDesign(r)};
 await page.route(/\/scene\?.*variant=alt2/,holdRejectB2);
 let genSeen=false; const onReq=r=>{if(r.url().includes('/api/generate')) genSeen=true}; page.on('request',onReq);
 await page.locator('[data-design-variant="alt2"]').click(); await clearToasts();
 const genB2=page.waitForRequest(r=>r.url().includes('/api/generate')&&r.method()==='POST'); await page.locator('#export-pptx').click();
 await page.waitForTimeout(400); assert(!genSeen,'export must wait for the pending design'); relB2();
 assert.deepEqual(JSON.parse((await genB2).postData()).content.design,{variant:'alt1'});
 await toastHas('確定済みの設定'); await checked('alt1');
 await page.waitForFunction(()=>!document.querySelector('#export-pptx').disabled); page.off('request',onReq);
 await page.unroute(/\/scene\?.*variant=alt2/,holdRejectB2);
 // JSON 保存も確定を待つ(こちらは alt2 が 200 → alt2 で保存)
 let relB2b; const gateB2b=new Promise(r=>{relB2b=r}); const holdB2b=async r=>{await gateB2b; await r.continue()};
 await page.route(/\/scene\?.*variant=alt2/,holdB2b);
 await page.locator('[data-design-variant="alt2"]').click();
 const jsonB2=page.waitForEvent('download'); await page.locator('#export-json').click(); await page.waitForTimeout(300); relB2b();
 await (await jsonB2).saveAs(out+'/pending-design.json');
 assert.deepEqual(JSON.parse(await fs.readFile(out+'/pending-design.json','utf8')).design,{variant:'alt2'});
 await page.unroute(/\/scene\?.*variant=alt2/,holdB2b);
 mark('exports wait for the pending design and use the accepted (or rolled back) design');
 // 発表: presenter を選んで発表すると data-design.animation が presenter
 await page.locator('[data-design-animation="presenter"]').click(); await saved();
 await page.locator('#present-start').click(); await page.locator('#present-stage').waitFor({state:'visible'});
 assert.equal(JSON.parse(await page.locator('#present-stage').getAttribute('data-design')).animation,'presenter');
 await page.keyboard.press('Escape'); await page.locator('#present-stage').waitFor({state:'hidden'});
 await page.locator('#design-reset').click(); await saved();
 mark('present stage data-design carries the current animation');
 // プレビューの縮小下限: 02・compact でカード説明に「あ」12 行 → 10pt 未満にせず、収まらなければ切らずにはみ出して表示
 await page.locator('[data-view="gallery"]').click(); await page.locator('.card',{hasText:'コーポレート ネイビー'}).click();
 await page.waitForFunction(()=>document.querySelector('#editor-title').textContent.includes('ネイビー'));
 await page.locator('[data-design-density="compact"]').click(); await saved();
 await page.locator('.rail-btn').nth(5).click();
 const descPath='sections.1.slides.0.cards.0.1'; const descBefore=await input(descPath).inputValue();
 const tall=Array(12).fill('あ').join('\n'); await input(descPath).fill(tall); await saved();
 const vStatus=await page.evaluate(async()=>{const c=__latestDraft().content; return (await fetch('/api/validate',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({content:c})})).status});
 assert.equal(vStatus,200);
 const fitB3=await page.evaluate(t=>{const g=[...document.querySelectorAll('#canvas g')].find(x=>x.textContent===t.replace(/\n/g,'')); if(!g) return null;
   const div=g.querySelector('foreignObject > div'); const sizes=[...div.querySelectorAll('div,span')].filter(x=>x.style.fontSize).map(x=>parseFloat(x.style.fontSize));
   const spans=div.querySelectorAll('span'); const last=spans[spans.length-1].getBoundingClientRect(); const fo=g.querySelector('foreignObject');
   return {min:Math.min(...sizes),fits:div.scrollHeight<=div.clientHeight+1,overflow:g.getAttribute('data-overflow'),divOv:getComputedStyle(div).overflow,foOv:fo.getAttribute('overflow'),lastH:last.height}},tall);
 assert(fitB3,'card description element found'); assert(fitB3.min>=10-1e-6,'preview font must not go below 10pt: '+JSON.stringify(fitB3));
 assert(fitB3.fits||(fitB3.overflow==='true'&&fitB3.divOv==='visible'&&fitB3.foOv==='visible'),'overflowing text must be shown, not clipped: '+JSON.stringify(fitB3));
 assert(fitB3.lastH>0);
 if(fitB3.overflow==='true') assert((await page.locator('#quality-summary').textContent()).includes('枠からはみ出す欄'),'overflow is announced in the aria-live quality summary');
 await input(descPath).fill(descBefore); await page.locator('#design-reset').click(); await saved();
 mark('preview shrink floor is min(10pt, size) and overflow is shown: '+JSON.stringify(fitB3));
 // ---- デザイン状態機械(design_state.js)の競合 3 件 ----
 const tpls=(await (await fetch(base+'/api/templates')).json()).templates; const tname=id=>tpls.find(t=>t.id===id).name;
 const card=id=>page.getByRole('button',{name:tname(id)+'を使う',exact:true});
 const reject400=r=>r.fulfill({status:400,contentType:'application/json',body:JSON.stringify({error:'x',details:[{path:'design.variant',message:'テスト用に拒否'}]})});
 // (1) 01 で alt1 確定 → 02 の scene を保留して 03 を選択 → 03 表示後に 02 へ 400 → alt1 のまま、JSON の design も alt1
 await page.locator('[data-view="gallery"]').click(); await card('01_minimal_white').click();
 await page.waitForFunction(n=>document.querySelector('#editor-title').textContent===n,tname('01_minimal_white'));
 await page.locator('[data-design-variant="alt1"]').click(); await checked('alt1'); await saved();
 let relT2, doneT2; const gateT2=new Promise(r=>{relT2=r}); const answeredT2=new Promise(r=>{doneT2=r}); let heldT2=false;
 const holdT2=async r=>{ if(heldT2) return r.continue(); heldT2=true; await gateT2; await reject400(r); doneT2(); };
 await page.route(/\/api\/templates\/02_corporate_navy\/scene/,holdT2);
 await page.locator('[data-view="gallery"]').click(); await card('02_corporate_navy').click(); await page.waitForTimeout(200);
 await card('03_editorial_terracotta').click();
 await page.waitForFunction(n=>document.querySelector('#editor-title').textContent===n,tname('03_editorial_terracotta')); await checked('alt1');
 await clearToasts(); relT2(); await answeredT2; await page.waitForTimeout(400);
 assert.equal(await page.locator('[data-design-variant="alt1"]').getAttribute('aria-checked'),'true','stale template 400 must keep alt1');
 const jsonT=page.waitForEvent('download'); await page.locator('#export-json').click(); await (await jsonT).saveAs(out+'/stale-template.json');
 assert.deepEqual(JSON.parse(await fs.readFile(out+'/stale-template.json','utf8')).design,{variant:'alt1'},'JSON export keeps alt1');
 assert(!(await page.locator('#toasts').textContent()).includes('標準に戻しました'),'no fallback toast for a stale template');
 await page.unroute(/\/api\/templates\/02_corporate_navy\/scene/,holdT2);
 mark('blocker1: a stale 400 for an earlier template keeps the selected design (selection and JSON export)');
 // (2) alt2 の scene を保留 → PPTX・JSON・発表を開始 → リセット → 古い要求を待たずに 3 種とも標準で始まる
 let relR, doneR; const gateR=new Promise(r=>{relR=r}); const answeredR=new Promise(r=>{doneR=r});
 const holdR=async r=>{await gateR; await reject400(r); doneR()};
 await page.route(/\/scene\?.*variant=alt2/,holdR);
 await page.locator('[data-design-variant="alt2"]').click(); await checked('alt2');
 let started=false; const onGen=r=>{if(r.url().includes('/api/generate')) started=true}; page.on('request',onGen);
 const genR=page.waitForRequest(r=>r.url().includes('/api/generate')&&r.method()==='POST');
 const jsonR=page.waitForEvent('download',d=>d.suggestedFilename().endsWith('.json'));
 await page.locator('#export-pptx').click(); await page.locator('#export-json').click(); await page.locator('#present-start').click();
 await page.waitForTimeout(300); assert(!started,'exports wait while alt2 is pending'); assert(await page.locator('#present-stage').isHidden());
 await clearToasts(); await page.locator('#design-reset').click();
 assert.equal(JSON.parse((await genR).postData()).content.design,undefined,'PPTX starts with the default design');
 await (await jsonR).saveAs(out+'/reset-pending.json');
 assert.equal(JSON.parse(await fs.readFile(out+'/reset-pending.json','utf8')).design,undefined,'JSON starts with the default design');
 await page.locator('#present-stage').waitFor({state:'visible'});
 assert.equal(JSON.parse(await page.locator('#present-stage').getAttribute('data-design')).variant,'default');
 await page.keyboard.press('Escape'); await page.locator('#present-stage').waitFor({state:'hidden'});
 await page.waitForFunction(()=>!document.querySelector('#export-pptx').disabled); page.off('request',onGen);
 relR(); await answeredR; await page.waitForTimeout(400); await checked('default');
 assert(!(await page.locator('#toasts').textContent()).includes('この変更はできませんでした'),'old 400 after reset is ignored');
 assert.equal(await page.evaluate(()=>__latestDraft().content.design),undefined);
 await page.unroute(/\/scene\?.*variant=alt2/,holdR);
 mark('blocker2: reset while a design is pending starts PPTX, JSON and present with the default design at once');
 // (4) 01 で variant:alt1 の JSON 取り込みを開始(検証待ち)→ 05(未取得)を選択(scene 保留)→ 取り込み完了 → 05 の scene → 05 + alt1、タイトルも残る
 await page.locator('[data-view="gallery"]').click(); await card('01_minimal_white').click();
 await page.waitForFunction(n=>document.querySelector('#editor-title').textContent===n,tname('01_minimal_white')); await checked('default'); await saved();
 let relV; const gateV=new Promise(r=>{relV=r}); const holdV=async r=>{await gateV; await r.continue()};
 let relS2; const gateS2=new Promise(r=>{relS2=r}); let heldS2=false; const holdS2=async r=>{ if(heldS2) return r.continue(); heldS2=true; await gateS2; await r.continue(); };
 await page.route('**/api/validate',holdV); await page.route(/\/api\/templates\/05_midnight_tech\/scene/,holdS2);
 const sampleI=(await (await fetch(base+'/api/templates')).json()).sample;
 await clearToasts(); await upload(Object.assign(structuredClone(sampleI),{title_top:'取込中',design:{variant:'alt1'}}));
 await page.waitForTimeout(200);
 await page.locator('[data-view="gallery"]').click(); await card('05_midnight_tech').click(); await page.waitForTimeout(200);
 relV(); await toastHas('取り込みました'); relS2();
 await page.waitForFunction(n=>document.querySelector('#editor-title').textContent===n,tname('05_midnight_tech')); await checked('alt1'); await saved();
 const dI=await page.evaluate(()=>__latestDraft());
 assert.equal(dI.templateId,'05_midnight_tech'); assert.equal(dI.content.title_top,'取込中'); assert.deepEqual(dI.content.design,{variant:'alt1'},'imported design survives the template switch');
 await page.unroute('**/api/validate',holdV); await page.unroute(/\/api\/templates\/05_midnight_tech\/scene/,holdS2);
 mark('review5-1: a template switch that finishes after a JSON import keeps the imported design');
 // (5) alt2 の scene を保留して JSON・PPTX 書き出し → 200 で {} → 拒否として alt1 に戻り、書き出しは alt1 で進む
 let relE; const gateE=new Promise(r=>{relE=r}); const holdE=async r=>{await gateE; await r.fulfill({status:200,contentType:'application/json',body:'{}'})};
 await page.route(/\/scene\?.*variant=alt2/,holdE);
 await page.locator('[data-design-variant="alt2"]').click(); await checked('alt2'); await clearToasts();
 // 書き出しの通知で古い通知が押し出されるので、出た通知を全て記録する
 await page.evaluate(()=>{window.__toastLog=[]; new MutationObserver(ms=>{for(const m of ms) for(const n of m.addedNodes) window.__toastLog.push(n.textContent)}).observe(document.querySelector('#toasts'),{childList:true})});
 const genE=page.waitForRequest(r=>r.url().includes('/api/generate')&&r.method()==='POST');
 const jsonE=page.waitForEvent('download',d=>d.suggestedFilename().endsWith('.json'));
 await page.locator('#export-json').click(); await page.locator('#export-pptx').click(); await page.waitForTimeout(200); relE();
 assert.deepEqual(JSON.parse((await genE).postData()).content.design,{variant:'alt1'});
 await (await jsonE).saveAs(out+'/invalid-scene.json');
 assert.deepEqual(JSON.parse(await fs.readFile(out+'/invalid-scene.json','utf8')).design,{variant:'alt1'});
 await page.waitForFunction(()=>window.__toastLog.some(t=>t.includes('この変更はできませんでした。プレビューの形式が正しくありません。'))); await checked('alt1');
 await page.waitForFunction(()=>!document.querySelector('#export-pptx').disabled);
 assert.deepEqual(await page.evaluate(()=>__latestDraft().content.design),{variant:'alt1'},'invalid scene is never saved');
 assert.deepEqual(errors,[],'no exception from an invalid scene');
 await page.unroute(/\/scene\?.*variant=alt2/,holdE);
 await page.locator('#design-reset').click(); await saved();
 mark('review5-2: a 200 with an invalid scene is rejected and waiting exports continue with the accepted design');
 // (3) 標準 → alt1 → alt2、alt1 だけ 200、alt2 保留中にタブを閉じる → 開き直すと下書きは alt1
 let relA1; const gateA1=new Promise(r=>{relA1=r}); const holdA1=async r=>{await gateA1; await r.continue()};
 await page.route(/\/scene\?.*variant=alt1/,holdA1); await page.route(/\/scene\?.*variant=alt2/,()=>{});
 // alt1 の scene はキャッシュ済みなので、別テンプレートで alt1 が初めて要求される状態にする
 await page.locator('[data-view="gallery"]').click(); await card('04_botanical_sage').click();
 await page.waitForFunction(n=>document.querySelector('#editor-title').textContent===n,tname('04_botanical_sage')); await saved();
 const a1Done=page.waitForResponse(r=>/variant=alt1/.test(r.url()));
 await page.locator('[data-design-variant="alt1"]').click(); await page.locator('[data-design-variant="alt2"]').click(); await checked('alt2');
 relA1(); await a1Done; await page.waitForTimeout(400);
 const closed=page.waitForEvent('close'); await page.close({runBeforeUnload:true}); await closed;
 const page2=await context.newPage(); page2.setDefaultTimeout(15000); page2.on('pageerror',e=>errors.push(e.message));
 await page2.goto(base); await page2.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
 const reopened=await page2.evaluate(()=>__latestDraft());
 assert.equal(reopened.templateId,'04_botanical_sage'); assert.deepEqual(reopened.content.design,{variant:'alt1'},'draft keeps the last accepted design');
 await page2.getByRole('button',{name:tname('04_botanical_sage')+'を使う',exact:true}).click();
 await page2.waitForFunction(()=>document.querySelector('[data-design-variant="alt1"]')&&document.querySelector('[data-design-variant="alt1"]').getAttribute('aria-checked')==='true');
 mark('blocker3: closing the tab while alt2 is pending keeps the accepted alt1 in the draft');
 // (6) 下書きの消失: 表紙タイトル変更 → 4 枚目の詳細に 2,001 文字 → 保存済み → 再読み込み(サーバ検証は 400)→ 同じテンプレートを選ぶ → タイトル・詳細が残る
 {
  const p=page2; const f=x=>p.locator('[data-path="'+x+'"]'); const savedP=()=>p.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  const stored=()=>p.evaluate(()=>__latestDraft().content);
  const detail='sections.0.slides.0.detail', long='あ'.repeat(2001);
  await p.locator('.rail-btn').nth(0).click(); await f('title_top').waitFor(); await f('title_top').fill('手元の原稿'); await p.locator('.rail-btn').nth(3).click();
  await f(detail).fill(long); await savedP();
  assert.equal((await stored()).title_top,'手元の原稿');
  const vRes=p.waitForResponse(r=>r.url().endsWith('/api/validate')); await p.reload(); assert.equal((await vRes).status(),400,'server still rejects the over-limit draft');
  await p.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
  await p.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('文字数の上限を超えた欄'));
  assert.equal((await stored()).title_top,'手元の原稿','reload alone keeps the draft');
  await p.getByRole('button',{name:tname('04_botanical_sage')+'を使う',exact:true}).click(); await f(detail).waitFor();
  assert.equal(Array.from(await f(detail).inputValue()).length,2001,'restored over-limit text shown');
  await p.locator('#validation-summary').waitFor({state:'visible'});
  assert((await p.locator('#validation-summary').textContent()).includes('上限を超えた欄'));
  await p.locator('#validation-summary button').first().click();
  assert.equal(await p.evaluate(()=>document.activeElement.dataset.path),detail,'error links to the over-limit field');
  await p.locator('.rail-btn').nth(0).click(); assert.equal(await f('title_top').inputValue(),'手元の原稿','restored title shown');
  await savedP(); let c=await stored(); assert.equal(c.title_top,'手元の原稿','draft not overwritten by the sample'); assert.equal(Array.from(c.sections[0].slides[0].detail).length,2001);
  // PPTX 書き出しは既存の入力エラー表示で止まる(生成要求は出さない)
  let genP=false; const onG=r=>{if(r.url().includes('/api/generate')) genP=true}; p.on('request',onG);
  await p.locator('#validation-summary').evaluate(e=>e.classList.add('hidden'));
  await p.locator('#export-pptx').click(); await p.locator('#validation-summary').waitFor({state:'visible'}); await p.waitForTimeout(300);
  assert(!genP,'over-limit draft is not exported'); p.off('request',onG);
  // 別テンプレートを選び直してもタイトルは残る
  await p.locator('[data-view="gallery"]').click(); await p.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click();
  await p.waitForFunction(n=>document.querySelector('#editor-title').textContent===n,tname('01_minimal_white'));
  assert.equal(await f('title_top').inputValue(),'手元の原稿'); await savedP(); c=await stored();
  assert.equal(c.title_top,'手元の原稿'); assert.equal(Array.from(c.sections[0].slides[0].detail).length,2001);
  mark('final: an over-limit draft rejected by the server is restored as is, links to the field, blocks export and survives template reselection');
 }
 // (7) 元どおりに戻せない旧形式の下書き: templateId 欠落 / 未知の templateId / JSON 不正 / design だけ不正
 //     → 使える部分を戻し、通知・JSON 保存。元の下書き(v1 キー)は書き換えも削除もされない
 {
  const p=page2; const f=x=>p.locator('[data-path="'+x+'"]');
  const sampleR=(await (await fetch(base+'/api/templates')).json()).sample;
  const goodDraft=()=>({v:1,templateId:'01_minimal_white',activeSlide:0,content:Object.assign(structuredClone(sampleR),{title_top:'退避前'})});
  const cases=[
   ['templateId missing',(()=>{const d=goodDraft(); delete d.templateId; return JSON.stringify(d)})(),true],
   ['unknown templateId',JSON.stringify(Object.assign(goodDraft(),{templateId:'99_unknown'})),true],
   ['invalid JSON','{"v":1,"content":{"title_top":"退避前"',false],
   ['invalid design only',(()=>{const d=goodDraft(); d.content.design={variant:'bogus',density:5}; return JSON.stringify(d)})(),true],
  ];
  for (const [label,raw,usable] of cases) {
   await p.evaluate(r=>{localStorage.clear(); localStorage.setItem('slide-studio-draft-v1',r)},raw);
   await p.reload(); await p.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
   await p.locator('#draft-recovery').waitFor({state:'visible'});
   await p.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click();
   await p.waitForFunction(n=>document.querySelector('#editor-title').textContent===n,tname('01_minimal_white'));
   await p.locator('.rail-btn').nth(0).click();
   assert.equal(await f('title_top').inputValue(),usable?'退避前':sampleR.title_top,label+': usable parts restored');
   await f('subtitle').fill('上書き後 '+label.length); await p.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
   const after=await p.evaluate(()=>({v1:localStorage.getItem('slide-studio-draft-v1'),own:localStorage.getItem(document.querySelector('#save-status').dataset.draftKey)}));
   assert.equal(after.v1,raw,label+': original draft untouched'); assert(after.own&&after.own!==raw);
   const dl=p.waitForEvent('download'); await p.locator('#draft-recovery-save').click(); const file=out+'/recovered-'+cases.findIndex(c=>c[0]===label)+'.json'; await (await dl).saveAs(file);
   const text=await fs.readFile(file,'utf8');
   if (usable) assert.equal(JSON.parse(text).title_top,'退避前',label+': download has the original content'); else assert.equal(text,raw);
   await p.locator('#draft-recovery-close').click(); await f('subtitle').fill('もう一度'); await p.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
   assert(await p.locator('#draft-recovery').isHidden(),label+': notice shown only once');
   // 下書き画面の「他の下書き」に元の下書きが出て、JSON として保存できる
   await p.locator('[data-view="drafts"]').click(); await p.locator('.other-drafts').waitFor();
   assert((await p.locator('.other-drafts').textContent()).includes('旧形式'));
   const dl2=p.waitForEvent('download'); await p.locator('.other-drafts').getByRole('button',{name:'JSONとして保存'}).first().click(); await (await dl2).saveAs(file+'.list');
   assert.equal(await fs.readFile(file+'.list','utf8'),text);
  }
  assert.equal(await p.evaluate(()=>__latestDraft().content.design),undefined,'invalid design normalized');
  mark('final: unrestorable legacy drafts restore their usable parts, stay untouched, are announced once and downloadable');
 }
 // (8) タブごとのキー: A・B を開いて同時に保存 → それぞれのキーに残る。A を閉じて B が保存しても A のキーは残る
 {
  await page2.evaluate(()=>localStorage.clear()); await page2.close();
  const open=async()=>{const q=await context.newPage(); q.setDefaultTimeout(15000); q.on('pageerror',e=>errors.push(e.message)); await q.goto(base); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N); return q};
  const A=await open(), B=await open();
  const use=async q=>{await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('[data-path="title_top"]').waitFor()};
  await use(A); await use(B);
  const own=q=>q.evaluate(()=>JSON.parse(localStorage.getItem(document.querySelector('#save-status').dataset.draftKey)).content.title_top);
  await Promise.all([A.locator('[data-path="title_top"]').fill('タブA'), B.locator('[data-path="title_top"]').fill('タブB')]);
  await Promise.all([A,B].map(q=>q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み')));
  assert.equal(await own(A),'タブA'); assert.equal(await own(B),'タブB');
  await A.close();
  await B.locator('[data-path="title_top"]').fill('タブB2'); await B.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  const titles=await B.evaluate(()=>Object.keys(localStorage).filter(k=>k.startsWith('slide-studio-draft-v2:')).map(k=>JSON.parse(localStorage.getItem(k)).content.title_top).sort());
  assert.deepEqual(titles,['タブA','タブB2'],'each tab keeps its own draft');
  await B.close();
  mark('final: concurrent saves from two tabs go to separate keys and neither is lost');
 }
 // (10) 出自の規則: A、B の順に保存 → A を再読み込みして「編集を続ける」→ A・B それぞれの下書きは残る
 {
  const open=async()=>{const q=await context.newPage(); q.setDefaultTimeout(15000); q.on('pageerror',e=>errors.push(e.message)); await q.goto(base); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N); return q};
  const A0=await open(); await A0.evaluate(()=>localStorage.clear()); await A0.close();
  const A=await open(), B=await open();
  const use=async(q,title)=>{await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('[data-path="title_top"]').waitFor();
    await q.locator('[data-path="title_top"]').fill(title); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み')};
  await use(A,'出自A'); await use(B,'出自B');
  const titles=q=>q.evaluate(()=>Object.keys(localStorage).filter(k=>k.startsWith('slide-studio-draft-v2:')).map(k=>JSON.parse(localStorage.getItem(k)).content.title_top).sort());
  await A.reload(); await A.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
  await A.locator('[data-view="drafts"]').click(); await A.getByRole('button',{name:'編集を続ける'}).click(); await A.locator('#editor-title').waitFor();
  await A.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  const t=await titles(A); assert(t.includes('出自A')&&t.includes('出自B'),'A and B drafts both kept: '+JSON.stringify(t));
  await A.close(); await B.close();
  mark('final: reopening the latest draft from another tab writes to a new key, so [A,B] stay');
 }
 // (11) 自動削除なし: 7 日超の他キー 21 件は保存しても 1 件も消えない。整理の案内と、確認付きの「削除」
 {
  const q=await context.newPage(); q.setDefaultTimeout(15000); q.on('pageerror',e=>errors.push(e.message));
  await q.goto(base); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
  const sampleD=(await (await fetch(base+'/api/templates')).json()).sample;
  await q.evaluate(s=>{localStorage.clear(); for(let i=0;i<21;i++) localStorage.setItem('slide-studio-draft-v2:old'+String(i).padStart(2,'0'),JSON.stringify({v:2,savedAt:Date.now()-30*86400000-i*1000,templateId:'01_minimal_white',activeSlide:0,content:Object.assign({},s,{title_top:'古'+i})}))},sampleD);
  await q.reload(); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
  await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('[data-path="title_top"]').waitFor();
  for (const t of ['新1','新2']) { await q.locator('[data-path="title_top"]').fill(t); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み'); }
  const olds=()=>q.evaluate(()=>Object.keys(localStorage).filter(k=>k.startsWith('slide-studio-draft-v2:old')).length);
  assert.equal(await olds(),21,'no automatic deletion');
  await q.locator('[data-view="drafts"]').click(); await q.locator('.other-drafts').waitFor();
  assert((await q.locator('.draft-tidy').textContent()).includes('古い下書きを整理してください'));
  q.once('dialog',d=>d.dismiss()); await q.locator('.other-drafts').getByRole('button',{name:'削除'}).first().click(); await q.waitForTimeout(200);
  assert.equal(await olds(),21,'cancelled delete keeps the draft');
  q.once('dialog',d=>d.accept()); await q.locator('.other-drafts').getByRole('button',{name:'削除'}).first().click(); await q.waitForTimeout(200);
  assert.equal(await olds(),20,'confirmed delete removes one draft');
  // (12) 保存待ち(300ms)の間に別の下書きを開いても、直前の入力は元のキーに書かれる
  await q.locator('[data-view="gallery"]').click(); await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('[data-path="title_top"]').waitFor();
  const keyBefore=await q.evaluate(()=>document.querySelector('#save-status').dataset.draftKey);
  await q.locator('[data-path="title_top"]').fill('直前の入力');
  await q.evaluate(()=>{document.querySelector('[data-view="drafts"]').click(); [...document.querySelectorAll('.other-drafts button')].find(b=>b.textContent==='この下書きを開く').click()});
  await q.locator('#editor-title').waitFor(); await q.waitForFunction(k=>document.querySelector('#save-status').dataset.draftKey!==k,keyBefore);
  assert.equal(await q.evaluate(k=>JSON.parse(localStorage.getItem(k)).content.title_top,keyBefore),'直前の入力','pending input flushed to its own key before switching');
  await q.close();
  mark('final: no automatic deletion (tidy notice, confirmed delete) and a pending save is flushed before opening another draft');
 }
 // (13) 古い一覧からの削除: B が一覧を開いた後に A が改題して保存・閉じる → B の削除確認は拒否され、新稿が残る
 {
  const open=async()=>{const q=await context.newPage(); q.setDefaultTimeout(15000); q.on('pageerror',e=>errors.push(e.message)); await q.goto(base); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N); return q};
  const A0=await open(); await A0.evaluate(()=>localStorage.clear()); await A0.close();
  const A=await open();
  await A.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await A.locator('[data-path="title_top"]').waitFor();
  await A.locator('[data-path="title_top"]').fill('A旧'); await A.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  const keyA=await A.evaluate(()=>document.querySelector('#save-status').dataset.draftKey);
  const B=await open(); await B.locator('[data-view="drafts"]').click(); await B.locator('.other-drafts').waitFor();
  assert((await B.locator('.other-drafts').textContent()).includes('A旧'));
  await A.locator('[data-path="title_top"]').fill('A新'); await A.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み'); await A.close();
  B.once('dialog',d=>d.accept()); await B.locator('.other-drafts').getByRole('button',{name:'削除'}).first().click();
  await B.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('この下書きは別のタブで更新されました'));
  assert.equal(await B.evaluate(k=>JSON.parse(localStorage.getItem(k)).content.title_top,keyA),'A新','newer draft is not deleted from a stale list');
  assert((await B.locator('.other-drafts').textContent()).includes('A新'),'list reloaded');
  await B.close();
  mark('final: deleting from a stale list is refused and the newer draft stays');
 }
 // (14)(15) 自タブのキーが部分的にしか戻せない(型不一致)/ 読めない JSON → 再読み込み・テンプレ選択後も元のキーは不変
 for (const [label,mutate] of [['type mismatch',raw=>{const d=JSON.parse(raw); d.content.sections='壊れ'; return JSON.stringify(d)}],['broken JSON',()=>'{"broken":']]) {
  const q=await context.newPage(); q.setDefaultTimeout(15000); q.on('pageerror',e=>errors.push(e.message));
  await q.goto(base); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N); await q.evaluate(()=>localStorage.clear());
  await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('[data-path="title_top"]').waitFor();
  await q.locator('[data-path="title_top"]').fill('元キー'); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  const key=await q.evaluate(()=>document.querySelector('#save-status').dataset.draftKey);
  const raw=mutate(await q.evaluate(k=>localStorage.getItem(k),key));
  await q.evaluate(([k,v])=>localStorage.setItem(k,v),[key,raw]);
  await q.reload(); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
  await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('#editor-title').waitFor();
  await q.locator('.rail-btn').nth(0).click(); await q.locator('[data-path="title_top"]').fill('その後の編集'); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  assert.notEqual(await q.evaluate(()=>document.querySelector('#save-status').dataset.draftKey),key,label+': a new key is used');
  assert.equal(await q.evaluate(k=>localStorage.getItem(k),key),raw,label+': the original key is untouched');
  await q.close();
 }
 mark('final: an own key that cannot be restored exactly (type mismatch / broken JSON) is left untouched and a new key is used');
 // (16)〜(19) ごみ箱: 削除 → ごみ箱 → 元に戻す / ごみ箱へ書けない時は削除しない / 写した直後に元キーが更新されたら元キーを残す / 30 日超のごみ箱だけ空にする
 {
  const sampleT=(await (await fetch(base+'/api/templates')).json()).sample;
  const otherRaw=JSON.stringify({v:2,savedAt:Date.now()-86400000,templateId:'01_minimal_white',activeSlide:0,content:Object.assign({},sampleT,{title_top:'ごみ対象'})});
  const OTHER='slide-studio-draft-v2:trash-target';
  const openWith=async(init)=>{const q=await context.newPage(); q.setDefaultTimeout(15000); q.on('pageerror',e=>errors.push(e.message)); if(init) await q.addInitScript(init);
    await q.goto(base); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N); return q};
  const seed=async(q,entries)=>{await q.evaluate(es=>{localStorage.clear(); for(const [k,v] of es) localStorage.setItem(k,v)},entries); await q.reload(); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N)};
  const keys=q=>q.evaluate(()=>Object.fromEntries(Object.keys(localStorage).filter(k=>k.startsWith('slide-studio-draft')).map(k=>[k,localStorage.getItem(k)])));
  const delOther=async q=>{await q.locator('[data-view="drafts"]').click(); await q.locator('.other-drafts').waitFor(); q.once('dialog',d=>d.accept()); await q.locator('.other-drafts').getByRole('button',{name:'削除'}).first().click(); await q.waitForTimeout(200)};
  // (16)
  let q=await openWith(); await seed(q,[[OTHER,otherRaw]]);
  // 自分の下書き(新しいキー)を作ってから、他の下書きを削除する
  await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('#editor-title').waitFor(); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  await delOther(q);
  let k=await keys(q); const trashKeys=Object.keys(k).filter(x=>x.startsWith('slide-studio-draft-trash:'+OTHER+':'));
  assert.equal(k[OTHER],undefined,'moved out of the drafts'); assert.equal(trashKeys.length,1); assert.equal(k[trashKeys[0]],otherRaw,'trash keeps the exact content');
  assert((await q.locator('.draft-trash').textContent()).includes('ごみ箱（1件）'));
  await q.locator('.draft-trash').getByRole('button',{name:'元に戻す'}).click(); await q.waitForTimeout(200);
  k=await keys(q); assert(Object.values(k).filter(v=>v===otherRaw).length===1&&!Object.keys(k).some(x=>x.startsWith('slide-studio-draft-trash:')),'restored to a new key with the same content');
  assert(Object.keys(k).find(x=>k[x]===otherRaw).startsWith('slide-studio-draft-v2:'));
  await q.close();
  // (17) ごみ箱への書き込みが容量エラー → 削除しない
  q=await openWith(()=>{const o=Storage.prototype.setItem; Storage.prototype.setItem=function(k,v){ if(String(k).startsWith('slide-studio-draft-trash:')) throw new DOMException('quota','QuotaExceededError'); return o.call(this,k,v)}});
  await seed(q,[[OTHER,otherRaw]]); await delOther(q);
  await q.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('容量が不足しているため削除できませんでした'));
  assert.equal((await keys(q))[OTHER],otherRaw,'not deleted when the trash cannot be written'); await q.close();
  // (18) ごみ箱へ写した直後に別のタブが元キーへ新稿を書く(テスト用の割り込み)→ 元キーは新稿のまま残り、旧稿はごみ箱
  q=await openWith(()=>{const o=Storage.prototype.setItem; Storage.prototype.setItem=function(k,v){ const r=o.call(this,k,v);
    if(String(k).startsWith('slide-studio-draft-trash:')){ const orig=String(k).slice('slide-studio-draft-trash:'.length).replace(/:\d+$/,''); const d=JSON.parse(v); d.content.title_top='割り込みの新稿'; d.savedAt=Date.now(); o.call(this,orig,JSON.stringify(d)); } return r }});
  await seed(q,[[OTHER,otherRaw]]); await delOther(q);
  await q.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('別のタブで更新されたため残しました'));
  k=await keys(q); assert.equal(JSON.parse(k[OTHER]).content.title_top,'割り込みの新稿','newer draft written after the copy is not removed');
  assert.equal(Object.keys(k).filter(x=>x.startsWith('slide-studio-draft-trash:')).map(x=>k[x])[0],otherRaw,'older draft kept in the trash'); await q.close();
  // (19) 30 日超のごみ箱だけ、自タブの保存成功後に空になる(本体キーは古くても残る)
  q=await openWith();
  const oldV2=JSON.stringify(Object.assign(JSON.parse(otherRaw),{savedAt:Date.now()-40*86400000}));
  const oldTrash='slide-studio-draft-trash:slide-studio-draft-v2:x1:'+(Date.now()-31*86400000), newTrash='slide-studio-draft-trash:slide-studio-draft-v2:x2:'+(Date.now()-86400000);
  await seed(q,[['slide-studio-draft-v2:very-old',oldV2],[oldTrash,otherRaw],[newTrash,otherRaw]]);
  await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('[data-path="title_top"]').waitFor();
  await q.locator('[data-path="title_top"]').fill('ごみ箱の掃除'); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  k=await keys(q); assert.equal(k[oldTrash],undefined,'trash older than 30 days emptied'); assert.equal(k[newTrash],otherRaw,'recent trash kept');
  assert.equal(k['slide-studio-draft-v2:very-old'],oldV2,'drafts are never removed automatically'); await q.close();
  mark('final: trash — delete moves to trash and restores exactly, a failed trash write deletes nothing, a newer draft written mid-delete survives, only 30-day-old trash is emptied');
 }
 // (9) 本体の書き込みが容量エラー → 既存のキーは 1 件も減らず変わらない・「未保存」・JSON 保存・離脱確認、容量回復後の編集で保存
 {
  const ctx=await browser.newContext({viewport:{width:1440,height:1080},reducedMotion:'reduce',acceptDownloads:true});
  await ctx.addInitScript(()=>{const orig=Storage.prototype.setItem; Storage.prototype.setItem=function(k,v){ if(window.__failDraft!==false&&String(k).startsWith('slide-studio-draft-v2:')) throw new DOMException('quota','QuotaExceededError'); return orig.call(this,k,v)}});
  const q=await ctx.newPage(); q.setDefaultTimeout(15000); q.on('pageerror',e=>errors.push(e.message));
  await q.goto(base); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
  const sampleQ=(await (await fetch(base+'/api/templates')).json()).sample;
  await q.evaluate(s=>{const set=(k,v)=>Storage.prototype.setItem.call(localStorage,k,v); window.__failDraft=false;
    set('slide-studio-draft-v1',JSON.stringify({v:1,templateId:'01_minimal_white',activeSlide:0,content:Object.assign({},s,{title_top:'旧版'})}));
    set('slide-studio-draft-v1-recovered','{"broken":');
    for (let i=0;i<2;i++) set('slide-studio-draft-v2:old'+i,JSON.stringify({v:2,savedAt:Date.now()-10*86400000-i,templateId:'01_minimal_white',content:Object.assign({},s,{title_top:'古い'+i})}));
    window.__failDraft=true;},sampleQ);
  const snap=()=>q.evaluate(()=>Object.fromEntries(Object.keys(localStorage).filter(k=>k.startsWith('slide-studio-draft')).sort().map(k=>[k,localStorage.getItem(k)])));
  const before=await snap();
  await q.reload(); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
  await q.getByRole('button',{name:tname('01_minimal_white')+'を使う',exact:true}).click(); await q.locator('[data-path="title_top"]').waitFor();
  await q.locator('[data-path="title_top"]').fill('容量不足中'); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='未保存');
  await q.locator('#draft-quota').waitFor({state:'visible'});
  assert((await q.locator('#draft-quota').textContent()).includes('容量が不足しています'));
  assert.deepEqual(await snap(),before,'no existing draft key is removed or changed');
  const dl=q.waitForEvent('download'); await q.locator('#draft-quota-save').click(); await (await dl).saveAs(out+'/quota.json');
  assert.equal(JSON.parse(await fs.readFile(out+'/quota.json','utf8')).title_top,'容量不足中');
  await q.locator('#draft-quota-retry').click(); await q.waitForTimeout(300);
  assert(await q.locator('#draft-quota').isVisible(),'retry button stays until a write succeeds');
  // 未保存のまま別の下書きを開こうとすると拒否され、編集中の内容が残る
  await q.locator('[data-view="drafts"]').click(); await q.locator('.other-drafts').waitFor();
  await q.locator('.other-drafts').getByRole('button',{name:'この下書きを開く'}).first().click();
  await q.waitForFunction(()=>document.querySelector('#toasts').textContent.includes('未保存の変更があります'));
  assert(await q.locator('#draft-quota').isVisible()); assert(await q.locator('#view-drafts').isVisible(),'did not switch');
  await q.getByRole('button',{name:'編集を続ける'}).click(); await q.locator('[data-path="title_top"]').waitFor();
  assert.equal(await q.locator('[data-path="title_top"]').inputValue(),'容量不足中','unsaved content still on screen');
  assert.deepEqual(await snap(),before,'nothing written or removed');
  let dialogType=null; q.once('dialog',d=>{dialogType=d.type(); d.dismiss()});
  await q.close({runBeforeUnload:true}); await q.waitForTimeout(500);
  assert.equal(dialogType,'beforeunload','leaving with unsaved changes asks for confirmation'); assert(!q.isClosed());
  await q.evaluate(()=>{window.__failDraft=false});
  await q.locator('[data-path="title_top"]').fill('容量回復'); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  assert(await q.locator('#draft-quota').isHidden());
  const afterOk=await snap();
  for (const k of Object.keys(before)) assert.equal(afterOk[k],before[k],'kept: '+k);
  assert.equal(JSON.parse(afterOk[await q.evaluate(()=>document.querySelector('#save-status').dataset.draftKey)]).content.title_top,'容量回復');
  await ctx.close();
  mark('final: a failed draft write removes nothing, shows 未保存 with JSON save, confirms before leaving and saves once space is back');
 }
 // 試験的の説明は、選択中は設定パネルの説明文にも出る(別ページで行い、他の検査の scene キャッシュに影響させない)
 {
  const q=await context.newPage(); q.setDefaultTimeout(15000); q.on('pageerror',e=>errors.push(e.message));
  await q.goto(base); await q.waitForFunction(n=>document.querySelectorAll('.card').length===n, N);
  await q.getByRole('button',{name:tname('05_midnight_tech')+'を使う',exact:true}).click(); await q.locator('#design-panel').waitFor();
  // 選択中は設定パネルの説明文にも試験的の説明が出る
  await q.locator('[data-design-animation="presenter"]').click(); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  assert((await q.locator('#design-anim-help').textContent()).includes('試験的：PowerPoint 実機での表示を検証中です'));
  await q.locator('[data-design-variant="alt1"]').click(); await q.waitForFunction(()=>document.querySelector('[data-design-variant="alt1"]').getAttribute('aria-checked')==='true'&&document.querySelector('#save-status').textContent==='保存済み');
  assert(await q.locator('#design-variant-help').isVisible()); assert.equal(await q.locator('#design-variant-help').textContent(),'試験的：配色は最終調整中です');
  await q.locator('#design-reset').click(); await q.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  assert(await q.locator('#design-variant-help').isHidden()); assert(!(await q.locator('#design-anim-help').textContent()).includes('試験的'));
  assert((await q.locator('.design-foot-note').textContent()).includes('標準・発表向けは試験的'));
  await q.close();
  mark('selected experimental options are explained in the panel; the footer note matches');
 }
 assert.deepEqual(errors,[]); mark('no JavaScript runtime errors');
 await fs.writeFile(out+'/browser-results.json',JSON.stringify({passed:marks,errors},null,2));
 } finally { await browser.close(); }
})().catch(e=>{console.error(e);process.exitCode=1});
