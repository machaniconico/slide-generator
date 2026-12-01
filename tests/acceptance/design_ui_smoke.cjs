// M3 smoke(Playwright)。unittest には含めない。
// 実行: SLIDE_APP_URL=http://127.0.0.1:8765 node tests/acceptance/design_ui_smoke.cjs
// 発表モード DOM は SPEC §9 L: #present-stage(data-slide / data-transition / data-mode / data-design)、
// #present-viewport、#present-counter、#present-prev / #present-next / #present-exit、登場対象は [data-anim="<グループ番号>"]。
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const base = process.env.SLIDE_APP_URL || 'http://127.0.0.1:8765';
const STAGE = '#present-stage', VIEW = '#present-viewport', ANIM = '#present-viewport [data-anim]';

(async () => {
 const out = await fs.mkdtemp(path.join(os.tmpdir(), 'design-ui-check-'));
 console.log('Browser artifacts: ' + out);
 const browser = await chromium.launch({headless:true,env:process.env});
 const newPage = async (reducedMotion) => {
  const ctx = await browser.newContext({viewport:{width:1440,height:1080},reducedMotion});
  const pg = await ctx.newPage(); pg.setDefaultTimeout(15000); return pg;
 };
 const page = await newPage('no-preference');
 const errors=[]; page.on('pageerror',e=>errors.push(e.message));
 const marks=[]; const mark=x=>{marks.push(x);console.log('PASS '+x)};
 const ready=pg=>pg.waitForFunction(()=>document.querySelectorAll('.card').length>=10);
 const openEditor=async(pg,n=0)=>{await ready(pg); await pg.locator('.card').nth(n).click(); await pg.locator('[data-path="title_top"]').waitFor();};
 const setChecked=async(pg,sel)=>{await pg.locator(sel).click(); await pg.waitForFunction(s=>document.querySelector(s).getAttribute('aria-checked')==='true',sel);};
 const exportContent=async(pg)=>{
  const req=pg.waitForRequest(r=>r.url().includes('/api/generate')&&r.method()==='POST');
  await pg.locator('#export-pptx').click();
  return JSON.parse((await req).postData()).content;
 };
 const canvasSig=pg=>pg.locator('#canvas').evaluate(e=>e.innerHTML.length+':'+e.innerHTML.slice(0,4000));
 const attr=(pg,a)=>pg.locator(STAGE).getAttribute(a);
 const counter=async pg=>{const t=(await pg.locator('#present-counter').innerText()); const m=t.match(/(\d+)\s*\/\s*(\d+)/); assert(m,'n / N 表示が無い: '+t); return [+m[1],+m[2]];};
 const waitSlide=(pg,i)=>pg.waitForFunction(([s,i])=>document.querySelector(s).getAttribute('data-slide')===String(i),[STAGE,i]);
 const opacities=pg=>pg.locator(ANIM).evaluateAll(els=>els.map(e=>+getComputedStyle(e).opacity));
 const shown=async pg=>(await opacities(pg)).filter(o=>o>0.99).length;
 const startPresent=async pg=>{await pg.locator('#present-start').click(); await pg.locator(STAGE).waitFor({state:'visible'});};
 const exitPresent=async pg=>{await pg.keyboard.press('Escape'); await pg.locator(STAGE).waitFor({state:'hidden'});};
 const next=async(pg,n=1)=>{for(let i=0;i<n;i++) await pg.keyboard.press('ArrowRight');};
 try {
  await page.goto(base); await openEditor(page,0);
  assert(await page.locator('#design-panel').isVisible());
  assert.equal(await page.locator('[data-design-variant]').count(),4);
  assert.equal(await page.locator('[data-design-density]').count(),3);
  assert.equal(await page.locator('[data-design-animation]').count(),4);
  mark('design panel controls (4 variants / 3 densities / 4 animations)');

  // alt1 -> /scene?variant=alt1 が飛び canvas が変わる
  const before=await canvasSig(page);
  const sceneReq=page.waitForRequest(r=>/\/scene\?/.test(r.url())&&r.url().includes('variant=alt1'));
  await page.locator('[data-design-variant="alt1"]').click(); await sceneReq;
  await page.waitForFunction(b=>{const e=document.querySelector('#canvas');return e.innerHTML.length+':'+e.innerHTML.slice(0,4000)!==b},before);
  assert.equal(await page.locator('[data-design-variant="alt1"]').getAttribute('aria-checked'),'true');
  mark('alt1 requests scene and changes canvas');

  // J M3-a: alt1 成功後に alt2 の scene が 400 -> alt1 のまま、書き出しの design は {variant:alt1}
  await page.route('**/scene?*variant=alt2*',r=>r.fulfill({status:400,contentType:'application/json',body:JSON.stringify({error:'x',details:[{path:'design.variant',message:'x'}]})}));
  await page.locator('[data-design-variant="alt2"]').click();
  await page.waitForTimeout(800);
  assert.equal(await page.locator('[data-design-variant="alt1"]').getAttribute('aria-checked'),'true');
  assert.notEqual(await page.locator('[data-design-variant="alt2"]').getAttribute('aria-checked'),'true');
  let c=await exportContent(page); assert.deepEqual(c.design,{variant:'alt1'});
  await page.unroute('**/scene?*variant=alt2*');
  mark('failed scene keeps previous selection (alt1) and export design');

  // J M3-b: alt3 の scene を 1500ms 遅延、直後に発表開始 -> data-design の variant が alt3
  await page.route('**/scene?*variant=alt3*',async r=>{await new Promise(x=>setTimeout(x,1500)); await r.continue();});
  await page.locator('[data-design-variant="alt3"]').click();
  await page.locator('#present-start').click();
  await page.locator(STAGE).waitFor({state:'visible'});
  assert.equal(JSON.parse(await attr(page,'data-design')).variant,'alt3');
  await exitPresent(page); await page.unroute('**/scene?*variant=alt3*');
  mark('present started right after click shows the newly selected variant');

  // accent
  await setChecked(page,'[data-design-variant="alt1"]');
  await page.locator('#design-accent').fill('#ffd400'); await page.locator('#design-accent').dispatchEvent('change');
  await page.waitForFunction(()=>{const e=document.querySelector('#design-adjusted');return e&&e.offsetParent!==null&&/読みやすさのため #[0-9A-Fa-f]{6} に調整しました/.test(e.textContent)});
  mark('adjusted notice shown for #ffd400');
  c=await exportContent(page); assert.deepEqual(c.design,{variant:'alt1',accent:'#FFD400'}); mark('export content.design = {variant, accent} only');
  await page.locator('#design-reset').click();
  await page.waitForFunction(()=>document.querySelector('[data-design-variant="default"]').getAttribute('aria-checked')==='true');
  c=await exportContent(page); assert(!('design' in c),'design キーが残っている'); mark('reset removes design key');

  // N: compact の scene の recommended.card_desc を 23 に書き換え -> 「目安23文字」、「目安19文字」0 件
  await page.route('**/scene?*density=compact*',async r=>{
   const resp=await r.fetch(); const j=await resp.json(); j.recommended=Object.assign({},j.recommended,{card_desc:23});
   await r.fulfill({response:resp,body:JSON.stringify(j),contentType:'application/json'});
  });
  await page.locator('[data-design-density="compact"]').click();
  await page.locator('.rail-btn').nth(5).click();
  await page.getByText('目安23文字').first().waitFor();
  assert.equal(await page.getByText('目安19文字').count(),0);
  await page.unroute('**/scene?*density=compact*');
  await page.locator('#design-reset').click();
  mark('recommended lengths come from the scene response');

  // 旧 localStorage 下書き(design 無し)と design 選択後の再読込
  const sample=await page.evaluate(()=>fetch('/api/templates').then(r=>r.json()).then(j=>j.sample));
  await page.evaluate(s=>localStorage.setItem('slide-studio-draft-v1',JSON.stringify({v:1,templateId:'01_minimal_white',content:s,activeSlide:0})),sample);
  await page.reload(); await ready(page);
  await page.locator('[data-view="drafts"]').click(); await page.getByRole('button',{name:'編集を続ける'}).click();
  await page.locator('[data-path="title_top"]').waitFor();
  assert.equal(await page.locator('[data-design-variant="default"]').getAttribute('aria-checked'),'true');
  mark('legacy draft without design restores');
  await setChecked(page,'[data-design-variant="alt2"]');
  await page.waitForFunction(()=>document.querySelector('#save-status').textContent==='保存済み');
  const sceneAgain=page.waitForRequest(r=>/\/scene\?/.test(r.url())&&r.url().includes('variant=alt2'));
  await page.reload(); await ready(page);
  await page.locator('[data-view="drafts"]').click(); await page.getByRole('button',{name:'編集を続ける'}).click();
  await page.locator('[data-path="title_top"]').waitFor(); await sceneAgain;
  assert.equal(await page.locator('[data-design-variant="alt2"]').getAttribute('aria-checked'),'true');
  assert((await page.locator('#canvas').innerHTML()).length>100);
  mark('design selection and preview survive reload');
  await page.locator('#design-reset').click();

  // §7/§9 M: 切替種別(data-transition)
  await setChecked(page,'[data-design-animation="subtle"]');
  await startPresent(page); await next(page);
  await waitSlide(page,1); assert.equal(await attr(page,'data-transition'),'fade');
  await next(page); await waitSlide(page,2); assert.equal(await attr(page,'data-transition'),'fade');
  await exitPresent(page);
  await setChecked(page,'[data-design-animation="none"]');
  await startPresent(page); await next(page); await waitSlide(page,1);
  assert.equal(await attr(page,'data-transition'),'none');
  await next(page); await waitSlide(page,2);                                 // none: → 1 回で 1 枚進む
  await exitPresent(page);
  mark('subtle -> fade, none -> none (one press per slide)');

  // presenter: 1 スライド目 → で 2 枚目、index 1 で → ごとに表示要素が増え、グループ数+1 回で次、index 2 は push-up
  await setChecked(page,'[data-design-animation="presenter"]');
  await startPresent(page);
  let [n,N]=await counter(page); assert.equal(n,1); assert(N>=10);
  await next(page); await waitSlide(page,1);
  assert.equal(await shown(page),0,'index 1 到着時は登場要素が未表示');
  let prev=0;
  for(let g=1;g<=3;g++){
   await next(page);
   await page.waitForFunction(([sel,p])=>[...document.querySelectorAll(sel)].filter(e=>+getComputedStyle(e).opacity>0.99).length>p,[ANIM,prev]);
   const now=await shown(page); assert(now>prev,'→ ごとに表示要素が増える'); prev=now;
   assert.equal(await attr(page,'data-slide'),'1','グループ途中は同じスライド');
  }
  assert.equal(prev,(await opacities(page)).length,'全グループ表示後は全要素が見える');
  await next(page); await waitSlide(page,2);
  assert.equal(await attr(page,'data-transition'),'push-up');
  await page.keyboard.press('ArrowLeft'); await waitSlide(page,1);
  assert.equal(await shown(page),(await opacities(page)).length,'戻る時は登場済みで表示');
  await page.keyboard.press('End'); assert.equal((await counter(page))[0],N);
  await page.keyboard.press('Home'); assert.equal((await counter(page))[0],1);
  await exitPresent(page);
  await page.locator('#view-editor:not(.hidden)').waitFor(); assert(await page.locator('[data-path="title_top"]').isVisible());
  mark('presenter: click-per-group, push-up on divider, back, Home/End, Esc returns to editor');

  // standard: index 1 に入った直後は最終グループ opacity < 1、キー入力なしで 2500ms 以内に全て 1、data-slide は 1 のまま
  await setChecked(page,'[data-design-animation="standard"]');
  await startPresent(page); await next(page); await waitSlide(page,1);
  const lastOp=await page.locator('#present-viewport [data-anim="2"]').first().evaluate(e=>+getComputedStyle(e).opacity);
  assert(lastOp<1,'最終グループは入場直後は未登場');
  await page.waitForFunction(sel=>{const o=[...document.querySelectorAll(sel)].map(e=>+getComputedStyle(e).opacity);return o.length>0&&o.every(x=>x>0.99)},ANIM,{timeout:2500});
  assert.equal(await attr(page,'data-slide'),'1');
  [n,N]=await counter(page); assert.equal(n,2);
  await page.keyboard.press('End'); assert.equal((await counter(page))[0],N);
  await page.keyboard.press('Home'); assert.equal((await counter(page))[0],1);
  await exitPresent(page);
  mark('standard: auto-reveal within 2500ms without key input');

  // §10 追補: 発表モードの操作(Space / PageDown / PageUp / クリック / ボタン)
  await setChecked(page,'[data-design-animation="none"]');
  await startPresent(page);
  await page.keyboard.press('Space'); await waitSlide(page,1);
  await page.keyboard.press('PageDown'); await waitSlide(page,2);
  await page.keyboard.press('PageUp'); await waitSlide(page,1);
  await page.locator(VIEW).click(); await waitSlide(page,2);
  await page.locator('#present-prev').click(); await waitSlide(page,1);
  await page.locator('#present-next').click(); await waitSlide(page,2);
  await page.locator('#present-exit').click(); await page.locator(STAGE).waitFor({state:'hidden'});
  await page.locator('#view-editor:not(.hidden)').waitFor();
  mark('present controls: Space / PageDown / PageUp / click / prev / next / exit button');

  // §10 追補: #anim-play(編集画面で現在スライドの登場を再生)
  await setChecked(page,'[data-design-animation="standard"]');
  await page.locator('.rail-btn').nth(1).click();
  const animSel='#canvas [data-anim]';
  await page.waitForFunction(sel=>document.querySelectorAll(sel).length>0,animSel);
  await page.evaluate(sel=>{window.__minOp=1;window.__sampler=setInterval(()=>{document.querySelectorAll(sel).forEach(e=>{window.__minOp=Math.min(window.__minOp,+getComputedStyle(e).opacity)})},20)},animSel);
  await page.locator('#anim-play').click();
  await page.waitForFunction(()=>window.__minOp<1,null,{timeout:4000});
  await page.waitForFunction(sel=>{const o=[...document.querySelectorAll(sel)].map(e=>+getComputedStyle(e).opacity);return o.length>0&&o.every(x=>x>0.99)},animSel,{timeout:5000});
  await page.evaluate(()=>clearInterval(window.__sampler));
  mark('#anim-play replays the reveal (opacity dips below 1 then returns to 1)');

  // Fullscreen API が使えない -> overlay、矩形 = ビューポート、Esc で閉じる
  await page.evaluate(()=>{Element.prototype.requestFullscreen=undefined; document.documentElement.requestFullscreen=undefined;});
  await startPresent(page);
  assert.equal(await attr(page,'data-mode'),'overlay');
  const box=await page.locator(STAGE).boundingBox(), vp=page.viewportSize();
  assert(Math.abs(box.x)<=1&&Math.abs(box.y)<=1&&Math.abs(box.width-vp.width)<=1&&Math.abs(box.height-vp.height)<=1,'overlay がビューポートいっぱいでない');
  await exitPresent(page);
  mark('overlay fallback fills the viewport and closes with Esc');

  assert.deepEqual(errors,[]);

  // prefers-reduced-motion: presenter でも index 2 は fade
  const rp=await newPage('reduce'); const rerrors=[]; rp.on('pageerror',e=>rerrors.push(e.message));
  await rp.goto(base); await openEditor(rp,0);
  await setChecked(rp,'[data-design-animation="presenter"]');
  await startPresent(rp); await next(rp); await waitSlide(rp,1);
  await next(rp,4); await waitSlide(rp,2);
  assert.equal(await attr(rp,'data-transition'),'fade');
  await exitPresent(rp); assert.deepEqual(rerrors,[]);
  mark('reduced motion: push is replaced by fade');

  mark('no JavaScript runtime errors');
  await fs.writeFile(out+'/design-results.json',JSON.stringify({passed:marks,errors},null,2));
 } finally { await browser.close(); }
})().catch(e=>{console.error(e);process.exitCode=1});
