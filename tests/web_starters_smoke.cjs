// Integration checks: purpose starters, safe replacement and live input guidance.
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
// テンプレート件数は catalog.json から導く(固定値を持たない)
const CATALOG = JSON.parse(require('node:fs').readFileSync(path.join(__dirname, '..', 'templates', 'catalog.json'), 'utf8'));
const N = CATALOG.length;
const base = process.env.SLIDE_APP_URL || 'http://127.0.0.1:8765';

(async () => {
  const out = await fs.mkdtemp(path.join(os.tmpdir(), 'slide-starters-check-'));
  console.log('Browser artifacts: ' + out);
  const browser = await chromium.launch({ headless: true });
  const context = await browser.newContext({ viewport: { width: 1440, height: 1080 }, reducedMotion: 'reduce' });
  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  const errors = [], passed = [];
  page.on('pageerror', e => errors.push(e.message));
  const mark = label => { passed.push(label); console.log('PASS ' + label); };
  const input = field => page.locator('[data-path="' + field + '"]');
  const dialog = page.locator('#starter-dialog');
  const apply = () => dialog.getByRole('button', { name: 'この内容で始める', exact: true }).click();
  const ready = () => page.waitForFunction(() => document.querySelectorAll('.starter-card').length === 7);
  const saved = async () => {
    await page.waitForFunction(() => document.querySelector('#save-status').textContent === '保存済み');
    // 下書きはタブごとの v2 キー。保存日時が最新の物を読む
    return page.evaluate(() => Object.keys(localStorage).filter(k => k.startsWith('slide-studio-draft-v2:')).map(k => JSON.parse(localStorage.getItem(k))).sort((a, b) => b.savedAt - a.savedAt)[0] || null);
  };
  const gallery = async () => {
    await page.locator('[data-view="gallery"]').click();
    await page.locator('#cards').waitFor();
  };
  const open = async index => {
    await gallery();
    await page.locator('.starter-card').nth(index).click();
    await dialog.waitFor();
  };
  try {
    await page.goto(base);
    await ready();
    assert.equal(await page.locator('.card').count(), N);
    await page.screenshot({ path: out + '/gallery.png', fullPage: true });
    await page.locator('.starter-card').first().click();
    assert((await dialog.textContent()).includes('記入例'));
    await page.keyboard.press('Escape');
    assert.equal(await dialog.isVisible(), false);
    assert.equal(await page.evaluate(() => Object.keys(localStorage).filter(k => k.startsWith('slide-studio-draft')).length), 0);
    assert(await page.locator('.starter-card').first().evaluate(el => el === document.activeElement));
    mark('seven starters coexist with all designs; Escape preserves pristine state and returns focus');

    await page.locator('.starter-card').first().click();
    await dialog.locator('input').first().fill('改善提案');
    await apply();
    await input('title_top').waitFor();
    assert.equal(await page.evaluate(() => document.activeElement.id), 'editor-title');
    assert.equal(await input('title_top').inputValue(), '改善提案');
    let draft = await saved();
    assert.equal(draft.templateId, '02_corporate_navy');
    assert.equal(draft.purposeId, 'proposal');
    assert.equal(draft.v, 2);
    assert((await page.locator('#canvas').textContent()).includes('改善提案'));
    await page.reload();
    await ready();
    await page.locator('[data-view="drafts"]').click();
    await page.getByRole('button', { name: '編集を続ける', exact: true }).click();
    await input('title_top').waitFor();
    assert.equal(await input('title_top').inputValue(), '改善提案');
    mark('starter applies custom cover, recommended design and additive v1 metadata; reload restores it');

    const original = structuredClone((await saved()).content);
    await open(1);
    assert((await dialog.textContent()).includes('置き換'));
    await dialog.getByRole('button', { name: 'キャンセル', exact: true }).click();
    assert.deepEqual((await saved()).content, original);
    await open(1);
    await apply();
    await input('title_top').waitFor();
    draft = await saved();
    assert.equal(draft.templateId, '02_corporate_navy');
    assert.equal(draft.purposeId, 'report');
    await page.getByRole('button', { name: '前の内容に戻す', exact: true }).click();
    assert.deepEqual((await saved()).content, original);
    assert.equal((await saved()).purposeId, 'proposal');
    mark('replacement can be cancelled; one-step undo restores the full prior draft');

    await open(2);
    await apply();
    await input('title_top').waitFor();
    await input('title_top').fill('学習会');
    assert.equal(await page.getByRole('button', { name: '前の内容に戻す', exact: true }).isVisible(), false);
    await gallery();
    await page.locator('.card').last().click();
    await input('title_top').waitFor();
    draft = await saved();
    assert.equal(draft.content.title_top, '学習会');
    assert.equal(draft.templateId, CATALOG[N - 1].id);
    mark('editing expires undo; changing design preserves edited starter content');

    const quality = page.locator('#quality-panel');
    await input('subtitle').fill('   ');
    assert.equal(await input('subtitle').getAttribute('aria-invalid'), 'false');
    if (!(await quality.evaluate(el => el.open))) await quality.locator('summary').click();
    // The shared subtitle appears on four pages but must be counted once.
    assert.equal(await quality.locator('li').count(), 1);
    await quality.getByRole('button').first().click();
    assert.equal(await page.evaluate(() => document.activeElement.dataset.path), 'subtitle');
    await input('subtitle').fill('学んだ内容を実践につなげる');
    await page.locator('.rail-btn').nth(5).click();
    await input('sections.1.slides.0.cards.0.0').fill('とても長いカード見出し');
    assert.equal(await input('sections.1.slides.0.cards.0.0').getAttribute('aria-invalid'), 'false');
    assert((await quality.textContent()).includes('確認'));
    await page.locator('.rail-btn').first().click();
    await input('title_top').fill('長すぎる表紙タイトル');
    assert((await quality.textContent()).includes('要修正'));
    await page.locator('#export-pptx').click();
    assert(await page.locator('#validation-summary').isVisible());
    await input('title_top').fill('学習会');
    const downloadWait = page.waitForEvent('download');
    await page.locator('#export-pptx').click();
    const download = await downloadWait;
    await download.saveAs(out + '/starter-generated.pptx');
    mark('blank/shared fields deduplicate; guidance links focus fields; warnings allow export and errors block');

    for (const width of [1440, 768, 375]) {
      await page.setViewportSize({ width, height: 900 });
      assert(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'editor width ' + width);
      await page.screenshot({ path: out + '/editor-' + width + '.png', fullPage: true });
      await open(0);
      assert(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'dialog width ' + width);
      assert(await dialog.evaluate(el => el.scrollWidth <= el.clientWidth + 1));
      await page.screenshot({ path: out + '/dialog-' + width + '.png' });
      await page.keyboard.press('Escape');
      assert(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'gallery width ' + width);
      await page.screenshot({ path: out + '/gallery-' + width + '.png', fullPage: true });
      await page.locator('.card').last().click();
      await input('title_top').waitFor();
    }
    mark('gallery, editor, quality panel and starter dialog fit 1440, 768 and 375 pixels');

    await page.setViewportSize({ width: 1440, height: 1080 });
    const beforeCancel = structuredClone((await saved()).content);
    let release;
    const gate = new Promise(resolve => { release = resolve; });
    let intercepted;
    const hit = new Promise(resolve => { intercepted = resolve; });
    await page.route('**/api/validate', async route => { intercepted(); await gate; await route.continue(); });
    await open(1);
    await apply();
    await hit;
    await page.keyboard.press('Escape');
    release();
    await page.unrouteAll({ behavior: 'wait' });
    assert.equal(await dialog.isVisible(), false);
    assert.deepEqual((await saved()).content, beforeCancel);
    mark('cancelling while validation is in flight cannot replace the draft afterward');

    // An older cancelled request must not re-enable controls for a newer request.
    let releaseOld, releaseNew, hitOld, hitNew;
    const oldGate = new Promise(resolve => { releaseOld = resolve; });
    const newGate = new Promise(resolve => { releaseNew = resolve; });
    const oldHit = new Promise(resolve => { hitOld = resolve; });
    const newHit = new Promise(resolve => { hitNew = resolve; });
    let requests = 0;
    await page.route('**/api/validate', async route => {
      if (++requests === 1) { hitOld(); await oldGate; }
      else { hitNew(); await newGate; }
      await route.continue();
    });
    await open(0);
    await apply();
    await oldHit;
    assert(await dialog.locator('input').first().isDisabled());
    await page.keyboard.press('Escape');
    await open(1);
    await apply();
    await newHit;
    const oldResponse = page.waitForResponse('**/api/validate');
    releaseOld();
    await (await oldResponse).finished();
    await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
    assert(await dialog.locator('#starter-apply').isDisabled());
    assert(await dialog.locator('input').first().isDisabled());
    releaseNew();
    await page.unrouteAll({ behavior: 'wait' });
    await input('title_top').waitFor();
    assert.equal((await saved()).purposeId, 'report');
    mark('older responses cannot unlock a newer apply; title fields cannot change while applying');

    // Importing regular content clears the previous purpose and pending undo.
    const imported = structuredClone((await saved()).content);
    imported.title_top = '取込確認';
    await page.locator('#import-file').setInputFiles({
      name: 'ordinary.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(imported)),
    });
    await page.waitForFunction(() => document.querySelector('[data-path="title_top"]').value === '取込確認');
    draft = await saved();
    assert.equal(draft.purposeId, undefined);
    assert.equal(await page.locator('#undo-bar').isVisible(), false);
    mark('JSON import clears stale purpose metadata and undo');

    const isolated = await browser.newContext();
    const fallback = await isolated.newPage();
    await fallback.route('**/static/starters.json', route => route.abort());
    await fallback.goto(base);
    await fallback.locator('.card').first().waitFor();
    assert.equal(await fallback.locator('.card').count(), N);
    await fallback.locator('.card').first().click();
    await fallback.locator('[data-path="title_top"]').waitFor();
    await isolated.close();
    mark('starter asset failure leaves the original gallery and editor usable');

    assert.deepEqual(errors, []);
    await fs.writeFile(out + '/results.json', JSON.stringify({ passed, errors }, null, 2));
    mark('no browser runtime errors');
  } finally {
    await browser.close();
  }
})().catch(error => { console.error(error); process.exitCode = 1; });
