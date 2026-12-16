import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// Three #1940 follow-ups on where the caret goes: the column a run of ArrowUp/ArrowDown keeps across paragraphs, the
// place an undone Enter puts the caret back, and the list number a hover handle covered.

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string) => `<w:p>${run(text)}</w:p>`;
const item = (text: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run(text)}</w:p>`;

/** A package whose body is `body`, with a styles part and one decimal list (numId 1) hanging its number 360 twips. */
function docx(body: string, levelRunProperties = ''): Uint8Array {
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + type('document', 'document.main') + type('styles', 'styles') + type('numbering', 'numbering')
      + type('footnotes', 'footnotes') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + rel('rStyles', 'styles', 'styles.xml') + rel('rNumbering', 'numbering', 'numbering.xml')
      + rel('rNotes', 'footnotes', 'footnotes.xml') + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}`
      + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
      + '</w:body></w:document>',
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>`
      + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>',
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
      + '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
      + (levelRunProperties ? `<w:rPr>${levelRunProperties}</w:rPr>` : '') + '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${run(' The note.')}</w:p></w:footnote></w:footnotes>`,
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

async function open(page: Page, body: string, options: Record<string, unknown> = {}, levelRunProperties = '') {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, options }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { ...options, onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
  }, { bytes: Array.from(docx(body, levelRunProperties)), options });
}

const tick = (page: Page) => page.evaluate(() => new Promise((done) => setTimeout(done, 0)));

/** Focus block `index` with the caret `offset` characters into its first text node. */
async function caretIn(page: Page, index: number, offset: number) {
  await page.evaluate(({ index, offset }) => {
    const el: HTMLElement = (window as any).blocks()[index];
    el.focus();
    const range = document.createRange();
    range.setStart(document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!, offset);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { index, offset });
  await tick(page);
}

/** The caret's x, and the index of the block it is in. */
const caretAt = (page: Page) => page.evaluate(() => {
  const sel = window.getSelection()!;
  const rect = sel.getRangeAt(0).getClientRects()[0] ?? sel.getRangeAt(0).getBoundingClientRect();
  const block = (sel.focusNode as Node).parentElement!.closest('[data-anchor]');
  return { x: Math.round(rect.left), block: (window as any).blocks().indexOf(block) };
});

/** The saved body paragraphs' text, after the focus leaves the editor; and the edits it reported refused. */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate((W) => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const ids = Object.keys(session.project().anchorIndex).filter((anchor) => /^(p|li):body:/.test(anchor));
      const paragraphs = ids.map((id) => Array.from(
        new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').getElementsByTagNameNS(W, 't'),
        (t) => t.textContent).join(''));
      return { paragraphs, failures: w.failures.length };
    } finally {
      session.close();
    }
  }, W_NS);
}

/** The first body paragraph as saved: `[n]` a note citation, `-[…]` deleted text, `+[…]` inserted text. */
async function marked(page: Page): Promise<string> {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate((W) => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(session.project().anchorIndex).find((anchor) => /^p:body:/.test(anchor))!;
      const walk = (el: Element): string => Array.from(el.children).map((c) => c.namespaceURI !== W ? ''
        : c.localName === 't' || c.localName === 'delText' ? c.textContent ?? ''
        : c.localName === 'footnoteReference' ? `[${c.getAttributeNS(W, 'id')}]`
        : c.localName === 'del' ? `-[${walk(c)}]` : c.localName === 'ins' ? `+[${walk(c)}]`
        : c.localName === 'pPr' || c.localName === 'rPr' ? '' : walk(c)).join('');
      return walk(new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').documentElement);
    } finally {
      session.close();
    }
  }, W_NS);
}

/** Focus block `index` with the caret at the start of the text node holding `text`. */
async function caretAtStartOf(page: Page, index: number, text: string) {
  await page.evaluate(({ index, text }) => {
    const el: HTMLElement = (window as any).blocks()[index];
    el.focus();
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    let node = walker.nextNode();
    while (node && !(node.textContent ?? '').includes(text)) node = walker.nextNode();
    const range = document.createRange();
    range.setStart(node!, (node!.textContent ?? '').indexOf(text));
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { index, text });
  await tick(page);
}

const REV = 'w:author="Counsel A" w:date="2026-05-01T09:00:00Z"';
const citation = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
const deletion = `<w:del w:id="9" ${REV}><w:r><w:delText xml:space="preserve">gone</w:delText></w:r></w:del>`;

const long = 'The quick brown fox jumps over the lazy dog near the riverbank.';
const column = 'The quick brown fox jumps over'.length;

for (const key of ['ArrowDown', 'ArrowUp'] as const) {
  test(`${key} across a short paragraph comes back to the column it started at`, async ({ page }) => {
    // Over a paragraph shorter than the caret's column, the next step went on from that paragraph's end, not from the
    // column the steps started at, as Word keeps it.
    await open(page, p(long) + p('Hi') + p(long));
    const [first, last] = key === 'ArrowDown' ? [0, 2] : [2, 0];
    await caretIn(page, first, column);
    const start = await caretAt(page);
    await page.keyboard.press(key);
    await tick(page);
    const over = await caretAt(page);
    await page.keyboard.press(key);
    await tick(page);
    const end = await caretAt(page);
    expect(over.block).toBe(1);
    expect(over.x).toBeLessThan(start.x - 50);    // the short paragraph's end, left of the column
    expect(end.block).toBe(last);
    expect(Math.abs(end.x - start.x)).toBeLessThanOrEqual(8);
  });
}

test('a click between two ArrowDown steps starts a new column', async ({ page }) => {
  // A click ends the run, even one that puts the caret back where the last step left it: right of "Hi", at its end.
  await open(page, p(long) + p('Hi') + p(long));
  await caretIn(page, 0, column);
  await page.keyboard.press('ArrowDown');
  await tick(page);
  const left = await caretAt(page);
  const y = await page.evaluate(() => { const r = (window as any).blocks()[1].getBoundingClientRect(); return r.top + r.height / 2; });
  await page.mouse.click(left.x + 40, y);
  await tick(page);
  const moved = await caretAt(page);
  expect(moved).toEqual(left);
  await page.keyboard.press('ArrowDown');
  await tick(page);
  const end = await caretAt(page);
  expect(end.block).toBe(2);
  expect(Math.abs(end.x - moved.x)).toBeLessThanOrEqual(8);
});

test('a zoom between two ArrowDown steps starts a new column', async ({ page }) => {
  // The column is a place on the screen: once the page is laid out anew, the caret's own place is the one to go on from.
  await open(page, p(long) + p('Hi') + p(long));
  await caretIn(page, 0, column);
  await page.keyboard.press('ArrowDown');
  await tick(page);
  await page.evaluate(() => (window as any).editor.setZoom(1.6));
  await tick(page);
  const moved = await caretAt(page);
  await page.keyboard.press('ArrowDown');
  await tick(page);
  const end = await caretAt(page);
  expect(end.block).toBe(2);
  expect(Math.abs(end.x - moved.x)).toBeLessThanOrEqual(8);
});

for (const key of ['ArrowDown', 'ArrowUp'] as const) {
  test(`${key} through a paragraph whose ${key === 'ArrowDown' ? 'last' : 'first'} line is short keeps the column`, async ({ page }) => {
    // The browser's own step between the lines of one paragraph moved the caret off the point the run had left it at,
    // so the step out of that paragraph started from the short line's end.
    const middle = key === 'ArrowDown' ? `<w:p>${run(long)}<w:r><w:br/></w:r>${run('ab')}</w:p>` : `<w:p>${run('ab')}<w:r><w:br/></w:r>${run(long)}</w:p>`;
    await open(page, p(long) + middle + p(long));
    await caretIn(page, key === 'ArrowDown' ? 0 : 2, column);
    const start = await caretAt(page);
    for (let i = 0; i < 2; i++) { await page.keyboard.press(key); await tick(page); }
    const short = await caretAt(page);
    await page.keyboard.press(key);
    await tick(page);
    const end = await caretAt(page);
    expect(short.block).toBe(1);
    expect(short.x).toBeLessThan(start.x - 50);    // the short line's end, left of the column
    expect(end.block).toBe(key === 'ArrowDown' ? 2 : 0);
    expect(Math.abs(end.x - start.x)).toBeLessThanOrEqual(8);
  });
}

test('a host moving the caret after cancelling ArrowDown starts a new column', async ({ page }) => {
  await open(page, `<w:p>${run(long)}<w:r><w:br/></w:r>${run('ab')}</w:p>` + p(long));
  await caretIn(page, 0, column);
  const start = await caretAt(page);
  // The host sees the key after the editor has prepared for a native step within the paragraph.
  await page.evaluate(() => window.addEventListener('keydown', e => e.preventDefault(), { once: true }));
  await page.keyboard.press('ArrowDown');
  await tick(page);
  expect(await caretAt(page)).toEqual(start);
  await page.evaluate(() => {
    const walker = document.createTreeWalker((window as any).blocks()[0], NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      if (walker.currentNode.textContent === 'ab') return window.getSelection()!.collapse(walker.currentNode, 1);
    }
    throw new Error('Missing second line');
  });
  await tick(page);
  const moved = await caretAt(page);
  expect(moved.x).toBeLessThan(start.x - 50);
  await page.keyboard.press('ArrowDown');
  await tick(page);
  const end = await caretAt(page);
  expect(end.block).toBe(1);
  expect(Math.abs(end.x - moved.x)).toBeLessThanOrEqual(8);
});

test('a host moving the caret after the browser\'s own step starts a new column', async ({ page }) => {
  // The point the browser's step lands at becomes the run's place; a selection the host makes after it ends the run.
  await open(page, p(long) + `<w:p>${run(long)}<w:r><w:br/></w:r>${run('ab')}</w:p>` + p(long));
  await caretIn(page, 0, column);
  for (let i = 0; i < 2; i++) { await page.keyboard.press('ArrowDown'); await tick(page); }    // onto the short line
  await page.evaluate(() => {
    const el: HTMLElement = (window as any).blocks()[1];
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    let last: Node | null = null;
    for (let n = walker.nextNode(); n; n = walker.nextNode()) if ((n.textContent ?? '').includes('ab')) last = n;
    const range = document.createRange();
    range.setStart(last!, (last!.textContent ?? '').indexOf('ab') + 1);    // between "a" and "b"
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await tick(page);
  const moved = await caretAt(page);
  await page.keyboard.press('ArrowDown');
  await tick(page);
  const end = await caretAt(page);
  expect(end.block).toBe(2);
  expect(Math.abs(end.x - moved.x)).toBeLessThanOrEqual(8);
});

test('typing between two ArrowDown steps starts a new column', async ({ page }) => {
  // Control: a key that is no vertical step ends the run, even when it leaves the caret where the step put it.
  await open(page, p(long) + p('Hi') + p(long));
  await caretIn(page, 0, column);
  await page.keyboard.press('ArrowDown');
  await tick(page);
  await page.keyboard.type('x');
  await page.keyboard.press('Backspace');
  await tick(page);
  const moved = await caretAt(page);
  await page.keyboard.press('ArrowDown');
  await tick(page);
  const end = await caretAt(page);
  expect(end.block).toBe(2);
  expect(Math.abs(end.x - moved.x)).toBeLessThanOrEqual(8);
});

for (const paginated of [false, true]) {
  test(`${paginated ? 'page view' : 'continuous'}: Enter then Ctrl+Z puts the caret back where the Enter was`, async ({ page }) => {
    // The undo drew the joined paragraph again and put the caret at its end, so text typed next went there.
    await open(page, p('Hello world') + p('After'), paginated ? { paginated: true } : {});
    await caretIn(page, 0, 'Hello'.length);
    await page.keyboard.press('Enter');
    await tick(page);
    await page.keyboard.press('Control+z');
    await tick(page);
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Helloz world', 'After'], failures: 0 });
  });
}

for (const paginated of [false, true]) {
  test(`${paginated ? 'page view' : 'continuous'}: Enter at the start, then Ctrl+Z, puts the caret back at the start`, async ({ page }) => {
    // The empty paragraph Enter leaves before the text shows a placeholder space the session does not hold: the caret
    // goes back to where the Enter was, the start, not one character in.
    await open(page, p('Hello world') + p('After'), paginated ? { paginated: true } : {});
    await caretIn(page, 0, 0);
    await page.keyboard.press('Enter');
    await tick(page);
    await page.keyboard.press('Control+z');
    await tick(page);
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['zHello world', 'After'], failures: 0 });
  });
}

test('a host repaint that removes the caret\'s paragraph leaves the caret at the end of the one before, as before', async ({ page }) => {
  // Control: only an undo or redo puts the caret where the paragraph before ended; a host's own edits and refresh() keep
  // the caret at its end.
  await open(page, p('Hello') + p('World here') + p('After'));
  await caretIn(page, 1, 3);
  await page.evaluate(() => {
    const w = window as any;
    const [first, second] = w.blocks() as HTMLElement[];
    const bridge = w.Docxodus.DocxSessionBridge;
    bridge.ReplaceText(w.editor.sessionHandle, `p:body:${first.getAttribute('data-anchor')}`, 'Hello there friend');
    bridge.DeleteBlock(w.editor.sessionHandle, `p:body:${second.getAttribute('data-anchor')}`);
    w.editor.refresh();
  });
  await tick(page);
  await page.keyboard.type('z');
  expect(await saved(page)).toEqual({ paragraphs: ['Hello there friendz', 'After'], failures: 0 });
});

test('an undo that leaves the paragraph before with other text puts the caret at its end, as before', async ({ page }) => {
  // Control: the caret goes back to where the paragraph before ended only when the undo joined the two, the joined text
  // starting with that paragraph's. A host's one-step edit that rewrote the paragraph and split it, undone, leaves other
  // text there: the caret goes to its end.
  await open(page, p('Hello world') + p('After'));
  await page.evaluate(() => {
    const w = window as any;
    const bridge = w.Docxodus.DocxSessionBridge;
    const handle = w.editor.sessionHandle;
    const id = `p:body:${w.blocks()[0].getAttribute('data-anchor')}`;
    const tx = bridge.BeginTransaction(handle);
    const rewritten = JSON.parse(bridge.ReplaceText(handle, id, 'Hi there'));
    bridge.SplitParagraph(handle, rewritten.modified?.[0]?.id ?? id, 2);
    bridge.CommitTransaction(tx);
    w.editor.refresh();
  });
  await tick(page);
  await caretIn(page, 1, 3);    // in " there", the paragraph the host's edit made
  await page.keyboard.press('Control+z');
  await tick(page);
  await page.keyboard.type('z');
  expect(await saved(page)).toEqual({ paragraphs: ['Hello worldz', 'After'], failures: 0 });
});

for (const [name, island, tracked, after, before, atEnd] of [
  ['a note citation', citation, false, 'Alpha[1]X beta', 'AlphaX[1] beta', 'Alpha[1]X'],
  ['a tracked deletion', deletion, true, 'Alpha-[gone]+[X] beta', 'Alpha+[X]-[gone] beta', 'Alpha-[gone]+[X]'],
] as const) {
  for (const side of ['after', 'before'] as const) {
    test(`Enter just ${side} ${name}, then Ctrl+Z, puts the caret back on that side of it`, async ({ page }) => {
      // A citation or a shown deletion takes no room in the text, so the offset the caret goes back to names both its
      // sides: the caret went before it, where an Enter just after it had been.
      await open(page, `<w:p>${run('Alpha')}${island}${run(' beta')}</w:p>` + p('After'), tracked ? { trackedChanges: 1 } : {});
      if (side === 'after') await caretAtStartOf(page, 0, ' beta');
      else await caretIn(page, 0, 'Alpha'.length);
      await page.keyboard.press('Enter');
      await tick(page);
      await page.keyboard.press('Control+z');
      await tick(page);
      await page.keyboard.type('X');
      expect(await marked(page)).toBe(side === 'after' ? after : before);
    });
  }

  test(`Enter at the end of a paragraph ending with ${name}, then Ctrl+Z, puts the caret back after it`, async ({ page }) => {
    await open(page, `<w:p>${run('Alpha')}${island}</w:p>` + p('After'), tracked ? { trackedChanges: 1 } : {});
    await caretIn(page, 0, 0);
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await tick(page);
    await page.keyboard.press('Control+z');
    await tick(page);
    await page.keyboard.type('X');
    expect(await marked(page)).toBe(atEnd);
  });
}

test('Enter at the end, then Ctrl+Z, keeps the caret at the end', async ({ page }) => {
  // Control: where the Enter was and the joined paragraph's end are the same place.
  await open(page, p('Hello world') + p('After'));
  await caretIn(page, 0, 'Hello world'.length);
  await page.keyboard.press('Enter');
  await tick(page);
  await page.keyboard.press('Control+z');
  await tick(page);
  await page.keyboard.type('z');
  expect(await saved(page)).toEqual({ paragraphs: ['Hello worldz', 'After'], failures: 0 });
});

for (const tracked of [false, true]) {
  test(`the block handle leaves a hanging list number clear (tracked number: ${tracked})`, async ({ page }) => {
    // The handle shown on hover sat left of the paragraph's box, over the number hanging there: a click on the number
    // opened the block's move menu, and the text typed next was not saved.
    const first = item('First item text');
    const mark = `<w:rPr><w:ins w:id="8" ${REV}/></w:rPr>`;
    await open(page, p('Before') + (tracked ? first.replace('</w:pPr>', mark + '</w:pPr>') : first)
      + item('Second item text') + p('After'), { blockDrag: true, trackedChanges: tracked ? 1 : 0 });
    // The inserted item itself cannot be moved. The following item can, and its new
    // number is shown as an insertion because the item before it was inserted.
    const marker = await page.evaluate((tracked) => {
      const block: HTMLElement = (window as any).blocks()[tracked ? 2 : 1];
      const number = block.querySelector(tracked ? 'ins > [data-list-marker]' : '[data-list-marker]')!;
      const r = number.getBoundingClientRect();
      return { left: r.left, right: r.right, x: r.left + r.width / 2, y: r.top + r.height / 2 };
    }, tracked);
    await page.mouse.move(marker.x + 60, marker.y);    // over the item's text: the handle comes up
    await tick(page);
    await page.mouse.move(marker.x, marker.y);
    await tick(page);
    const handle = await page.evaluate(() => {
      const h = document.querySelector<HTMLElement>('.docx-block-handle');
      if (!h || getComputedStyle(h).display === 'none') return null;
      const r = h.getBoundingClientRect();
      return { left: r.left, right: r.right };
    });
    expect(handle).not.toBeNull();
    expect(handle!.right).toBeLessThanOrEqual(marker.left);
    await page.mouse.click(marker.x, marker.y);
    await tick(page);
    await page.keyboard.type('z');
    const items = tracked ? ['First item text', 'zSecond item text'] : ['zFirst item text', 'Second item text'];
    expect(await saved(page)).toEqual({ paragraphs: ['Before', ...items, 'After'], failures: 0 });
  });
}

test('the block handle of a paragraph with no number still sits just left of it', async ({ page }) => {
  // Control: a paragraph with no hanging number keeps its handle where it was.
  await open(page, p('Before') + p('Plain paragraph text') + p('After'), { blockDrag: true });
  const box = await page.evaluate(() => {
    const r = (window as any).blocks()[1].getBoundingClientRect();
    return { left: r.left, x: r.left + 20, y: r.top + r.height / 2 };
  });
  await page.mouse.move(box.x, box.y);
  await tick(page);
  const right = await page.evaluate(() => document.querySelector<HTMLElement>('.docx-block-handle')!.getBoundingClientRect().right);
  expect(right).toBeLessThanOrEqual(box.left);
  expect(box.left - right).toBeLessThan(10);
});

test('the block handle of a list item whose number is hidden sits just left of the item', async ({ page }) => {
  // A hidden number (w:vanish on its level) is drawn with no height: the handle goes beside the item as for any paragraph.
  await open(page, p('Before') + item('First item text') + item('Second item text') + p('After'), { blockDrag: true }, '<w:vanish/>');
  const box = await page.evaluate(() => {
    const r = (window as any).blocks()[1].getBoundingClientRect();
    return { left: r.left, x: r.left + 20, y: r.top + r.height / 2 };
  });
  await page.mouse.move(box.x, box.y);
  await tick(page);
  const right = await page.evaluate(() => document.querySelector<HTMLElement>('.docx-block-handle')!.getBoundingClientRect().right);
  expect(right).toBeLessThanOrEqual(box.left);
  expect(box.left - right).toBeLessThan(10);
});
