import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';
import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// With a collapsed caret, a format (Ctrl+B, Ctrl+I, Ctrl+U, or `format()`, a font size, a font or a colour) applies to
// the whole paragraph, as `format()` documents, and the paragraph is drawn again from the session. The caret then went
// to the paragraph's start, and the next character typed landed there (issue #1927). It stays where it was.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PICTURE = Array.from(fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), '..', '..', 'TestFiles', 'img.png')));

/** `Hello world` (a numbered list item when `listItem`, or an empty paragraph when `empty`), then `Next paragraph`. */
function docx(listItem = false, empty = false): Uint8Array {
  const numbered = listItem ? '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' : '';
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDoc" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rStyles" Type="${R_NS}/styles" Target="styles.xml"/><Relationship Id="rNum" Type="${R_NS}/numbering" Target="numbering.xml"/></Relationships>`,
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p>${numbered}${empty ? '' : '<w:r><w:t>Hello world</w:t></w:r>'}</w:p>`
      + '<w:p><w:r><w:t>Next paragraph</w:t></w:r></w:p><w:sectPr/></w:body></w:document>',
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
      + '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>'
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

/** Open the document with the caret just after `Hello`, or `Hello` through `world` selected when `select`. */
async function open(page: Page, paginated = false, select = false, listItem = false) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, paginated, select }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { paginated, onEditFailed: (failure: unknown) => w.failures.push(failure) });
    const block = Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((candidate) => (candidate.textContent ?? '').includes('Hello'))!;
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const at = (node.textContent ?? '').indexOf('Hello');
      if (at < 0) continue;
      const range = document.createRange();
      range.setStart(node, select ? at + 'Hello '.length : at + 'Hello'.length);
      range.setEnd(node, select ? at + 'Hello world'.length : at + 'Hello'.length);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      return;
    }
  }, { bytes: Array.from(docx(listItem)), paginated, select });
}

/** Blur, then read the saved first paragraph: its text, and the text of its runs that carry `property` (`b`, `i`, ...). */
async function saved(page: Page, property: string) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(({ property, W }) => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(session.project().anchorIndex).find((anchor) => /^(p|li):body:/.test(anchor))!;
      const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
      const runs = Array.from(doc.getElementsByTagNameNS(W, 'r'));
      const text = (r: Element) => r.getElementsByTagNameNS(W, 'drawing').length ? '[picture]'
        : Array.from(r.getElementsByTagNameNS(W, 't'), (t) => t.textContent).join('');
      return {
        text: runs.map(text).join(''),
        formatted: runs.filter((r) => r.getElementsByTagNameNS(W, property).length).map(text).join(''),
        failures: w.failures.length,
      };
    } finally {
      session.close();
    }
  }, { property, W });
}

const rows: { name: string; apply: (page: Page) => Promise<unknown>; property: string }[] = [
  { name: 'Ctrl+B', apply: (page) => page.keyboard.press('Control+b'), property: 'b' },
  { name: 'Ctrl+I', apply: (page) => page.keyboard.press('Control+i'), property: 'i' },
  { name: 'Ctrl+U', apply: (page) => page.keyboard.press('Control+u'), property: 'u' },
  { name: 'a font size', apply: (page) => page.evaluate(() => (window as any).editor.setFontSize(14)), property: 'sz' },
  { name: 'a font', apply: (page) => page.evaluate(() => (window as any).editor.setFontFamily('Arial')), property: 'rFonts' },
  { name: 'a font colour', apply: (page) => page.evaluate(() => (window as any).editor.setFontColor('#C00000')), property: 'color' },
];

for (const row of rows) {
  test(`${row.name} with a collapsed caret formats the paragraph and keeps the caret where it was`, async ({ page }) => {
    await open(page);
    await row.apply(page);
    await page.keyboard.type('z');
    expect(await saved(page, row.property)).toEqual({ text: 'Helloz world', formatted: 'Helloz world', failures: 0 });
  });
}

test('in page view, Ctrl+B with a collapsed caret keeps the caret where it was', async ({ page }) => {
  await open(page, true);
  await page.keyboard.press('Control+b');
  await page.keyboard.type('z');
  expect(await saved(page, 'b')).toEqual({ text: 'Helloz world', formatted: 'Helloz world', failures: 0 });
});

test('control: Ctrl+B on a selection formats it and keeps it selected', async ({ page }) => {
  await open(page, false, true);
  await page.keyboard.press('Control+b');
  await page.keyboard.type('z');
  expect(await saved(page, 'b')).toEqual({ text: 'Hello z', formatted: 'z', failures: 0 });
});

test('Ctrl+B with a collapsed caret in a list item keeps the caret where it was', async ({ page }) => {
  await open(page, false, false, true);
  await page.keyboard.press('Control+b');
  await page.keyboard.type('z');
  expect(await saved(page, 'b')).toEqual({ text: 'Helloz world', formatted: 'Helloz world', failures: 0 });
});

test('an alignment with a collapsed caret keeps the caret where it was', async ({ page }) => {
  await open(page);
  await page.evaluate(() => (window as any).editor.setAlignment('center'));
  await page.keyboard.type('z');
  expect(await saved(page, 'jc')).toEqual({ text: 'Helloz world', formatted: '', failures: 0 });
});

// A control the user sets the size in takes the focus, and the selection with it: the caret goes back where it last was.
test('a font size set from a control that took the focus keeps the caret where it was', async ({ page }) => {
  await open(page);
  await page.evaluate(() => {
    const box = document.createElement('input');
    document.body.appendChild(box);
    box.focus();
    (window as any).editor.setFontSize(14);
  });
  await page.keyboard.type('z');
  expect(await saved(page, 'sz')).toEqual({ text: 'Helloz world', formatted: 'Helloz world', failures: 0 });
});

// A paragraph that was empty shows a placeholder space the session does not hold: the caret goes back by the text.
test('Ctrl+B in text typed into an empty paragraph keeps the caret where it was', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate((bytes) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { onEditFailed: (failure: unknown) => w.failures.push(failure) });
    const block = container.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, Array.from(docx(false, true)));
  await page.keyboard.type('abc');
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('Control+b');
  await page.keyboard.type('z');
  expect(await saved(page, 'b')).toEqual({ text: 'abzc', formatted: 'abzc', failures: 0 });
});

// The caret a control that took the focus left is where it was in the text, also in a paragraph that was empty, which the
// commit on leaving it drew again without its placeholder space.
test('a font size set from a control that took the focus keeps the caret in text typed into an empty paragraph', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate((bytes) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { onEditFailed: (failure: unknown) => w.failures.push(failure) });
    const block = container.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, Array.from(docx(false, true)));
  await page.keyboard.type('abc');
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('ArrowLeft');
  // The page hears where the caret went in a task after the key, as a selection change; a click on the box comes later.
  await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
  await page.evaluate(() => {
    const box = document.createElement('input');
    document.body.appendChild(box);
    box.focus();
    (window as any).editor.setFontSize(20);
  });
  await page.keyboard.type('X');
  expect(await saved(page, 'sz')).toEqual({ text: 'aXbc', formatted: 'aXbc', failures: 0 });
});

/** Open a paragraph of `text` built through the session, with a 20pt picture at offset `picture` when given, then `Next
 *  paragraph`, and put the caret at the paragraph's end, or just before or after its picture. The host's `onEdit` calls
 *  `window.onEditHook` when a test sets one. */
async function openBuilt(page: Page, text: string, caret: 'end' | 'before' | 'after', picture?: number) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ text, caret, picture, png }) => {
    const w = window as any;
    const D = w.Docxodus;
    const session = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const first = () => Object.keys(session.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    if (!session.replaceText(first(), text).success) throw new Error('replaceText');
    if (picture !== undefined
      && !session.insertImage(first(), picture, new Uint8Array(png), { widthPoints: 20, heightPoints: 20 }).success) throw new Error('insertImage');
    if (!session.insertParagraph(first(), 'after', 'Next paragraph').success) throw new Error('insertParagraph');
    const bytes = session.save();
    session.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D,
      { onEditFailed: (failure: unknown) => w.failures.push(failure), onEdit: () => w.onEditHook?.() });
    const block = container.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
    block.focus();
    const image = block.querySelector('img');
    if (caret !== 'end' && image) {
      window.getSelection()!.collapse(image.parentNode, Array.prototype.indexOf.call(image.parentNode!.childNodes, image) + (caret === 'after' ? 1 : 0));
      return;
    }
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { text, caret, picture, png: PICTURE });
}

// The caret's place is kept as an offset in the paragraph's text. Every space a paragraph ends with is its text, so a
// caret after them stays after them; and a picture takes no place in the text, so its two sides share an offset, and the
// caret keeps the side it was on, also when a control took the focus. Control: just before the picture.
test('Ctrl+B with the caret after the spaces a paragraph ends with keeps the caret after them', async ({ page }) => {
  await openBuilt(page, 'Hello   ', 'end');
  await page.keyboard.press('Control+b');
  await page.keyboard.type('z');
  expect(await saved(page, 'b')).toEqual({ text: 'Hello   z', formatted: 'Hello   z', failures: 0 });
});

for (const side of ['after', 'before'] as const) {
  test(`Ctrl+B with the caret just ${side} a picture keeps the caret ${side} it`, async ({ page }) => {
    await openBuilt(page, 'Lead  tail', side, 5);
    await page.keyboard.press('Control+b');
    await page.keyboard.type('x');
    expect((await saved(page, 'b')).text).toBe(side === 'after' ? 'Lead [picture]x tail' : 'Lead x[picture] tail');
  });
}

test('a font size set from a control that took the focus keeps the caret after a picture', async ({ page }) => {
  await openBuilt(page, 'Lead  tail', 'after', 5);
  await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
  await page.evaluate(() => {
    const box = document.createElement('input');
    document.body.appendChild(box);
    box.focus();
    (window as any).editor.setFontSize(20);
  });
  await page.keyboard.type('x');
  expect((await saved(page, 'sz')).text).toBe('Lead [picture]x tail');
});

// The caret goes back, past the picture too, before the host hears of the edit: a host that moves the selection then
// keeps it (a review of the fix).
test('a host that moves the selection when it hears of the format keeps it, with the caret after a picture', async ({ page }) => {
  await openBuilt(page, 'Lead  tail', 'after', 5);
  await page.evaluate(() => {
    (window as any).onEditHook = () => {
      const next = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
        .find((block) => (block.textContent ?? '').includes('Next paragraph'))!;
      next.focus();
      window.getSelection()!.collapse(document.createTreeWalker(next, NodeFilter.SHOW_TEXT).nextNode(), 0);
    };
  });
  await page.keyboard.press('Control+b');
  await page.keyboard.type('x');
  expect((await saved(page, 'b')).text).toBe('Lead [picture] tail');
  expect(await page.evaluate((W) => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(session.project().anchorIndex).filter((anchor) => anchor.startsWith('p:body:'))[1];
      const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
      return Array.from(doc.getElementsByTagNameNS(W, 't'), (t) => t.textContent).join('');
    } finally {
      session.close();
    }
  }, W)).toBe('xNext paragraph');
});

// A picture the paragraph starts with: offset 0 names both its sides, and the first text node, where offset 0 lands, is
// after it. The caret keeps the side it was on (a review of the fix). Control: just after the picture.
for (const side of ['before', 'after'] as const) {
  test(`Ctrl+B with the caret just ${side} a picture the paragraph starts with keeps the caret ${side} it`, async ({ page }) => {
    await openBuilt(page, 'tail', side, 0);
    await page.keyboard.press('Control+b');
    await page.keyboard.type('x');
    expect((await saved(page, 'b')).text).toBe(side === 'after' ? '[picture]xtail' : 'x[picture]tail');
  });
}
