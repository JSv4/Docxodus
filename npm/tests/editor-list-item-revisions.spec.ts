import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';
import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// With tracked changes shown inline, an edit of a list item was saved as a tracked change, but the page went on showing
// the item as typed: deleted text simply vanished, inserted text looked untracked, a removed picture left the page
// (issue #1916). Paragraphs outside lists are redrawn from the session after a commit; a list item now is too.

const PICTURE = Array.from(fs.readFileSync(path.join(
  path.dirname(fileURLToPath(import.meta.url)), '..', '..', 'TestFiles', 'img.png')));
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
/** A 20pt inline picture of the test image. */
const picture = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="254000" cy="254000"/>`
  + `<wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="${PIC_NS}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="img.png"/>`
  + '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rPicture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
  + '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
  + '</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

/** A level of a list definition: decimal `%1.`, lower-letter `%2)` or a bullet. */
const level = (ilvl: number, format: string, text: string) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/>`
  + `<w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>`
  + `<w:pPr><w:ind w:left="${720 * (ilvl + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const item = (text: string, numId = 1, ilvl = 0) =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>${run(text)}</w:p>`;
const paragraph = (text: string) => `<w:p>${run(text)}</w:p>`;
const heading = (text: string, level = 1) => `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/></w:pPr>${run(text)}</w:p>`;

/** A numbered list continued past a nested item and a plain paragraph (`Third item` is "2."), a bulleted item holding a
 *  picture, the numbered list continued in a table cell ("3."), headings numbered through their styles ("1.", "2."), and
 *  a last plain paragraph; then `extra`. */
function docx(extra = ''): Uint8Array {
  const body = item('First item') + item('Nested item', 1, 1) + paragraph('Middle paragraph') + item('Third item')
    + item('Bullet item', 2).replace('</w:p>', `${picture}</w:p>`)
    + '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>'
    + `<w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${item('Cell item')}</w:tc></w:tr></w:tbl>`
    + heading('Alpha heading') + paragraph('Under alpha') + heading('Beta heading') + paragraph('Last paragraph') + extra;
  const numbering = `<w:numbering xmlns:w="${W_NS}">`
    + `<w:abstractNum w:abstractNumId="0">${level(0, 'decimal', '%1.')}${level(1, 'lowerLetter', '%2)')}</w:abstractNum>`
    + `<w:abstractNum w:abstractNumId="1">${level(0, 'bullet', '•')}</w:abstractNum>`
    + '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/>'
    + '<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
    + '<w:pStyle w:val="Heading2"/><w:lvlText w:val="%1.%2."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>'
    + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
    + '<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num></w:numbering>';
  const style = (id: string, level: number | null) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id === 'Normal' ? 'Normal' : `heading ${level}`}"/>`
    + (level === null ? '' : `<w:basedOn w:val="Normal"/><w:pPr><w:numPr>${level > 1 ? `<w:ilvl w:val="${level - 1}"/>` : ''}<w:numId w:val="3"/></w:numPr><w:outlineLvl w:val="${level - 1}"/></w:pPr>`)
    + '</w:style>';
  const styles = `<w:styles xmlns:w="${W_NS}">${style('Normal', null).replace('<w:style ', '<w:style w:default="1" ')}${style('Heading1', 1)}${style('Heading2', 2)}</w:styles>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDoc" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rNum" Type="${R_NS}/numbering" Target="numbering.xml"/>`
      + `<Relationship Id="rStyles" Type="${R_NS}/styles" Target="styles.xml"/><Relationship Id="rPicture" Type="${R_NS}/image" Target="media/img.png"/></Relationships>`,
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
    'word/numbering.xml': numbering,
    'word/styles.xml': styles,
  };
  return storedZip([...Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })),
    { name: 'word/media/img.png', data: Buffer.from(PICTURE) }]);
}

/** Open the document (with `extra` at its end), tracked changes shown inline when `tracked`, edits by `Reviewer`. */
async function open(page: Page, tracked: boolean, extra = '') {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, tracked }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus, {
      ...(tracked ? { trackedChanges: 1 /* RenderInline */, revisionAuthor: 'Reviewer' } : {}),
      onEditFailed: (failure: unknown) => w.failures.push(failure),
    });
    w.block = (text: string) => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((block) => (block.textContent ?? '').includes(text));
  }, { bytes: Array.from(docx(extra)), tracked });
}

/** Click (a real mouse click) just after the last character of `text`, or `at` characters into it. */
async function clickIn(page: Page, text: string, at?: number) {
  const point = await page.evaluate(({ text, at }) => {
    const block: HTMLElement = (window as any).block(text);
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const index = (node.textContent ?? '').indexOf(text);
      if (index < 0) continue;
      const range = document.createRange();
      range.setStart(node, index + (at ?? text.length));
      range.collapse(true);
      const rect = range.getClientRects()[0];
      return { x: rect.left + (at === undefined ? -1 : 1), y: rect.top + rect.height / 2 };
    }
    throw new Error(`no text node holds "${text}"`);
  }, { text, at });
  await page.mouse.click(point.x, point.y);
}

/** What the page shows of the block that holds `text`: its number, its text without the number, and its shown deleted
 *  and inserted text. */
const shown = (page: Page, text: string) => page.evaluate((text) => {
  const block: HTMLElement = (window as any).block(text);
  const marker = block.querySelector(':scope > [data-list-marker]');
  const content = block.cloneNode(true) as HTMLElement;
  content.querySelectorAll(':scope > [data-list-marker]').forEach((chrome) => chrome.remove());
  return {
    number: marker?.textContent ?? null,
    text: content.textContent,
    deleted: Array.from(block.querySelectorAll('del')).map((del) => del.textContent).join(''),
    inserted: Array.from(block.querySelectorAll('ins')).map((ins) => ins.textContent).join(''),
  };
}, text);

/** The saved text of the paragraph that holds `text`, deleted text as `-[…]` and inserted text as `+[…]`. */
const saved = (page: Page, text: string) => page.evaluate((text) => {
  const w = window as any;
  const session = w.Docxodus.openTypedSession(w.editor.save());
  try {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    for (const id of Object.keys(session.project().anchorIndex)) {
      const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
      let out = '';
      for (const el of Array.from(doc.getElementsByTagNameNS(W, '*'))) {
        const inserted = el.closest('ins') !== null;
        if (el.localName === 't') out += inserted ? `+[${el.textContent}]` : el.textContent;
        else if (el.localName === 'delText') out += `-[${el.textContent}]`;
      }
      if (out.replace(/[-+[\]]/g, '').includes(text)) return out.replace(/\]\+\[/g, '').replace(/\]-\[/g, '');
    }
    return null;
  } finally {
    session.close();
  }
}, text);

const focusedText = (page: Page) => page.evaluate(() => (document.activeElement as HTMLElement | null)?.textContent ?? null);

test('a tracked deletion in a list item continued past a paragraph shows once the edit commits, under its own number', async ({ page }) => {
  await open(page, true);
  await clickIn(page, 'Third item');
  await page.keyboard.press('Backspace');
  await page.keyboard.press('Backspace');
  await clickIn(page, 'Last paragraph', 4);
  expect(await shown(page, 'Third it')).toEqual({ number: '2.', text: 'Third item', deleted: 'em', inserted: '' });
  expect(await saved(page, 'Third it')).toBe('Third it-[em]');
  // The click went to the paragraph it was aimed at.
  await page.keyboard.type('Q');
  expect(await focusedText(page)).toBe('LastQ paragraph');
});

test('a tracked insertion in a list item shows once the edit commits, and a click into another item lands there', async ({ page }) => {
  await open(page, true);
  await clickIn(page, 'First item');
  await page.keyboard.type(' plus');
  await clickIn(page, 'Third item', 5);
  expect(await shown(page, 'First item')).toEqual({ number: '1.', text: 'First item plus', deleted: '', inserted: ' plus' });
  await page.keyboard.type('Q');
  expect(await focusedText(page)).toContain('ThirdQ item');
  // And back: the item clicked from is redrawn too, and the click lands in the first item.
  await clickIn(page, 'First item', 2);
  await page.keyboard.type('Z');
  expect(await shown(page, 'ThirdQ item')).toEqual({ number: '2.', text: 'ThirdQ item', deleted: '', inserted: 'Q' });
  expect(await focusedText(page)).toContain('FiZrst item');
});

for (const [name, text, number] of [['a nested item', 'Nested item', 'a)'], ['a bulleted item', 'Bullet item', '•'], ['an item in a table cell', 'Cell item', '3.']] as const) {
  test(`a tracked deletion in ${name} shows once the edit commits, under its own number`, async ({ page }) => {
    await open(page, true);
    await clickIn(page, text);
    await page.keyboard.press('Backspace');
    await page.keyboard.press('Backspace');
    await clickIn(page, 'Last paragraph', 4);
    const before = text.slice(0, -2);
    expect(await shown(page, before)).toEqual({ number, text, deleted: 'em', inserted: '' });
    expect(await saved(page, before)).toBe(`${before}-[em]`);
  });
}

test('undoing a tracked deletion in a list item shows the item as it was, under its own number', async ({ page }) => {
  await open(page, true);
  await clickIn(page, 'Third item');
  await page.keyboard.press('Backspace');
  await page.keyboard.press('Backspace');
  await clickIn(page, 'Last paragraph', 4);
  await page.keyboard.press('Control+Z');
  expect(await shown(page, 'Third item')).toEqual({ number: '2.', text: 'Third item', deleted: '', inserted: '' });
  expect(await saved(page, 'Third item')).toBe('Third item');
});

test('a picture removed with Backspace from a list item under tracking shows as deleted once the edit commits', async ({ page }) => {
  await open(page, true);
  await clickIn(page, 'Bullet item');
  await page.keyboard.press('End');
  await page.keyboard.press('Backspace');
  await clickIn(page, 'Last paragraph', 4);
  expect(await page.evaluate(() => {
    const block: HTMLElement = (window as any).block('Bullet item');
    return { deleted: block.querySelectorAll('del img').length, live: block.querySelectorAll('img:not(del img)').length };
  })).toEqual({ deleted: 1, live: 0 });
  expect(await page.evaluate(() => (window as any).failures.length)).toBe(0);
});

// A heading numbered through its style is redrawn on its own when its style changes; its new number is the document's.
test('control: a numbered heading moved to the next level shows its new number', async ({ page }) => {
  await open(page, true);
  await clickIn(page, 'Beta heading', 2);
  await page.evaluate(() => (window as any).editor.setParagraphStyle('Heading2'));
  expect((await shown(page, 'Beta heading')).number).toBe('1.1.');
});

test('control: without tracked changes, a list item edit is saved and the item is not redrawn', async ({ page }) => {
  await open(page, false);
  await page.evaluate(() => { (window as any).itemBefore = (window as any).block('Third item'); });
  await clickIn(page, 'Third item');
  await page.keyboard.press('Backspace');
  await page.keyboard.press('Backspace');
  await clickIn(page, 'Last paragraph', 4);
  expect(await page.evaluate(() => (window as any).block('Third it') === (window as any).itemBefore)).toBe(true);
  expect(await shown(page, 'Third it')).toEqual({ number: '2.', text: 'Third it', deleted: '', inserted: '' });
  expect(await saved(page, 'Third it')).toBe('Third it');
});

// Issue #1926: as in a paragraph, Enter in a list item just before a tracked deletion puts the caret before the deletion in
// the new item, so text typed next is saved before the deleted text.
test('Enter in a list item just before a tracked deletion, then typing, saves the text before the deleted text', async ({ page }) => {
  await open(page, true, item('Keep this').replace('</w:p>', '<w:del w:id="91" w:author="Counsel A" w:date="2026-05-01T09:00:00Z">'
    + '<w:r><w:delText xml:space="preserve"> tail</w:delText></w:r></w:del></w:p>'));
  await clickIn(page, 'Keep this');
  await page.keyboard.press('Enter');
  await page.keyboard.type('z');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  // (`saved` reads an insertion followed by a deletion as one insertion, so the order is read from the item's XML.)
  const xml = await page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      return Object.keys(session.project().anchorIndex).map((id) => session.raw.getXml(id) as string)
        .find((item) => item.includes('> tail</w:delText>')) ?? '';
    } finally {
      session.close();
    }
  });
  expect(xml).toMatch(/<w:ins\b[^>]*>\s*<w:r\b[^>]*>\s*<w:t\b[^>]*>z<\/w:t>[\s\S]*<w:delText\b[^>]*> tail<\/w:delText>/);
  expect(xml).not.toMatch(/[\u200e\u200f]/);
  expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
});

// Issue #1928: ArrowUp on a block's first line, and ArrowDown on its last, move on into the line of the paragraph above
// or below, as in Word. Every block is its own editing host, which the browser's own step never left; at a list item's
// start it put the caret before the item's number. Within a block the browser's step stands. A click on a list item's
// number puts the caret at the start of the item's text: typed after it, text went nowhere.
const neighbours = item('Alpha item') + item('Beta item') + paragraph('Upper line') + paragraph('Lower line')
  + `<w:p>${run('Line one')}<w:r><w:br/></w:r>${run('Line two')}</w:p>`;

for (const [name, from, key, typed] of [
  ['ArrowUp at the start of a list item moves into the item above', 'Beta item', 'ArrowUp', 'QAlpha item'],
  ['ArrowDown at the start of a list item moves into the item below', 'Alpha item', 'ArrowDown', 'QBeta item'],
  ['ArrowUp at the start of a paragraph moves into the paragraph above', 'Lower line', 'ArrowUp', 'QUpper line'],
  ['ArrowDown at the start of a paragraph moves into the paragraph below', 'Upper line', 'ArrowDown', 'QLower line'],
  ['control: ArrowUp on a paragraph\'s second line moves within the paragraph', 'Line two', 'ArrowUp', 'QLine oneLine two'],
] as const) {
  test(name, async ({ page }) => {
    await open(page, false, neighbours);
    await clickIn(page, from, 0);
    await page.keyboard.press(key);
    await page.keyboard.type('Q');
    await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
    expect(await saved(page, typed.slice(1))).toBe(typed);
    if (!typed.includes(from)) expect(await saved(page, from)).toBe(from);
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });
}

// Within a block the browser's own step stands: from the start of a paragraph that wraps, ArrowDown goes to its next
// line, and over a short line the caret keeps its column.
const wrapped = 'Alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon '
  + 'phi chi psi omega and again alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho '
  + 'sigma tau upsilon phi chi psi omega, and once more alpha beta gamma delta epsilon zeta eta theta iota kappa lambda '
  + 'mu nu xi omicron pi rho sigma tau upsilon phi chi psi omega, to wrap onto a third line on any page width.';
test('ArrowDown at the start of a paragraph that wraps moves to its next line', async ({ page }) => {
  await open(page, false, paragraph(wrapped) + paragraph('Below line'));
  expect(await page.evaluate(() => (window as any).block('Alpha beta').getClientRects().length > 0
    && (window as any).block('Alpha beta').getBoundingClientRect().height > 40)).toBe(true);
  await clickIn(page, 'Alpha beta', 0);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('Q');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  expect(await saved(page, 'Below line')).toBe('Below line');
  expect((await saved(page, 'Alpha beta gamma'))!.indexOf('Q')).toBeGreaterThan(20);
});

test('two ArrowDown over a short line keep the caret\'s column', async ({ page }) => {
  await open(page, false, `<w:p>${run('Line one is long')}<w:r><w:br/></w:r>${run('x')}<w:r><w:br/></w:r>${run('Line three is long')}</w:p>`);
  await clickIn(page, 'Line one is long');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('Q');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  const text = (await saved(page, 'Line one'))!;
  expect(text.indexOf('Q')).toBeGreaterThan(text.indexOf('Line three') + 'Line three'.length);
});

test('ArrowDown into a paragraph that starts with a tracked deletion puts the caret before the deletion', async ({ page }) => {
  await open(page, true, paragraph('Upper line') + '<w:p><w:del w:id="92" w:author="Counsel A" w:date="2026-05-01T09:00:00Z">'
    + `<w:r><w:delText xml:space="preserve">Gone </w:delText></w:r></w:del>${run('Kept')}</w:p>`);
  await clickIn(page, 'Upper line', 0);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('Q');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  // (`saved` reads an insertion followed by a deletion as one insertion, so the order is read from the XML.)
  const xml = await page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      return Object.keys(session.project().anchorIndex).map((id) => session.raw.getXml(id) as string)
        .find((item) => item.includes('>Gone </w:delText>')) ?? '';
    } finally {
      session.close();
    }
  });
  expect(xml).toMatch(/<w:t\b[^>]*>Q<\/w:t>[\s\S]*<w:delText\b[^>]*>Gone <\/w:delText>[\s\S]*<w:t\b[^>]*>Kept<\/w:t>/);
});

// The paragraph below may be out of view: the page scrolls to it as the browser's own step would, and the caret keeps its
// column there.
test('ArrowDown into a paragraph below the view keeps the caret\'s column', async ({ page }) => {
  await open(page, false, Array.from({ length: 40 }, (_, n) => paragraph(`Row ${n + 10} keeps a column of text`)).join(''));
  await page.evaluate(() => (window as any).block('Row 30 keeps').scrollIntoView({ block: 'end' }));
  expect(await page.evaluate(() => (window as any).block('Row 31 keeps').getBoundingClientRect().top > window.innerHeight))
    .toBe(true);
  await clickIn(page, 'Row 30 keeps', 10);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('Q');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  const at = (await saved(page, 'Row 31'))!.indexOf('Q');
  expect(at).toBeGreaterThan(7);
  expect(at).toBeLessThan(13);
});

// Coming back to a paragraph's start before a deletion reuses the mark that holds the caret there.
test('ArrowDown into a paragraph that starts with a tracked deletion, again and again, leaves one mark holding the caret', async ({ page }) => {
  await open(page, true, paragraph('Upper line') + '<w:p><w:del w:id="93" w:author="Counsel A" w:date="2026-05-01T09:00:00Z">'
    + `<w:r><w:delText xml:space="preserve">Gone </w:delText></w:r></w:del>${run('Kept')}</w:p>`);
  await clickIn(page, 'Upper line', 0);
  for (const key of ['ArrowDown', 'ArrowUp', 'ArrowDown', 'ArrowUp', 'ArrowDown']) await page.keyboard.press(key);
  expect(await page.evaluate(() => ((window as any).block('Kept').textContent!.match(/[\u200e\u200f]/g) ?? []).length))
    .toBe(1);
});

test('a click on another list item\'s number puts the caret at the start of that item\'s text', async ({ page }) => {
  await open(page, false, neighbours);
  await clickIn(page, 'Alpha item');
  const number = await page.evaluate(() => (window as any).block('Beta item')
    .querySelector(':scope > [data-list-marker]').getBoundingClientRect().toJSON());
  await page.mouse.click(number.x + number.width / 2, number.y + number.height / 2);
  await page.keyboard.type('Q');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  expect(await saved(page, 'Beta item')).toBe('QBeta item');
  expect(await saved(page, 'Alpha item')).toBe('Alpha item');
  expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
});

// { HYPERLINK "{ MERGEFIELD Url }" } showing Visit, in a numbered item: an edit that takes the link's text is committed at
// once, as the browser makes it (the link's code markers go back where the session keeps its address), not on blur.
const fieldChar = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (text: string) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const field = (instruction: string, result: string) => fieldChar('begin') + instruction + fieldChar('separate') + result + fieldChar('end');
const mergedLinkItem = item('Lead ').replace('</w:p>',
  field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '), run('Visit')) + run(' tail') + '</w:p>');

test('a tracked deletion of a merge-built link\'s text in a list item shows as the edit commits, and after', async ({ page }) => {
  await open(page, true, mergedLinkItem);
  const number = (await shown(page, 'Lead')).number;
  expect(number).toMatch(/^\d+\.$/);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block('Lead');
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const at = (node.textContent ?? '').indexOf('Visit');
      if (at < 0) continue;
      window.getSelection()!.setBaseAndExtent(node, at, node, at + 'Visit'.length);
      return;
    }
  });
  await page.keyboard.press('Backspace');
  await expect.poll(() => shown(page, 'Lead').then((item) => item.deleted)).toBe('Visit');
  // The item drawn again keeps the caret: typing goes on where the link's text was.
  await page.keyboard.type('Q');
  expect(await focusedText(page)).toContain('Lead ');
  await clickIn(page, 'Last paragraph', 4);
  expect(await shown(page, 'Lead')).toMatchObject({ number, deleted: 'Visit', inserted: 'Q' });
  // Saved: Q inserted, and the whole link deleted, its merged address with its text.
  expect(await page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const id = Object.keys(session.project().anchorIndex).find((anchor: string) => session.raw.getXml(anchor).includes('Lead'))!;
      const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
      const texts = (inside: string, name: string) => Array.from(doc.getElementsByTagNameNS(W, inside))
        .flatMap((change) => Array.from(change.getElementsByTagNameNS(W, name), (t) => t.textContent)).join('');
      const inInsertion = (t: Element) => { for (let at = t.parentElement; at; at = at.parentElement) if (at.localName === 'ins') return true; return false; };
      return { kept: Array.from(doc.getElementsByTagNameNS(W, 't')).filter((t) => !inInsertion(t)).map((t) => t.textContent).join(''),
        inserted: texts('ins', 't'), deleted: texts('del', 'delText') };
    } finally {
      session.close();
    }
  })).toEqual({ kept: 'Lead  tail', inserted: 'Q', deleted: '#mergedVisit' });
});

