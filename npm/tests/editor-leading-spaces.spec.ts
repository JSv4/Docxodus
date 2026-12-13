import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// The spaces a paragraph's text starts with are text the session holds, as the space Word writes after a footnote's
// number. Only a paragraph the session holds empty shows spaces it does not: the placeholder it renders, which typing
// lands beside, and which a commit drops. The editor took every paragraph's leading spaces for that padding, so in a
// note every offset it sent the session was one short: Enter split the text one character early, and Bold took the
// character before the selection (issue #1925).

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const superscript = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>';

/** A body paragraph citing one footnote, whose text Word writes after the note's number and a space; then `more`. A
 *  numbering part defines list 1 (decimal). */
function noteDocument(more = ''): Uint8Array {
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDoc" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rStyles" Type="${R_NS}/styles" Target="styles.xml"/><Relationship Id="rSettings" Type="${R_NS}/settings" Target="settings.xml"/><Relationship Id="rNotes" Type="${R_NS}/footnotes" Target="footnotes.xml"/><Relationship Id="rNum" Type="${R_NS}/numbering" Target="numbering.xml"/></Relationships>`,
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p>${run('Lead')}<w:r>${superscript}<w:footnoteReference w:id="1"/></w:r>${run(' here')}</w:p>${more}`
      + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
    'word/settings.xml': `<w:settings xmlns:w="${W_NS}"/>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
      + '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>'
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + `<w:footnote w:id="1"><w:p><w:r>${superscript}<w:footnoteRef/></w:r>${run(' A note. alpha beta')}</w:p></w:footnote></w:footnotes>`,
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

async function open(page: Page, bytes: Uint8Array, paginated: boolean) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, paginated }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [] as unknown[];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { paginated, onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.block = (text: string) => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((block) => (block.textContent ?? '').includes(text));
  }, { bytes: Array.from(bytes), paginated });
}

/** Select `length` characters from just after `at` in the block holding `text` (a caret when `length` is 0). */
async function select(page: Page, text: string, at: string, length = 0) {
  await page.evaluate(({ text, at, length }) => {
    const block: HTMLElement = (window as any).block(text);
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const index = (node.textContent ?? '').indexOf(at);
      if (index < 0) continue;
      const range = document.createRange();
      range.setStart(node, index + at.length);
      range.setEnd(node, index + at.length + length);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      return;
    }
    throw new Error(`no text node holds "${at}"`);
  }, { text, at, length });
}

/** The saved paragraphs whose anchors start with `prefix`: each one's text, and the text of its bold runs. */
async function saved(page: Page, prefix: string) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate((prefix) => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const paragraphs = Object.keys(session.project().anchorIndex).filter((id) => id.startsWith(prefix)).map((id) => {
        const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
        const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const bold = Array.from(doc.getElementsByTagNameNS(W, 'r')).filter((r) => r.getElementsByTagNameNS(W, 'b').length)
          .flatMap((r) => Array.from(r.getElementsByTagNameNS(W, 't'), (t) => t.textContent)).join('');
        return { text: session.getAnchorInfo(id).visibleText as string, bold };
      });
      return { paragraphs, failures: w.failures as unknown[] };
    } finally { session.close(); }
  }, prefix);
}

for (const paginated of [false, true]) {
  const view = paginated ? 'page view' : 'continuous view';

  test(`Enter in a footnote splits it at the caret (${view})`, async ({ page }) => {
    await open(page, noteDocument(), paginated);
    await select(page, 'alpha beta', 'alpha');
    await page.keyboard.press('Enter');
    const { paragraphs, failures } = await saved(page, 'p:fn:');
    expect(paragraphs.map((p) => p.text)).toEqual([' A note. alpha', ' beta']);
    expect(failures).toEqual([]);
  });

  test(`Enter at the end of a footnote leaves its text whole (${view})`, async ({ page }) => {
    await open(page, noteDocument(), paginated);
    await select(page, 'alpha beta', 'alpha beta');
    await page.keyboard.press('Enter');
    const { paragraphs, failures } = await saved(page, 'p:fn:');
    expect(paragraphs.map((p) => p.text)).toEqual([' A note. alpha beta', '']);
    expect(failures).toEqual([]);
  });

  test(`Bold on a word of a footnote makes that word bold (${view})`, async ({ page }) => {
    await open(page, noteDocument(), paginated);
    await select(page, 'alpha beta', 'note. ', 'alpha'.length);
    await page.keyboard.press('Control+b');
    const { paragraphs, failures } = await saved(page, 'p:fn:');
    expect(paragraphs).toEqual([{ text: ' A note. alpha beta', bold: 'alpha' }]);
    expect(failures).toEqual([]);
  });
}

test('Enter in a body paragraph whose text starts with spaces splits it at the caret', async ({ page }) => {
  await open(page, noteDocument(`<w:p>${run('  Two spaces lead')}</w:p>`), false);
  await select(page, 'spaces lead', 'Two');
  await page.keyboard.press('Enter');
  const { paragraphs, failures } = await saved(page, 'p:body:');
  expect(paragraphs.map((p) => p.text)).toEqual(['Lead here', '  Two', ' spaces lead']);
  expect(failures).toEqual([]);
});

test('control: text typed into an empty paragraph splits at its end, without the placeholder space', async ({ page }) => {
  await open(page, noteDocument('<w:p/>'), false);
  await page.evaluate(() => {
    const blocks = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
    const empty = blocks.find((block) => !(block.textContent ?? '').trim())!;
    empty.focus();
    const range = document.createRange();
    range.selectNodeContents(empty);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.type('abc');
  await page.keyboard.press('Enter');
  const { paragraphs, failures } = await saved(page, 'p:body:');
  expect(paragraphs.map((p) => p.text)).toEqual(['Lead here', 'abc', '']);
  expect(failures).toEqual([]);
});

/** Put the caret at the end of the editable block `index`, after focusing it. */
async function caretAtEnd(page: Page, index: number) {
  await page.evaluate((index) => {
    const block = document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]')[index];
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, index);
}

// Controls for what the commit does drop. A paragraph holding only a line break shows a placeholder space after it,
// which the session does not hold: the end of its text is before it. So does one Shift+Enter makes in an empty paragraph.
for (const [name, key, expected] of [
  ['Enter', 'Enter', ['Lead here', '\n', '']],
  ['Tab', 'Tab', ['Lead here', '\n\t']],
] as const) {
  test(`control: ${name} at the end of a paragraph holding only a line break`, async ({ page }) => {
    await open(page, noteDocument('<w:p><w:r><w:br/></w:r></w:p>'), false);
    await caretAtEnd(page, 1);
    await page.keyboard.press(key);
    const { paragraphs, failures } = await saved(page, 'p:body:');
    expect(paragraphs.map((p) => p.text)).toEqual(expected);
    expect(failures).toEqual([]);
  });
}

test('control: Enter at the end of an empty paragraph Shift+Enter gave a line break, left and come back to', async ({ page }) => {
  await open(page, noteDocument('<w:p/>'), false);
  await caretAtEnd(page, 1);
  await page.keyboard.press('Shift+Enter');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await caretAtEnd(page, 1);
  await page.keyboard.press('Enter');
  const { paragraphs, failures } = await saved(page, 'p:body:');
  expect(paragraphs.map((p) => p.text)).toEqual(['Lead here', '\n', '']);
  expect(failures).toEqual([]);
});

// A list item stays as the page shows it when its edit commits: emptied, it then goes in from its start, without the
// space typed before its new text.
test('control: Enter after typing a space and text into a list item emptied and left', async ({ page }) => {
  await open(page, noteDocument('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
    + `${run('abc')}</w:p>`), false);
  await caretAtEnd(page, 1);
  for (let n = 0; n < 3; n++) await page.keyboard.press('Backspace');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await caretAtEnd(page, 1);
  await page.keyboard.type(' x');
  await page.keyboard.press('Enter');
  const { paragraphs, failures } = await saved(page, 'li:body:');
  expect(paragraphs.map((p) => p.text)).toEqual(['1. x', '2.']);
  expect(failures).toEqual([]);
});

// ArrowDown on the body's last paragraph stays in the body, as in Word: a note is a story of its own (#1928).
test('ArrowDown at the end of the body\'s last paragraph does not move into a note', async ({ page }) => {
  await open(page, noteDocument(), false);
  await select(page, 'Lead', ' here');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('X');
  expect((await saved(page, 'p:body:')).paragraphs.map((p) => p.text)).toEqual(['Lead hereX']);
  expect((await saved(page, 'p:fn:')).paragraphs.map((p) => p.text)).toEqual([' A note. alpha beta']);
});

// In page view a page's notes come after its last paragraph: ArrowDown there goes on to the next page's first paragraph.
test('in page view, ArrowDown from the last paragraph of a page with a note goes to the next page\'s first paragraph', async ({ page }) => {
  await open(page, noteDocument(`<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${run('Second page')}</w:p>`), true);
  await select(page, 'Lead', ' here');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('X');
  const body = (await saved(page, 'p:body:')).paragraphs.map((p) => p.text);
  expect(body[0]).toBe('Lead here');
  expect(body[1]).toContain('X');
  expect((await saved(page, 'p:fn:')).paragraphs.map((p) => p.text)).toEqual([' A note. alpha beta']);
});
