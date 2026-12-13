import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// Shift+Enter just before content that shows but holds no place for the caret (a tracked deletion shown inline, a field
// shown as one non-editable atom, a note or comment mark, a deleted paragraph mark) made Chromium insert a second break
// to hold the caret on the new line, and the editor saved both (issues #1912, #1914). One Shift+Enter is one w:br.

const REV = 'w:author="Counsel A" w:date="2026-05-01T09:00:00Z"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const deleted = (id: number, text: string) => `<w:del w:id="${id}" ${REV}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const fldChar = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (text: string) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
/** `{ IF { MERGEFIELD Pennant } = "none" "" "flag" }`, the merged value `blue`, showing `shown`: a field atom. */
const ifField = (shown: string) => fldChar('begin') + code(' IF ') + fldChar('begin') + code(' MERGEFIELD Pennant ')
  + fldChar('separate') + run('blue') + fldChar('end') + code(' = "none" "" "flag" ') + fldChar('separate')
  + (shown ? run(shown) : '') + fldChar('end');
/** `{ MERGEFIELD Pennant }` showing `shown`: a field whose result is ordinary text, no atom. */
const mergeField = (shown: string) => fldChar('begin') + code(' MERGEFIELD Pennant ') + fldChar('separate') + run(shown) + fldChar('end');

/** A package whose body is `paragraph` then `Other paragraph`, with one footnote (id 1) and one comment (id 5); and, when
 *  `header` is given, a header of three paragraphs whose middle one is an item of a numbered list holding `header`. */
function docx(paragraph: string, header = ''): Uint8Array {
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + type('document', 'document.main') + type('footnotes', 'footnotes') + type('comments', 'comments')
      + (header ? type('header1', 'header') + type('numbering', 'numbering') : '') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + rel('rNotes', 'footnotes', 'footnotes.xml') + rel('rComments', 'comments', 'comments.xml')
      + (header ? rel('rHeader', 'header', 'header1.xml') + rel('rNumbering', 'numbering', 'numbering.xml') : '') + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${paragraph}`
      + `<w:p>${run('Other paragraph')}</w:p>${header ? '<w:sectPr><w:headerReference w:type="default" r:id="rHeader"/></w:sectPr>' : '<w:sectPr/>'}`
      + '</w:body></w:document>',
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${run(' The note.')}</w:p></w:footnote></w:footnotes>`,
    'word/comments.xml': `<w:comments xmlns:w="${W_NS}"><w:comment w:id="5" w:author="Ann" w:date="2026-01-01T00:00:00Z">`
      + `<w:p>${run('A remark')}</w:p></w:comment></w:comments>`,
  };
  if (header) {
    parts['word/header1.xml'] = `<w:hdr xmlns:w="${W_NS}"><w:p>${run('First header line')}</w:p>`
      + `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${header}</w:p>`
      + `<w:p>${run('Last header line')}</w:p></w:hdr>`;
    parts['word/numbering.xml'] = `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">`
      + '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>'
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
  }
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

/** Open `paragraph` in the editor (tracked changes shown inline when `tracked`) with the caret just after `after`, or at
 *  the paragraph's start when `after` is empty. With `header` (see `docx`), the header is shown for editing and the caret
 *  goes into its paragraph holding `after`. */
async function open(page: Page, paragraph: string, after: string, tracked = false, paginated = false, header = '') {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, after, tracked, paginated, header }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus, {
      ...(tracked ? { trackedChanges: 1 } : {}), ...(paginated ? { paginated: true } : {}), ...(header ? { headerFooter: true } : {}),
      onEditFailed: (failure: unknown) => w.failures.push(failure),
    });
    const block = header
      ? Array.from(container.querySelectorAll<HTMLElement>('[data-hf-anchor]')).find((el) => (el.textContent ?? '').includes(after))!
      : container.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
    w.block = block;
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(true);
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node && after; node = walker.nextNode()) {
      const at = (node.textContent ?? '').indexOf(after);
      if (at < 0) continue;
      range.setStart(node, at + after.length);
      range.collapse(true);
      break;
    }
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { bytes: Array.from(docx(paragraph, header)), after, tracked, paginated, header: !!header });
}

/** Blur, then read the saved first paragraph: its text with `|` for each w:br, `⟦ ⟧` around each field (its code left
 *  out), `-[…]` for deleted text and `^fn` / `^cm` for a note or comment reference; whether its XML holds a direction
 *  mark; and the edit failures reported. */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const id = Object.keys(session.project().anchorIndex).find((anchor) => /^(p|li):/.test(anchor))!;
      const raw: string = session.raw.getXml(id);
      let text = '';
      for (const el of Array.from(new DOMParser().parseFromString(raw, 'application/xml').getElementsByTagNameNS(W, '*'))) {
        const type = el.getAttributeNS(W, 'fldCharType');
        text += el.localName === 't' ? el.textContent
          : el.localName === 'delText' ? `-[${el.textContent}]`
          : el.localName === 'br' ? '|'
          : el.localName === 'fldChar' ? (type === 'begin' ? '⟦' : type === 'end' ? '⟧' : '')
          : el.localName === 'footnoteReference' ? '^fn'
          : el.localName === 'commentReference' ? '^cm' : '';
      }
      return { text, directionMark: /[‎‏]/.test(raw), failures: w.failures.length };
    } finally {
      session.close();
    }
  });
}

const pennant = run('Pennant ');
const keepThis = run('Keep this') + deleted(1, ' tail');

// Issue #1912: before a tracked deletion at the paragraph's end. Issue #1914: before a field atom that shows text, or has
// text after it. Controls: with nothing after the caret, and before a field that is no atom, Chromium writes one break.
const rows: { name: string; paragraph: string; after: string; tracked?: boolean; type?: string; expected: string }[] = [
  { name: 'before a tracked deletion at the end', paragraph: keepThis, after: 'Keep this', tracked: true, expected: 'Keep this|-[ tail]' },
  { name: 'before a tracked deletion at the end, then typing', paragraph: keepThis, after: 'Keep this', tracked: true, type: 'X', expected: 'Keep this|X-[ tail]' },
  { name: 'after an emoji, before a tracked deletion, then typing', paragraph: run('Smile\u{1F600}') + deleted(2, ' gone'), after: 'Smile\u{1F600}', tracked: true, type: 'X', expected: 'Smile\u{1F600}|X-[ gone]' },
  { name: 'before a field atom showing text', paragraph: pennant + ifField('flag'), after: 'Pennant ', expected: 'Pennant |⟦⟦blue⟧flag⟧' },
  { name: 'before a field atom showing text, then typing', paragraph: pennant + ifField('flag'), after: 'Pennant ', type: 'z', expected: 'Pennant |z⟦⟦blue⟧flag⟧' },
  { name: 'before a field atom with text after it, then typing', paragraph: pennant + ifField('flag') + run(' ahead'), after: 'Pennant ', type: 'z', expected: 'Pennant |z⟦⟦blue⟧flag⟧ ahead' },
  { name: 'before a field atom showing nothing, with text after it', paragraph: pennant + ifField('') + run(' ahead'), after: 'Pennant ', expected: 'Pennant |⟦⟦blue⟧⟧ ahead' },
  { name: 'before a footnote reference at the end, then typing', paragraph: run('Noted') + '<w:r><w:footnoteReference w:id="1"/></w:r>', after: 'Noted', type: 'z', expected: 'Noted|z^fn' },
  { name: 'before a comment reference at the end', paragraph: '<w:commentRangeStart w:id="5"/>' + run('Remarked') + '<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>', after: 'Remarked', expected: 'Remarked|^cm' },
  { name: 'before a deleted paragraph mark, then typing', paragraph: `<w:pPr><w:rPr><w:del w:id="7" ${REV}/></w:rPr></w:pPr>` + run('Joined'), after: 'Joined', tracked: true, type: 'z', expected: 'Joined|z' },
  { name: 'control: at the end of a paragraph with nothing after the caret, then typing', paragraph: run('Plain control paragraph.'), after: 'paragraph.', type: 'X', expected: 'Plain control paragraph.|X' },
  { name: 'control: before a field that is no atom, then typing', paragraph: pennant + mergeField('flag'), after: 'Pennant ', type: 'z', expected: 'Pennant |z⟦flag⟧' },
  { name: 'control: inside text before a field atom showing nothing', paragraph: pennant + ifField(''), after: 'Pen', expected: 'Pen|nant ⟦⟦blue⟧⟧' },
];

for (const row of rows) {
  test(`Shift+Enter ${row.name} saves one line break`, async ({ page }) => {
    await open(page, `<w:p>${row.paragraph}</w:p>`, row.after, row.tracked);
    await page.keyboard.press('Shift+Enter');
    if (row.type) await page.keyboard.type(row.type);
    expect(await saved(page)).toEqual({ text: row.expected, directionMark: false, failures: 0 });
  });
}

// The page view lays the paragraph's lines out itself.
for (const row of [rows[1], rows[4]]) {
  test(`in page view, Shift+Enter ${row.name} saves one line break`, async ({ page }) => {
    await open(page, `<w:p>${row.paragraph}</w:p>`, row.after, row.tracked, true);
    await page.keyboard.press('Shift+Enter');
    if (row.type) await page.keyboard.type(row.type);
    expect(await saved(page)).toEqual({ text: row.expected, directionMark: false, failures: 0 });
  });
}

test('the page shows the field atom on the line Shift+Enter starts, where the caret is', async ({ page }) => {
  await open(page, `<w:p>${pennant}${ifField('flag')}</w:p>`, 'Pennant ');
  await page.keyboard.press('Shift+Enter');
  const lines = await page.evaluate(() => {
    const block = (window as any).block as HTMLElement;
    const caret = window.getSelection()!.getRangeAt(0).getClientRects()[0];
    const atom = block.querySelector('[data-field]')!.getBoundingClientRect();
    const text = document.createRange();
    text.selectNodeContents(block.querySelector('span')!.firstChild!);
    return { atomBelowText: atom.top > text.getClientRects()[0].bottom - 1, caretOnAtomLine: Math.abs(caret.top - atom.top) < 4 };
  });
  expect(lines).toEqual({ atomBelowText: true, caretOnAtomLine: true });
});

// Keys on the line Shift+Enter starts act as they would beside a break, not on the invisible mark that holds the caret.
const keyRows: { name: string; paragraph: string; after: string; tracked?: boolean; keys: string[]; type: string; expected: string }[] = [
  { name: 'Backspace takes the break before a field atom', paragraph: pennant + ifField('flag'), after: 'Pennant ', keys: ['Backspace'], type: 'q', expected: 'Pennant q⟦⟦blue⟧flag⟧' },
  { name: 'Backspace takes the break before a tracked deletion', paragraph: keepThis, after: 'Keep this', tracked: true, keys: ['Backspace'], type: 'q', expected: 'Keep thisq-[ tail]' },
  { name: 'Backspace takes the break before a field atom showing nothing', paragraph: pennant + ifField('') + run(' ahead'), after: 'Pennant ', keys: ['Backspace'], type: 'q', expected: 'Pennant q⟦⟦blue⟧⟧ ahead' },
  { name: 'Backspace takes the break before a comment reference', paragraph: '<w:commentRangeStart w:id="5"/>' + run('Remarked') + '<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>', after: 'Remarked', keys: ['Backspace'], type: 'q', expected: 'Remarkedq^cm' },
  { name: 'a typed character and two Backspaces take the character and the break', paragraph: pennant + ifField('flag'), after: 'Pennant ', keys: ['z', 'Backspace', 'Backspace'], type: 'q', expected: 'Pennant q⟦⟦blue⟧flag⟧' },
  { name: 'ArrowLeft reaches the end of the line before, where Delete takes the break and keeps the field', paragraph: pennant + ifField('flag'), after: 'Pennant ', keys: ['ArrowLeft', 'Delete'], type: 'q', expected: 'Pennant q⟦⟦blue⟧flag⟧' },
  { name: 'ArrowLeft reaches the end of the line before a footnote reference, where Delete takes the break', paragraph: run('Noted') + '<w:r><w:footnoteReference w:id="1"/></w:r>', after: 'Noted', keys: ['ArrowLeft', 'Delete'], type: 'q', expected: 'Notedq^fn' },
  { name: 'ArrowLeft and ArrowRight come back to the new line', paragraph: keepThis, after: 'Keep this', tracked: true, keys: ['ArrowLeft', 'ArrowRight'], type: 'z', expected: 'Keep this|z-[ tail]' },
  { name: 'a second Shift+Enter is a second break', paragraph: pennant + ifField('flag'), after: 'Pennant ', keys: ['Shift+Enter'], type: 'z', expected: 'Pennant ||z⟦⟦blue⟧flag⟧' },
  // The text typed on the new line, selected back to the line's start and deleted, takes the mark with it; the next
  // text still goes on the new line.
  { name: 'text typed on the new line, selected to the line start and deleted, is replaced on that line', paragraph: keepThis, after: 'Keep this', tracked: true, keys: ['type:abc', 'Shift+Home', 'Backspace'], type: 'q', expected: 'Keep this|q-[ tail]' },
  { name: 'text typed on the new line before a field atom, selected to the line start and deleted, is replaced on that line', paragraph: pennant + ifField('flag'), after: 'Pennant ', keys: ['type:abc', 'Shift+Home', 'Backspace'], type: 'q', expected: 'Pennant |q⟦⟦blue⟧flag⟧' },
  { name: 'text typed on the new line, selected to the line start and cut, is replaced on that line', paragraph: keepThis, after: 'Keep this', tracked: true, keys: ['type:abc', 'Shift+Home', 'Control+x'], type: 'q', expected: 'Keep this|q-[ tail]' },
  { name: 'text typed on the new line before a field atom, selected to the line start and cut, is replaced on that line', paragraph: pennant + ifField('flag'), after: 'Pennant ', keys: ['type:abc', 'Shift+Home', 'Control+x'], type: 'q', expected: 'Pennant |q⟦⟦blue⟧flag⟧' },
  { name: 'Delete at the start of the new line takes the first character typed there', paragraph: pennant + ifField('flag'), after: 'Pennant ', keys: ['type:abc', 'Home', 'Delete'], type: 'q', expected: 'Pennant |qbc⟦⟦blue⟧flag⟧' },
];

for (const row of keyRows) {
  test(`after Shift+Enter, ${row.name}`, async ({ page }) => {
    await open(page, `<w:p>${row.paragraph}</w:p>`, row.after, row.tracked);
    await page.keyboard.press('Shift+Enter');
    for (const key of row.keys) await (key.startsWith('type:') ? page.keyboard.type(key.slice(5)) : page.keyboard.press(key));
    await page.keyboard.type(row.type);
    expect(await saved(page)).toEqual({ text: row.expected, directionMark: false, failures: 0 });
  });
}

// A paragraph that showed nothing but a deletion commits from its start; its break alone used to go through markdown,
// which lost it. (Typed text after the break goes after the deletion, as every rewrite of such a paragraph puts it.)
test('Shift+Enter in a paragraph whose only text is deleted saves one line break, before the deleted text', async ({ page }) => {
  await open(page, `<w:p>${deleted(1, 'Gone')}</w:p>`, '', true);
  await page.keyboard.press('Shift+Enter');
  expect(await saved(page)).toEqual({ text: '|-[Gone]', directionMark: false, failures: 0 });
});

// (Where the break and the text go beside the deleted text is the rewrite's, as in a paragraph that was empty.)
test('Shift+Enter and typing in a paragraph whose only text is deleted save one line break and no direction mark', async ({ page }) => {
  await open(page, `<w:p>${deleted(1, 'Gone')}</w:p>`, '', true);
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type('z');
  const result = await saved(page);
  expect({ ...result, text: result.text.replace('-[Gone]', '') }).toEqual({ text: '|z', directionMark: false, failures: 0 });
});

// The mark that holds the caret is the editor's; a direction mark the user enters is text, and is saved.
test('control: a direction mark typed into an empty paragraph is saved', async ({ page }) => {
  await open(page, '<w:p/>', '');
  await page.keyboard.insertText('a\u200Eb');
  expect(await saved(page)).toEqual({ text: 'a\u200Eb', directionMark: true, failures: 0 });
});

test('Shift+Enter in an empty paragraph saves its line break', async ({ page }) => {
  await open(page, '<w:p/>', '');
  await page.keyboard.press('Shift+Enter');
  expect(await saved(page)).toEqual({ text: '|', directionMark: false, failures: 0 });
});

// In a right-to-left paragraph the converter's own right-to-left mark after the text holds the caret on the new line.
test('in a right-to-left paragraph, Shift+Enter before a field atom and typing save one line break', async ({ page }) => {
  await open(page, `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">\u05D3\u05D2\u05DC </w:t></w:r>${ifField('flag')}</w:p>`, '\u05D3\u05D2\u05DC ');
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type('z');
  expect(await saved(page)).toEqual({ text: '\u05D3\u05D2\u05DC |z⟦⟦blue⟧flag⟧', directionMark: false, failures: 0 });
});

// The mark that holds the caret on the new line is the editor's, wherever text typed on that line lands beside it: after
// Home, or after ArrowLeft and ArrowRight back to the line, and in a paragraph that commits whole from its start.
const besideMarkRows: { name: string; paragraph: string; after?: string; tracked?: boolean; keys: string[]; leftOut: string; expected: string }[] = [
  { name: 'text typed after Home, in a paragraph whose only text is deleted', paragraph: deleted(1, 'Gone'), tracked: true,
    keys: ['Shift+Enter', 'type:def', 'Home', 'type:X'], leftOut: '-[Gone]', expected: '|Xdef' },
  { name: 'text typed after ArrowLeft and ArrowRight, in a paragraph whose only text is deleted', paragraph: deleted(1, 'Gone'), tracked: true,
    keys: ['Shift+Enter', 'ArrowLeft', 'ArrowRight', 'type:Z'], leftOut: '-[Gone]', expected: '|Z' },
  { name: 'text typed after Home, in a paragraph holding only a footnote reference', paragraph: '<w:r><w:footnoteReference w:id="1"/></w:r>',
    keys: ['type:abc', 'Shift+Enter', 'type:def', 'Home', 'type:X'], leftOut: '^fn', expected: 'abc|Xdef' },
  { name: 'control: text typed after Home, before a field atom', paragraph: pennant + ifField('flag'), after: 'Pennant ',
    keys: ['Shift+Enter', 'type:def', 'Home', 'type:X'], leftOut: '', expected: 'Pennant |Xdef⟦⟦blue⟧flag⟧' },
];

for (const row of besideMarkRows) {
  test(`on the line Shift+Enter starts, ${row.name}, is saved without the mark that holds the caret`, async ({ page }) => {
    await open(page, `<w:p>${row.paragraph}</w:p>`, row.after ?? '', row.tracked);
    for (const key of row.keys) await (key.startsWith('type:') ? page.keyboard.type(key.slice(5)) : page.keyboard.press(key));
    const result = await saved(page);
    expect({ ...result, text: result.text.replace(row.leftOut, '') }).toEqual({ text: row.expected, directionMark: false, failures: 0 });
  });
}

// The mark stays in the page while text is typed beside it, as the browser's own typing and undo record it: a second
// Shift+Enter after one character is a second break, and the browser's undo takes back what was typed.
test('after Shift+Enter and one character, a second Shift+Enter is a second line break', async ({ page }) => {
  await open(page, `<w:p>${pennant + ifField('flag')}</w:p>`, 'Pennant ');
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type('x');
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type('y');
  expect(await saved(page)).toEqual({ text: 'Pennant |x|y⟦⟦blue⟧flag⟧', directionMark: false, failures: 0 });
});

test('the browser\'s own undo takes back text typed on the line Shift+Enter starts', async ({ page }) => {
  await open(page, `<w:p>${pennant + ifField('flag')}</w:p>`, 'Pennant ');
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type('abc');
  await page.evaluate(() => document.execCommand('undo'));
  expect(await saved(page)).toEqual({ text: 'Pennant |⟦⟦blue⟧flag⟧', directionMark: false, failures: 0 });
});

// What a copy of the text typed on the new line puts on the clipboard: the text, without the mark that held the caret.
for (const [name, paragraph, after, tracked] of [
  ['before a tracked deletion', keepThis, 'Keep this', true],
  ['before a field atom', pennant + ifField('flag'), 'Pennant ', false],
] as const) {
  test(`a copy of text typed on the line Shift+Enter starts ${name} holds no direction mark`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, `<w:p>${paragraph}</w:p>`, after, tracked);
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type('def');
    await page.keyboard.press('Shift+Home');
    await page.keyboard.press('Control+c');
    const copied = await page.evaluate(async () => {
      const [item] = await navigator.clipboard.read();
      const read = async (type: string) => item.types.includes(type) ? (await item.getType(type)).text() : '';
      return { text: await read('text/plain'), html: await read('text/html') };
    });
    expect(copied.text).toBe('def');
    expect(copied.html).not.toMatch(/[\u200E\u200F]/);
  });
}

// A copy reaching across the line break Shift+Enter made, pasted into another paragraph, keeps the break there.
for (const [name, paragraph, after, tracked, expected] of [
  ['before a tracked deletion', keepThis, 'Keep this', true, 'Other paragraphKeep this|def'],
  ['before a field atom', pennant + ifField('flag'), 'Pennant ', false, 'Other paragraphPennant |def'],
] as const) {
  test(`a copy across the line break Shift+Enter makes ${name}, pasted, keeps the break`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, `<w:p>${paragraph}</w:p>`, after, tracked);
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type('def');
    await page.evaluate(() => {
      const selection = window.getSelection()!;
      const caret = selection.getRangeAt(0);
      selection.setBaseAndExtent((window as any).block, 0, caret.endContainer, caret.endOffset);
    });
    const errors: string[] = [];
    page.on('pageerror', (error) => errors.push(String(error)));
    await page.keyboard.press('Control+c');
    // The editor's own copy, with no mark: the browser's would carry it.
    expect(await page.evaluate(async () => {
      const [item] = await navigator.clipboard.read();
      return `${await (await item.getType('text/plain')).text()}${await (await item.getType('text/html')).text()}`;
    })).not.toMatch(/[\u200E\u200F]/);
    await page.evaluate(() => {
      const other = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
        .find((block) => (block.textContent ?? '').includes('Other paragraph'))!;
      other.focus();
      const walker = document.createTreeWalker(other, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const at = (node.textContent ?? '').indexOf('Other paragraph');
        if (at >= 0) window.getSelection()!.collapse(node, at + 'Other paragraph'.length);
      }
    });
    await page.keyboard.press('Control+v');
    await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
    expect(await page.evaluate(() => {
      const w = window as any;
      const session = w.Docxodus.openTypedSession(w.editor.save());
      try {
        const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const id = Object.keys(session.project().anchorIndex).find((anchor: string) => session.raw.getXml(anchor).includes('Other paragraph'))!;
        const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
        return Array.from(doc.getElementsByTagNameNS(W, '*'))
          .map((el) => el.localName === 't' ? el.textContent : el.localName === 'br' ? '|' : '').join('');
      } finally {
        session.close();
      }
    })).toBe(expected);
    expect(errors).toEqual([]);
  });
}

test('a cut of text typed on the line Shift+Enter starts holds no direction mark, and the line keeps its break', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${keepThis}</w:p>`, 'Keep this', true);
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type('def');
  await page.keyboard.press('Shift+Home');
  await page.keyboard.press('Control+x');
  const copied = await page.evaluate(async () => {
    const [item] = await navigator.clipboard.read();
    const read = async (type: string) => item.types.includes(type) ? (await item.getType(type)).text() : '';
    return { text: await read('text/plain'), html: await read('text/html') };
  });
  expect(copied.text).toBe('def');
  expect(copied.html).not.toMatch(/[\u200E\u200F]/);
  await page.keyboard.type('q');
  expect(await saved(page)).toEqual({ text: 'Keep this|q-[ tail]', directionMark: false, failures: 0 });
});

// Text an IME composes on that line in front of the mark (after ArrowLeft and ArrowRight) takes its place too: as the
// composition ends, and in a commit made while it is under way.

/** Compose `text` at the caret as an IME's last input arrives: in the text node, while the composition is under way;
 *  then end the composition when `end`. */
async function composeAtCaret(page: Page, text: string, end: boolean) {
  await page.evaluate(({ text, end }) => {
    const block: HTMLElement = (window as any).block;
    const selection = window.getSelection()!;
    const node = selection.focusNode as Text, offset = selection.focusOffset;
    block.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }));
    node.insertData(offset, text);
    selection.collapse(node, offset + text.length);
    block.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: text, isComposing: true }));
    if (end) block.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: text }));
  }, { text, end });
}

test('a copy of text an IME composed on the line Shift+Enter starts, in front of the mark, holds no direction mark', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${keepThis}</w:p>`, 'Keep this', true);
  for (const key of ['Shift+Enter', 'ArrowLeft', 'ArrowRight']) await page.keyboard.press(key);
  await composeAtCaret(page, '仮名', true);
  // The whole line: the composed text, and the mark after it while it is there.
  await page.keyboard.press('Home');
  await page.keyboard.press('Shift+End');
  await page.keyboard.press('Control+c');
  const copied = await page.evaluate(() => navigator.clipboard.readText());
  expect(copied).toContain('仮名');
  expect(copied).not.toMatch(/[\u200E\u200F]/);
});

test('text an IME is still composing in front of the mark as the paragraph is left is saved without the mark', async ({ page }) => {
  await open(page, `<w:p>${deleted(1, 'Gone')}</w:p>`, '', true);
  for (const key of ['Shift+Enter', 'ArrowLeft', 'ArrowRight']) await page.keyboard.press(key);
  await composeAtCaret(page, '仮名', false);
  const result = await saved(page);
  expect({ ...result, text: result.text.replace('-[Gone]', '') }).toEqual({ text: '|仮名', directionMark: false, failures: 0 });
});

/** Blur, then read each saved paragraph's text of `story` (`body`, or `hdr1` for the header) as `saved` reads the first's,
 *  with `→` for each w:tab, flagged when its XML holds a direction mark. */
async function savedTexts(page: Page, story = 'body') {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate((story) => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      return Object.keys(session.project().anchorIndex).filter((anchor) => new RegExp(`^(p|li):${story}:`).test(anchor)).map((id) => {
        const raw: string = session.raw.getXml(id);
        const text = Array.from(new DOMParser().parseFromString(raw, 'application/xml').getElementsByTagNameNS(W, '*'))
          .map((el) => {
            const type = el.getAttributeNS(W, 'fldCharType');
            return el.localName === 't' ? el.textContent
              : el.localName === 'delText' ? `-[${el.textContent}]`
              : el.localName === 'tab' && el.parentElement?.localName === 'r' ? '→'
              : el.localName === 'br' ? '|'
              : el.localName === 'fldChar' ? (type === 'begin' ? '⟦' : type === 'end' ? '⟧' : '') : '';
          }).join('');
        return /[‎‏]/.test(raw) ? `${text} (direction mark)` : text;
      });
    } finally {
      session.close();
    }
  }, story);
}

// Issue #1926: Enter just before a tracked deletion shown inline starts a paragraph whose text starts with the deletion.
// Word puts the caret before the deletion, and so does the editor: text typed next is saved before the deleted text. The
// caret went to the end of a paragraph showing nothing else, and after the deletion in one with text after it; a link
// that starts with the deletion is looked into. Controls: before text that is not deleted, in a link or not.
const link = (content: string) => `<w:hyperlink w:anchor="Target">${content}</w:hyperlink>`;
const enterRows = [
  { name: 'before a tracked deletion at the end', paragraph: keepThis, second: 'z-[ tail]' },
  { name: 'before a tracked deletion with text after it', paragraph: run('Keep this') + deleted(1, ' old') + run(' rest'), second: 'z-[ old] rest' },
  { name: 'before a link that starts with a tracked deletion', paragraph: run('Keep this') + link(deleted(1, ' old') + run(' rest')), second: 'z-[ old] rest' },
  { name: 'control: before text that is not deleted', paragraph: run('Keep this tail'), second: 'z tail' },
  { name: 'control: before a link that starts with text', paragraph: run('Keep this') + link(run(' rest')), second: 'z rest' },
];
for (const row of enterRows) {
  for (const paginated of [false, true]) {
    test(`${paginated ? 'in page view, ' : ''}Enter ${row.name}, then typing, saves the text at the new paragraph's start`, async ({ page }) => {
      await open(page, `<w:p>${row.paragraph}</w:p>`, 'Keep this', true, paginated);
      await page.keyboard.press('Enter');
      await page.keyboard.type('z');
      expect(await savedTexts(page)).toEqual(['Keep this', row.second, 'Other paragraph']);
      expect(await page.evaluate(() => (window as any).failures.length)).toBe(0);
    });
  }
}

// In a header's list item too. Enter there draws the whole header again, as a list's numbers may move on, and that put
// the caret at the end of the header's last paragraph, before a deletion or not: it goes to the new item's start. Control:
// in a header paragraph that is no list item, which is not drawn again.
const headerRows = [
  { name: 'list item just before a tracked deletion', after: 'Keep this', item: run('Keep this') + deleted(1, ' old') + run(' rest'),
    expected: ['First header line', 'Keep this', 'z-[ old] rest', 'Last header line'] },
  { name: 'list item before text that is not deleted', after: 'Keep this', item: run('Keep this tail'),
    expected: ['First header line', 'Keep this', 'z tail', 'Last header line'] },
  { name: 'paragraph that is no list item (control)', after: 'First', item: run('Keep this tail'),
    expected: ['First', 'z header line', 'Keep this tail', 'Last header line'] },
];
for (const row of headerRows) {
  test(`Enter in a header's ${row.name}, then typing, saves the text at the new paragraph's start`, async ({ page }) => {
    await open(page, `<w:p>${run('Body text')}</w:p>`, row.after, true, false, row.item);
    await page.keyboard.press('Enter');
    await page.keyboard.type('z');
    expect(await savedTexts(page, 'hdr1')).toEqual(row.expected);
    expect(await page.evaluate(() => (window as any).failures.length)).toBe(0);
  });
}

// Controls: the session moves the deletion into the new paragraph whichever side of it the caret was on, so after Enter
// just after the deletion (at the start of the text after it, or at the paragraph's end after End) text typed next stays
// after the deleted text.
test('Enter just after a tracked deletion with text after it, then typing, saves the text after the deleted text', async ({ page }) => {
  await open(page, `<w:p>${run('Keep this')}${deleted(1, ' old')}${run('Rest')}</w:p>`, '', true);
  await page.evaluate(() => {
    const walker = document.createTreeWalker((window as any).block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode())
      if ((node.textContent ?? '').startsWith('Rest')) return window.getSelection()!.collapse(node, 0);
  });
  await page.keyboard.press('Enter');
  await page.keyboard.type('z');
  expect(await savedTexts(page)).toEqual(['Keep this', '-[ old]zRest', 'Other paragraph']);
});

test('End and Enter on a paragraph ending in a tracked deletion, then typing, save the text after the deleted text', async ({ page }) => {
  await open(page, `<w:p>${keepThis}</w:p>`, 'Keep', true);
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  await page.keyboard.type('z');
  expect(await savedTexts(page)).toEqual(['Keep this', '-[ tail]z', 'Other paragraph']);
});
// Issue #1928: Tab just before such content types a tab, and the caret goes after it. Chromium typed the next character
// before the tab, unless a direction mark holds the caret after it, as after Shift+Enter. ArrowRight across a tab there
// puts the caret in the same place. Control: before text that is not deleted.
const tabRows: { name: string; paragraph: string; after: string; tracked?: boolean; expected: string }[] = [
  { name: 'before a field atom', paragraph: pennant + ifField('flag'), after: 'Pennant ', expected: 'Pennant →z⟦⟦blue⟧flag⟧' },
  { name: 'before a tracked deletion at the end', paragraph: keepThis, after: 'Keep this', tracked: true, expected: 'Keep this→z-[ tail]' },
  { name: 'control: before text that is not deleted', paragraph: run('Keep this tail'), after: 'Keep this', expected: 'Keep this→z tail' },
];
for (const row of tabRows) {
  test(`Tab ${row.name}, then typing, saves the text after the tab`, async ({ page }) => {
    await open(page, `<w:p>${row.paragraph}</w:p>`, row.after, row.tracked);
    await page.keyboard.press('Tab');
    await page.keyboard.type('z');
    expect(await savedTexts(page)).toEqual([row.expected, 'Other paragraph']);
    expect(await page.evaluate(() => (window as any).failures.length)).toBe(0);
  });
}

test('ArrowRight across a tab just before a field atom, then typing, saves the text after the tab', async ({ page }) => {
  await open(page, `<w:p>${run('Pennant')}<w:r><w:tab/></w:r>${ifField('flag')}</w:p>`, 'Pennant');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.type('z');
  expect(await savedTexts(page)).toEqual(['Pennant→z⟦⟦blue⟧flag⟧', 'Other paragraph']);
});

// Issue #1928: text typed into an empty paragraph goes in from its start, as markdown, where a break at the paragraph's
// end is lost: a Shift+Enter after it was saved as two spaces. Control: a break with text after it.
for (const [after, expected] of [['', 'abc|'], ['def', 'abc|def']]) {
  test(`typing, Shift+Enter${after ? ' and more typing' : ''} in an empty paragraph save the text and its line break`, async ({ page }) => {
    await open(page, '<w:p/>', '');
    await page.keyboard.type('abc');
    await page.keyboard.press('Shift+Enter');
    if (after) await page.keyboard.type(after);
    expect(await saved(page)).toEqual({ text: expected, directionMark: false, failures: 0 });
  });
}

// A space typed on the line after that break does not save the break twice (a review of the fix).
test('typing, Shift+Enter and a space in an empty paragraph save one line break', async ({ page }) => {
  await open(page, '<w:p/>', '');
  await page.keyboard.type('abc');
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type(' ');
  const { text, failures } = await saved(page);
  expect(text.startsWith('abc|')).toBe(true);
  expect(text.split('|').length - 1).toBe(1);
  expect(failures).toBe(0);
});

// ArrowDown at the end of a paragraph that ends with a field shown as one atom moves into the next paragraph too: the
// line is read from the field's box, as the last character, inside it, has none of its own (a review of the fix).
// Controls: ArrowUp at the start of one that starts with it, and a paragraph that ends in text.
test('ArrowDown at the end of a paragraph ending in a field atom moves into the next paragraph', async ({ page }) => {
  await open(page, `<w:p>${pennant}${ifField('flag')}</w:p>`, 'Pennant ');
  await page.keyboard.press('End');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('z');
  const [first, second] = await savedTexts(page);
  expect(first).toBe('Pennant ⟦⟦blue⟧flag⟧');
  expect(second.replace('z', '')).toBe('Other paragraph');
  expect(second).toContain('z');
});

test('control: ArrowUp at the start of a paragraph starting with a field atom moves into the paragraph above', async ({ page }) => {
  await open(page, `<w:p>${run('Above it all')}</w:p><w:p>${ifField('flag')}${run(' after')}</w:p>`, 'Above it all');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Home');
  await page.keyboard.press('ArrowUp');
  await page.keyboard.type('z');
  const [first, second] = await savedTexts(page);
  expect(first.replace('z', '')).toBe('Above it all');
  expect(first).toContain('z');
  expect(second).toBe('⟦⟦blue⟧flag⟧ after');
});

test('control: ArrowDown at the end of a paragraph ending in text after a field atom moves into the next paragraph', async ({ page }) => {
  await open(page, `<w:p>${pennant}${ifField('flag')}${run(' ahead')}</w:p>`, 'Pennant ');
  await page.keyboard.press('End');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('z');
  expect(await savedTexts(page)).toEqual(['Pennant ⟦⟦blue⟧flag⟧ ahead', 'Other paragraphz']);
});

// In page view, a paragraph split across pages goes on in a fragment of its own on the next page, which is no block:
// ArrowDown at the end of its first part, or ArrowUp into it from the paragraph after it, leaves the step to the browser
// rather than skip that fragment (a review of the fix). Control: an ordinary paragraph is still left.
const splitAcrossPages = `<w:p>${run('Alpha')}<w:r><w:br w:type="page"/></w:r>${run('Omega')}</w:p>`;
test('in page view, ArrowDown at the end of the first part of a split paragraph does not skip its second part', async ({ page }) => {
  await open(page, splitAcrossPages, 'Alpha', false, true);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('z');
  expect((await savedTexts(page))[1]).toBe('Other paragraph');
});

test('in page view, ArrowUp at the start of the paragraph after a split one does not skip the split one\'s second part', async ({ page }) => {
  await open(page, splitAcrossPages, 'Alpha', false, true);
  await page.evaluate(() => {
    const block = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((candidate) => (candidate.textContent ?? '').includes('Other paragraph'))!;
    block.focus();
    window.getSelection()!.collapse(document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode(), 0);
  });
  await page.keyboard.press('ArrowUp');
  await page.keyboard.type('z');
  expect((await savedTexts(page))[0].split('|')[0]).toBe('Alpha');
});

test('control: in page view, ArrowDown at the end of an ordinary paragraph moves into the next paragraph', async ({ page }) => {
  await open(page, `<w:p>${run('Alpha Omega')}</w:p>`, 'Alpha Omega', false, true);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('z');
  const [first, second] = await savedTexts(page);
  expect(first).toBe('Alpha Omega');
  expect(second.replace('z', '')).toBe('Other paragraph');
  expect(second).toContain('z');
});

// Going up from the end of a paragraph that ends with a field atom wrapping onto a second line, the caret is after the
// field, on its last line, not its first: ArrowUp stays in the paragraph (a review of the fix). Before it, the step
// moved on into the paragraph above, skipping the paragraph's first line.
const longField = ifField('flag of the realm that waves above the hills and valleys of the whole wide country, carried high by every rider in the parade');
test('ArrowUp at the end of a paragraph ending in a field atom over two lines stays in the paragraph', async ({ page }) => {
  await open(page, `<w:p>${run('Above it all')}</w:p><w:p>${run('See ')}${longField}</w:p>`, 'Above it all');
  const lines = await page.evaluate(() => {
    const block = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((candidate) => (candidate.textContent ?? '').startsWith('See'))!;
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    return new Set(Array.from(block.querySelector('[data-field]')!.getClientRects(), (box) => Math.round(box.top))).size;
  });
  expect(lines).toBeGreaterThan(1);
  await page.keyboard.press('ArrowUp');
  await page.keyboard.type('z');
  const texts = await savedTexts(page);
  expect(texts[0]).toBe('Above it all');
  expect(texts[1]).toContain('z');
});

// In page view, a paragraph that holds only a page break is drawn split too, with nothing on the next page to skip:
// ArrowUp from the paragraph after it moves on into it (a review of the fix).
test('in page view, ArrowUp at the start of the paragraph after a page-break paragraph moves up', async ({ page }) => {
  await open(page, `<w:p>${run('Alpha')}</w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p>${run('Omega')}</w:p>`, 'Alpha', false, true);
  await page.evaluate(() => {
    const block = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((candidate) => (candidate.textContent ?? '').includes('Omega'))!;
    block.focus();
    window.getSelection()!.collapse(document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode(), 0);
  });
  await page.keyboard.press('ArrowUp');
  await page.keyboard.type('z');
  const texts = await savedTexts(page);
  expect(texts[2]).toBe('Omega');
  expect(texts.slice(0, 2).join('')).toContain('z');
});

// A field shown as one atom whose result runs over the page break counts all of its text in the first part, though the
// rest shows on the next page: the second part is not skipped either (a review of the follow-up).
test('in page view, ArrowDown at the end of the first part of a split paragraph whose field runs over the break does not skip its second part', async ({ page }) => {
  await open(page, `<w:p>${run('Lead ')}${fldChar('begin')}${code(' IF ')}${fldChar('begin')}${code(' MERGEFIELD Pennant ')}`
    + `${fldChar('separate')}${run('blue')}${fldChar('end')}${code(' = "none" "" "flag" ')}${fldChar('separate')}${run('Alpha')}`
    + `<w:r><w:br w:type="page"/></w:r>${run('Omega')}${fldChar('end')}</w:p>`, 'Lead ', false, true);
  await page.evaluate(() => {
    const block = document.activeElement as HTMLElement;
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('z');
  expect((await savedTexts(page))[1]).toBe('Other paragraph');
});

// Text typed at the end of a split paragraph's first part, not yet committed, does not hide its second part.
test('in page view, ArrowDown after typing at the end of the first part of a split paragraph does not skip its second part', async ({ page }) => {
  await open(page, `<w:p>${run('Alpha')}<w:r><w:br w:type="page"/></w:r>${run('Om')}</w:p>`, 'Alpha', false, true);
  await page.keyboard.type('xyz');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('z');
  expect((await savedTexts(page))[1]).toBe('Other paragraph');
});

// Bold that an empty paragraph's mark gives the text typed into it stays on it, and the break at its end is kept too.
test('typing and Shift+Enter in an empty paragraph whose mark is bold save the bold text and its line break', async ({ page }) => {
  await open(page, '<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>', '');
  await page.keyboard.type('abc');
  await page.keyboard.press('Shift+Enter');
  expect(await saved(page)).toEqual({ text: 'abc|', directionMark: false, failures: 0 });
  expect(await page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(session.project().anchorIndex).find((anchor) => anchor.startsWith('p:body:'))!;
      return /<w:r\b[^>]*>\s*<w:rPr\b[^>]*>[\s\S]*?<w:b\b[\s\S]*?<w:t\b[^>]*>abc<\/w:t>/.test(session.raw.getXml(id));
    } finally {
      session.close();
    }
  })).toBe(true);
});

// The mark that holds the caret after a tab takes no key press of its own: ArrowLeft twice goes to the character before
// the tab, and ArrowRight twice back to after the tab.
test('Tab before a field atom, then ArrowLeft twice and ArrowRight twice, then typing, saves the text after the tab', async ({ page }) => {
  await open(page, `<w:p>${pennant}${ifField('flag')}</w:p>`, 'Pennant ');
  await page.keyboard.press('Tab');
  for (const key of ['ArrowLeft', 'ArrowLeft', 'ArrowRight', 'ArrowRight']) await page.keyboard.press(key);
  await page.keyboard.type('z');
  expect(await savedTexts(page)).toEqual(['Pennant →z⟦⟦blue⟧flag⟧', 'Other paragraph']);
});
