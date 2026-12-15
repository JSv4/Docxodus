import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// A word deletion takes a note citation inside the word off the page, but the session keeps the citation. The edit's
// commit on blur draws the block again from the session, which brings the citation back (issue #1924). A command that
// commits the block's typing in place first, before it acts elsewhere, did not: Ctrl+Y with nothing to redo, or a
// replacement in another paragraph. The page then showed one citation fewer than the session holds, and as the editor
// numbers citations by pairing the page's with the session's notes in order, every later citation showed the number and
// the link of the note before its own (issue #1940). Separately, a list item drawn again on its own in a package with no
// styles part was numbered as if it were its list's second item.

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const citation = (id: number) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const note = (id: number, text: string) =>
  `<w:footnote w:id="${id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>${run(` ${text}`)}</w:p></w:footnote>`;
const item = (content: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${content}</w:p>`;

/** `paragraphs` as a document body, with a lettered list (numId 1) and two notes; the styles part only with `styles`, and
 *  with `header` a default header holding that text. */
function docx(paragraphs: string, styles = true, header = ''): Uint8Array {
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>' + type('document', 'document.main')
      + (styles ? type('styles', 'styles') : '') + type('numbering', 'numbering') + type('footnotes', 'footnotes')
      + (header ? type('header1', 'header') : '') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + (styles ? rel('rStyles', 'styles', 'styles.xml') : '') + rel('rNum', 'numbering', 'numbering.xml')
      + rel('rNotes', 'footnotes', 'footnotes.xml') + (header ? rel('rHdr', 'header', 'header1.xml') : '') + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${paragraphs}<w:sectPr>`
      + (header ? '<w:headerReference w:type="default" r:id="rHdr"/>' : '') + '<w:pgSz w:w="12240" w:h="15840"/>'
      + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
      + '<w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
      + '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + `${note(1, 'First note.')}${note(2, 'Second note.')}</w:footnotes>`,
  };
  if (header) parts['word/header1.xml'] = `<w:hdr xmlns:w="${W_NS}"><w:p>${run(header)}</w:p></w:hdr>`;
  if (styles)
    parts['word/styles.xml'] = `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

async function open(page: Page, bytes: Uint8Array, paginated = false, headerFooter = false) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, paginated, headerFooter }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { paginated, headerFooter, onEdit: (edit: unknown) => w.onEdit?.(edit), onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.block = (text: string) => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((block) => (block.textContent ?? '').includes(text));
  }, { bytes: Array.from(bytes), paginated, headerFooter });
  if (paginated) await page.waitForFunction(() => (window as any).block('Lead') !== undefined);
}

/** Leave the focused block, then the saved paragraphs of `story` (the body's, or `hdr` a header's): text, `|` for a break,
 *  `[n]` for a note citation. */
async function savedTexts(page: Page, story = 'body'): Promise<string[]> {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate((story) => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      return Object.keys(session.project().anchorIndex).filter((id) => new RegExp(`^(p|li):${story}`).test(id)).map((id) =>
        Array.from(new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').getElementsByTagNameNS(W, '*'))
          .map((el) => el.localName === 't' ? el.textContent : el.localName === 'br' ? '|'
            : el.localName === 'footnoteReference' ? `[${el.getAttributeNS(W, 'id')}]` : '').join(''));
    } finally {
      session.close();
    }
  }, story);
}

/** A caret `offset` characters into the text node holding `nodeText`, in the block holding `text`. */
async function caret(page: Page, text: string, nodeText: string, offset: number) {
  await page.evaluate(({ text, nodeText, offset }) => {
    const block: HTMLElement = (window as any).block(text);
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    let node = walker.nextNode();
    while (node && !(node as Text).data.includes(nodeText)) node = walker.nextNode();
    const range = document.createRange();
    range.setStart(node!, (node as Text).data.indexOf(nodeText) + offset);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { text, nodeText, offset });
  await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
}

/** Ctrl+Backspace after `Visit`, the word that holds the first note's citation. */
async function deleteCitedWord(page: Page) {
  await caret(page, 'Lead', 'it tail', 'it'.length);
  await page.keyboard.press('Control+Backspace');
}

/** Open page 1's header in place, as a click there does: its story is then shown live, and `find` searches it. */
const openHeaderInPlace = (page: Page) => page.evaluate(() => {
  const area = document.querySelector('.page-header') as HTMLElement;
  const rect = area.getBoundingClientRect();
  area.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, clientX: rect.left + 30, clientY: rect.top + 8 }));
});

const citationsIn = (page: Page, text: string) =>
  page.evaluate((text) => (window as any).block(text).querySelectorAll('a.footnote-ref').length, text);

const commits: [string, (page: Page) => Promise<void>][] = [
  ['Ctrl+Y with nothing to redo', async (page) => { await page.keyboard.press('Control+y'); }],
  ['a replacement in another paragraph', async (page) => {
    await page.evaluate(() => {
      const w = window as any;
      w.editor.replaceMatch(w.editor.find('Next')[0], 'Then', { focus: false });
    });
  }],
];

for (const listItem of [false, true]) {
  for (const [name, commit] of commits) {
    test(`${listItem ? 'list item' : 'paragraph'}: a word deletion holding a citation, then ${name}, keeps the notes numbered`, async ({ page }) => {
      const lead = run('Lead Vis') + citation(1) + run('it tail');
      await open(page, docx((listItem ? item(lead) : `<w:p>${lead}</w:p>`) + `<w:p>${run('Next')}${citation(2)}</w:p>`));
      await deleteCitedWord(page);
      await commit(page);
      const leadCitations = await citationsIn(page, 'Lead');
      // The other paragraph, drawn again after an edit, numbers its citation after the first's.
      const other = name.startsWith('a replacement') ? 'Then' : 'Next';
      await caret(page, other, other, other.length);
      await page.keyboard.type('X');
      await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
      const cited = await page.evaluate((text) => {
        const link = (window as any).block(text).querySelector('a.footnote-ref');
        return { shows: link?.textContent, links: link?.getAttribute('href') };
      }, `${other}X`);
      expect({ leadCitations, cited, failures: await page.evaluate(() => (window as any).failures.length) })
        .toEqual({ leadCitations: 1, cited: { shows: '2', links: '#fn-2' }, failures: 0 });
    });
  }
}

test('control: Ctrl+Z after a word deletion holding a citation brings the word and its citation back', async ({ page }) => {
  await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`));
  await deleteCitedWord(page);
  await page.keyboard.press('Control+z');
  await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
  expect(await page.evaluate(() => (window as any).block('Lead').textContent.replace(/\s+/g, ' ')))
    .toContain('Lead Vis1it tail');
  expect(await citationsIn(page, 'Lead')).toBe(1);
});

for (const styles of [false, true]) {
  test(`${styles ? 'control: with' : 'without'} a styles part, a list item drawn again after it lost a citation keeps its letter`, async ({ page }) => {
    await open(page, docx(item(run('First item')) + item(run('Second item')) + item(run('Lead Vis') + citation(1) + run('it tail'))
      + `<w:p>${run('Next')}${citation(2)}</w:p>`, styles));
    const letter = () => page.evaluate(() =>
      (window as any).block('Lead').querySelector(':scope > [data-list-marker]')?.textContent);
    expect(await letter()).toBe('c.');
    await deleteCitedWord(page);
    await caret(page, 'Next', 'Next', 'Next'.length);
    expect(await letter()).toBe('c.');
    expect(await citationsIn(page, 'Lead')).toBe(1);
  });
}

const pageBreak = '<w:r><w:br w:type="page"/></w:r>';

test('page view: after a word deletion holding a citation in a paragraph with a page break, a replacement in another paragraph is made', async ({ page }) => {
  // The block that lost its citation is drawn again before the replacement, which in page view redraws the whole page
  // and with it the block of the replacement's match (a review finding on the fix for #1940).
  await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}${pageBreak}${run('More')}</w:p>`
    + `<w:p>${run('Next')}${citation(2)}</w:p>`), true);
  await deleteCitedWord(page);
  const replaced = await page.evaluate(() => {
    const w = window as any;
    return w.editor.replaceMatch(w.editor.find('Next')[0], 'Then', { focus: false });
  });
  expect({ replaced, saved: await savedTexts(page), failures: await page.evaluate(() => (window as any).failures.length) })
    .toEqual({ replaced: true, saved: ['Lead [1] tail|More', 'Then[2]'], failures: 0 });
});

test('page view: after a word deletion holding a citation in a paragraph with a page break, replaceAll replaces in the other paragraphs', async ({ page }) => {
  await open(page, docx(`<w:p>${run('Alpha Next')}</w:p><w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}${pageBreak}${run('More')}</w:p>`
    + `<w:p>${run('Next')}${citation(2)}</w:p><w:p>${run('Omega Next')}</w:p>`), true);
  await deleteCitedWord(page);
  await page.evaluate(() => (window as any).editor.replaceAll('Next', 'Then', { focus: false }));
  const saved = await savedTexts(page);
  expect([saved[0], saved[2], saved[3]]).toEqual(['Alpha Then', 'Then[2]', 'Omega Then']);
});

test('control: page view, after a deletion that keeps the citation, a replacement in another paragraph is made', async ({ page }) => {
  await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}${pageBreak}${run('More')}</w:p>`
    + `<w:p>${run('Next')}${citation(2)}</w:p>`), true);
  await caret(page, 'Lead', 'it tail', 'it tail'.length);
  await page.keyboard.press('Control+Backspace');
  const replaced = await page.evaluate(() => {
    const w = window as any;
    return w.editor.replaceMatch(w.editor.find('Next')[0], 'Then', { focus: false });
  });
  expect({ replaced, saved: await savedTexts(page) }).toEqual({ replaced: true, saved: ['Lead Vis[1]it |More', 'Then[2]'] });
});

test('page view: after a word deletion holding a citation in a paragraph with a page break, a replacement in the header is made', async ({ page }) => {
  // Drawing the page again for the lost citation would take the header's live story off it, and the match with it: a
  // header's block is not found again among the body's. The paragraph is drawn again after the replacement instead, with
  // the caret where it was (a review finding on the fix for #1940).
  await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}${pageBreak}${run('More')}</w:p>`
    + `<w:p>${run('Next')}${citation(2)}</w:p>`, true, 'Draft copy'), true, true);
  await openHeaderInPlace(page);
  await deleteCitedWord(page);
  const replaced = await page.evaluate(() => {
    const w = window as any;
    return w.editor.replaceMatch(w.editor.find('Draft')[0], 'Final', { focus: false });
  });
  const leadCitations = await citationsIn(page, 'Lead');
  await page.keyboard.type('Z');
  const saved = { header: await savedTexts(page, 'hdr'), body: await savedTexts(page), notes: await savedTexts(page, 'fn') };
  expect({ replaced, leadCitations, ...saved }).toEqual({ replaced: true, leadCitations: 1, header: ['Final copy'],
    body: ['Lead Z[1] tail|More', 'Next[2]'], notes: [' First note.', ' Second note.'] });
});

for (const [name, body] of [['in the header', 'Next'], ['in the body and the header', 'Draft next']] as const) {
  test(`page view: after a word deletion holding a citation in a paragraph with a page break, replaceAll replaces ${name}`, async ({ page }) => {
    // Every match is replaced before the paragraph is drawn again: drawing it first would take the header's live story,
    // and the matches in it, off the page, and drawing it between two matches would leave the paragraph the active block,
    // which `replaceAll` follows into the next match's offsets (a review finding on the fix for #1940).
    await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}${pageBreak}${run('More')}</w:p>`
      + `<w:p>${run(body)}${citation(2)}</w:p>`, true, 'Draft and Draft'), true, true);
    await openHeaderInPlace(page);
    await deleteCitedWord(page);
    const count = await page.evaluate(() => (window as any).editor.replaceAll('Draft', 'Final', { focus: false }));
    const leadCitations = await citationsIn(page, 'Lead');
    const saved = { header: await savedTexts(page, 'hdr'), body: await savedTexts(page), notes: await savedTexts(page, 'fn') };
    expect({ count, leadCitations, ...saved }).toEqual({
      count: body === 'Next' ? 2 : 3, leadCitations: 1, header: ['Final and Final'],
      body: ['Lead [1] tail|More', `${body.replace('Draft', 'Final')}[2]`], notes: [' First note.', ' Second note.'],
    });
  });
}

test('page view: replaceAll replaces in a header opened in place when a body match is in a paragraph running onto the next page', async ({ page }) => {
  // The header's matches are replaced first: the body replacement in a paragraph laid out over two pages redraws the
  // page, which takes the header's live story, and the matches in it, off the page (a review finding on the fix for #1940).
  await open(page, docx(`<w:p>${run('Lead Draft')}${pageBreak}${run('More')}</w:p><w:p>${run('Beta')}</w:p>`, true, 'Draft copy'),
    true, true);
  await openHeaderInPlace(page);
  const count = await page.evaluate(() => (window as any).editor.replaceAll('Draft', 'Final', { focus: false }));
  expect({ count, header: await savedTexts(page, 'hdr'), body: await savedTexts(page) })
    .toEqual({ count: 2, header: ['Final copy'], body: ['Lead Final|More', 'Beta'] });
});

test('a match found before its paragraph was edited, and drawn again on leaving it, replaces nothing', async ({ page }) => {
  // The match's block left the page with the commit, and its offsets name text the paragraph no longer holds: it is
  // refused, rather than found again by its anchor as a block the replacement's own flush drew again is (a review finding
  // on the fix for #1940).
  await open(page, docx(`<w:p>${run('Lead')}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`));
  await page.evaluate(() => { (window as any).stale = (window as any).editor.find('Next')[0]; });
  await caret(page, 'Next', 'Next', 0);
  for (let i = 0; i < 'Next'.length; i++) await page.keyboard.press('Shift+ArrowRight');
  await page.keyboard.type('Else');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  const result = await page.evaluate(() => {
    const w = window as any;
    return { gone: !w.stale.block.isConnected, replaced: w.editor.replaceMatch(w.stale, 'Then', { focus: false }) };
  });
  expect({ ...result, saved: await savedTexts(page) }).toEqual({ gone: true, replaced: false, saved: ['Lead', 'Else[2]'] });
});

test('after a word deletion holding a citation, Ctrl+Y with nothing to redo keeps the caret: text typed next goes there', async ({ page }) => {
  await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`));
  await deleteCitedWord(page);
  await page.keyboard.press('Control+y');
  await page.keyboard.type('Z');
  expect(await savedTexts(page)).toEqual(['Lead Z[1] tail', 'Next[2]']);
});

test('after a word deletion holding a citation, a replacement elsewhere that takes the focus selects it: text typed next replaces it', async ({ page }) => {
  await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`));
  await deleteCitedWord(page);
  await page.evaluate(() => {
    const w = window as any;
    w.editor.replaceMatch(w.editor.find('Next')[0], 'Then', { focus: true });
  });
  await page.keyboard.type('Q');
  expect(await savedTexts(page)).toEqual(['Lead [1] tail', 'Q[2]']);
});

for (const paginated of [false, true]) {
  test(`${paginated ? 'page view' : 'flow view'}: after a word deletion holding a citation, replaceAll leaves its last replacement selected and the block Ctrl+Z commits first`, async ({ page }) => {
    // The paragraph is drawn again after the last replacement, which is selected: drawn unfocused, it must not become the
    // active block, or Ctrl+Z commits it instead of the typing over the replacement and takes back an older edit. In page
    // view, where the paragraph runs onto the next page, drawing it again redraws the page and the replacement with it,
    // which keeps its selection, so typing replaces it (review findings on the fix for #1940).
    const more = paginated ? pageBreak + run('More') : '';
    await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}${more}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`),
      paginated);
    await deleteCitedWord(page);
    await page.evaluate(() => (window as any).editor.replaceAll('Next', 'Then'));
    await page.keyboard.type('Q');
    const typed = await page.evaluate(() => (window as any).block('Q')?.textContent);
    await page.keyboard.press('Control+z');
    expect({ typed, saved: await savedTexts(page) })
      .toEqual({ typed: 'Q2', saved: [paginated ? 'Lead [1] tail|More' : 'Lead [1] tail', 'Then[2]'] });
  });
}

test('page view: after a word deletion holding a citation, a host that takes the focus as it hears of replaceAll keeps it', async ({ page }) => {
  // The page drawn again after the last replacement is an edit the host hears of; a host that moves the focus to its own
  // input then keeps it, as after any other edit (`swapBlock`), and the replacement is not selected again over it (a
  // review finding on the fix for #1940). The row above is the control: with no host moving the focus, it is.
  await open(page, docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}${pageBreak}${run('More')}</w:p>`
    + `<w:p>${run('Next')}${citation(2)}</w:p>`), true);
  await deleteCitedWord(page);
  const focus = await page.evaluate(() => {
    const w = window as any;
    const input = document.body.appendChild(document.createElement('input'));
    input.id = 'host-input';
    w.onEdit = () => input.focus();
    w.editor.replaceAll('Next', 'Then');
    return document.activeElement?.id;
  });
  expect({ focus, saved: await savedTexts(page) }).toEqual({ focus: 'host-input', saved: ['Lead [1] tail|More', 'Then[2]'] });
});

/** Type `text` into the empty paragraph, committing it in place with Ctrl+Y (`commit`) so the page keeps it as typed,
 *  the placeholder space of the empty paragraph before it; then delete the word holding the first citation. */
async function typeIntoEmptyThenDeleteCitedWord(page: Page, text: string, commit: boolean) {
  await page.evaluate(() => {
    const empty = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((block) => (block.textContent ?? '').trim() === '')!;
    empty.focus();
    const range = document.createRange();
    range.selectNodeContents(empty);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.type(text);
  if (commit) await page.keyboard.press('Control+y');
  await deleteCitedWord(page);
}

const padded = (after = '') => docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}${pageBreak}${run('More')}</w:p><w:p/>`
  + `<w:p>${run('Next')}${citation(2)}${after}</w:p>`);

for (const [name, typed, commit] of [
  ['typed text committed in place', 'foo bar baz', true],
  ['typed text with leading spaces committed in place', '  foo bar baz', true],
  ['control: typed text committed on leaving it', 'foo bar baz', false],
] as const) {
  test(`page view: a replacement in ${name}, after the page was redrawn for a lost citation, replaces the match`, async ({ page }) => {
    // The match was found in the page's text of that paragraph, which a commit in place left as typed, after the
    // placeholder space it showed while empty. Drawn again with the page, the paragraph no longer shows that space, so
    // the match's offsets in the old drawing no longer name the same text (a review finding on the fix for #1940).
    await open(page, padded(), true);
    await typeIntoEmptyThenDeleteCitedWord(page, typed, commit);
    const replaced = await page.evaluate(() => {
      const w = window as any;
      return w.editor.replaceMatch(w.editor.find('baz')[0], 'QUX', { focus: false });
    });
    const saved = await savedTexts(page);
    expect({ replaced, endsWith: saved[1].endsWith('foo bar QUX'), saved: saved[1] })
      .toEqual({ replaced: true, endsWith: true, saved: saved[1] });
  });
}

test('page view: replaceAll in typed text committed in place, after the page was redrawn for a lost citation', async ({ page }) => {
  await open(page, padded(run(' baz end')), true);
  await typeIntoEmptyThenDeleteCitedWord(page, 'foo bar baz', true);
  const count = await page.evaluate(() => (window as any).editor.replaceAll('baz', 'QUX', { focus: false }));
  expect({ count, saved: await savedTexts(page) })
    .toEqual({ count: 2, saved: ['Lead [1] tail|More', 'foo bar QUX', 'Next[2] QUX end'] });
});

for (const headerOpen of [false, true]) {
  test(`page view${headerOpen ? ', with the header open in place' : ' (control)'}: Enter in a paragraph running onto the next page puts the caret in the new paragraph`, async ({ page }) => {
    // Enter draws the page again and puts the caret back by its index among the body's blocks, which a header open in
    // the page is not one of: counted when the index was taken, it put the caret one block on. The same count put the
    // caret in a note after a replacement in the header drew a paragraph again (a review finding on the fix for #1940).
    await open(page, docx(`<w:p>${run('Lead one')}${pageBreak}${run('More')}</w:p><w:p>${run('Beta')}</w:p>`, true, 'Draft copy'),
      true, true);
    if (headerOpen) await openHeaderInPlace(page);
    await caret(page, 'Lead', 'Lead one', 'Lead'.length);
    await page.keyboard.press('Enter');
    await page.keyboard.type('Z');
    expect(await savedTexts(page)).toEqual(['Lead', 'Z one|More', 'Beta']);
  });
}
