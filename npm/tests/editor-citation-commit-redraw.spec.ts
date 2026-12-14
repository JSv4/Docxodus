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

/** `paragraphs` as a document body, with a lettered list (numId 1) and two notes; the styles part only with `styles`. */
function docx(paragraphs: string, styles = true): Uint8Array {
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>' + type('document', 'document.main')
      + (styles ? type('styles', 'styles') : '') + type('numbering', 'numbering') + type('footnotes', 'footnotes') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + (styles ? rel('rStyles', 'styles', 'styles.xml') : '') + rel('rNum', 'numbering', 'numbering.xml')
      + rel('rNotes', 'footnotes', 'footnotes.xml') + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${paragraphs}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>`
      + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
      + '<w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
      + '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + `${note(1, 'First note.')}${note(2, 'Second note.')}</w:footnotes>`,
  };
  if (styles)
    parts['word/styles.xml'] = `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

async function open(page: Page, bytes: Uint8Array, paginated = false) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, paginated }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { paginated, onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.block = (text: string) => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((block) => (block.textContent ?? '').includes(text));
  }, { bytes: Array.from(bytes), paginated });
  if (paginated) await page.waitForFunction(() => (window as any).block('Lead') !== undefined);
}

/** Leave the focused block, then the saved body paragraphs: text, `|` for a break, `[n]` for a note citation. */
async function savedTexts(page: Page): Promise<string[]> {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      return Object.keys(session.project().anchorIndex).filter((id) => /^(p|li):body:/.test(id)).map((id) =>
        Array.from(new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').getElementsByTagNameNS(W, '*'))
          .map((el) => el.localName === 't' ? el.textContent : el.localName === 'br' ? '|'
            : el.localName === 'footnoteReference' ? `[${el.getAttributeNS(W, 'id')}]` : '').join(''));
    } finally {
      session.close();
    }
  });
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
