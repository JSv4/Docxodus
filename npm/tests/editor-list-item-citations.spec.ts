import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// A deletion that takes a note citation along with the text around it (Ctrl+Backspace over the word holding it, a
// selection, Ctrl+Delete) takes the citation's box off the page, but the session keeps the citation. A paragraph is drawn
// again from the session as the edit commits, which brings the box back; a list item was not. The editor numbers the
// citations by pairing the page's boxes with the session's notes in order, so from then on every later citation showed
// the number of the note before its own and linked to that note (issue #1924). A list item that lost a citation is now
// drawn again too.

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const citation = (id: number) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const note = (id: number, text: string) =>
  `<w:footnote w:id="${id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>${run(` ${text}`)}</w:p></w:footnote>`;

/** `Lead Vis`, the first note's citation, `it tail` (a numbered list item, or a paragraph), then `Next` citing the second;
 *  with `after`, the list item comes after another, `First item`. */
function docx(listItem: boolean, after = false): Uint8Array {
  const numbering = listItem ? '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' : '';
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>' + type('document', 'document.main')
      + type('styles', 'styles') + type('numbering', 'numbering') + type('footnotes', 'footnotes') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + rel('rStyles', 'styles', 'styles.xml') + rel('rNum', 'numbering', 'numbering.xml') + rel('rNotes', 'footnotes', 'footnotes.xml')
      + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${after ? `<w:p>${numbering}${run('First item')}</w:p>` : ''}`
      + `<w:p>${numbering}${run('Lead Vis')}${citation(1)}${run('it tail')}</w:p>`
      + `<w:p>${run('Next')}${citation(2)}</w:p><w:sectPr/></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
      + '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
      + '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + `${note(1, 'First note.')}${note(2, 'Second note.')}</w:footnotes>`,
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

async function open(page: Page, listItem: boolean, after = false) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate((bytes) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.block = (text: string) => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((block) => (block.textContent ?? '').includes(text));
  }, Array.from(docx(listItem, after)));
}

/** Select from `start` characters into the text node holding `startText` to `end` characters into the one holding
 *  `endText`, in the block holding `text` (a caret when the two are the same point). */
async function select(page: Page, text: string, startText: string, start: number, endText = startText, end = start) {
  await page.evaluate(({ text, startText, start, endText, end }) => {
    const block: HTMLElement = (window as any).block(text);
    block.focus();
    const nodes: Text[] = [];
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) nodes.push(node as Text);
    const find = (holding: string) => nodes.find((node) => node.data.includes(holding))!;
    const range = document.createRange();
    range.setStart(find(startText), start);
    range.setEnd(find(endText), end);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { text, startText, start, endText, end });
}

/** After typing `X` after `Next` and leaving it: the citations the first paragraph shows, what the second's shows and
 *  links to, and the saved body text with each citation as `[n]`. */
async function afterTyping(page: Page) {
  await select(page, 'Next', 'Next', 'Next'.length);
  await page.keyboard.type('X');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const next: HTMLElement = w.block('NextX');
    const cited = next.querySelector('a.footnote-ref');
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const saved = Object.keys(session.project().anchorIndex).filter((id) => /^(p|li):body:/.test(id)).map((id) =>
        Array.from(new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').getElementsByTagNameNS(W, '*'))
          .map((el) => el.localName === 't' ? el.textContent : el.localName === 'footnoteReference' ? `[${el.getAttributeNS(W, 'id')}]` : '')
          .join(''));
      return {
        leadCitations: w.block('Lead').querySelectorAll('a.footnote-ref').length,
        nextCitation: { shows: cited?.textContent, links: cited?.getAttribute('href') },
        saved,
        failures: w.failures.length,
      };
    } finally {
      session.close();
    }
  });
}

const deletions: [string, (page: Page) => Promise<void>][] = [
  ['Ctrl+Backspace after the word', async (page) => {
    await select(page, 'Lead', 'it tail', 'it'.length);
    await page.keyboard.press('Control+Backspace');
  }],
  ['a selection over the word, deleted', async (page) => {
    await select(page, 'Lead', 'Lead Vis', 'Lead '.length, 'it tail', 'it'.length);
    await page.keyboard.press('Delete');
  }],
  ['Ctrl+Delete before the word', async (page) => {
    await select(page, 'Lead', 'Lead Vis', 'Lead '.length);
    await page.keyboard.press('Control+Delete');
  }],
];

for (const listItem of [true, false]) {
  for (const [name, remove] of deletions) {
    test(`${listItem ? 'in a list item' : 'control: in a paragraph'}, ${name} holding a note citation keeps the notes numbered`, async ({ page }) => {
      await open(page, listItem);
      await remove(page);
      expect(await afterTyping(page)).toEqual({
        leadCitations: 1,
        nextCitation: { shows: '2', links: '#fn-2' },
        saved: ['Lead [1] tail', 'NextX[2]'],
        failures: 0,
      });
    });
  }
}

// Drawn alone, an item keeps its own number, not the list's first.
test('in a list item after another, Ctrl+Backspace after the word holding a note citation keeps the item\'s number', async ({ page }) => {
  await open(page, true, true);
  await deletions[0][1](page);
  const result = await afterTyping(page);
  expect(result.leadCitations).toBe(1);
  expect(result.nextCitation).toEqual({ shows: '2', links: '#fn-2' });
  expect(await page.evaluate(() => (window as any).block('Lead').querySelector(':scope > [data-list-marker]')?.textContent))
    .toBe('2.');
});
