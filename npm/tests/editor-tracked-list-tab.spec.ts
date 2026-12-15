import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// With tracked changes shown inline, a list item whose paragraph mark is a tracked insertion, as a new item made with
// Enter, shows its number inside the insertion's chrome. The editor took a block for a list item only when its number was
// the block's own child, so Tab at the new item's start typed a tab instead of indenting the item (issue #1940).

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const inserted = (text: string) =>
  `<w:ins w:id="1" w:author="Counsel A" w:date="2026-05-01T09:00:00Z"><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:ins>`;
const item = (content: string, level: number, deletedMark = false) =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr>${deletedMark
    ? '<w:rPr><w:del w:id="2" w:author="Counsel A" w:date="2026-05-01T09:00:00Z"/></w:rPr>' : ''}</w:pPr>${content}</w:p>`;

/** `Before`, one list item at `level` holding `content` (its paragraph mark a tracked deletion with `deletedMark`),
 *  `After`; a two-level list. */
function docx(content: string, level: number, deletedMark = false): Uint8Array {
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const lvl = (ilvl: number, format: string, text: string, left: number) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/>`
    + `<w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr></w:lvl>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>' + type('document', 'document.main')
      + type('styles', 'styles') + type('numbering', 'numbering') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + rel('rStyles', 'styles', 'styles.xml') + rel('rNum', 'numbering', 'numbering.xml') + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p>${run('Before')}</w:p>${item(content, level, deletedMark)}`
      + `<w:p>${run('After')}</w:p><w:sectPr/></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0">${lvl(0, 'decimal', '%1.', 720)}`
      + `${lvl(1, 'lowerLetter', '%2)', 1440)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

async function open(page: Page, bytes: Uint8Array, tracked: boolean) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, tracked }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus, {
      ...(tracked ? { trackedChanges: 1 } : {}), // TrackedChangeMode.RenderInline
      onEditFailed: (failure: unknown) => w.failures.push(failure),
    });
    w.block = (text: string) => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((block) => (block.textContent ?? '').includes(text));
  }, { bytes: Array.from(bytes), tracked });
}

/** Each saved body paragraph as `level:text`, `-` for a paragraph that is no list item and `TAB+` where it holds a tab. */
async function savedLevels(page: Page): Promise<string[]> {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      return Object.keys(session.project().anchorIndex).filter((id) => /^(p|li):body:/.test(id)).map((id) => {
        const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
        const level = doc.getElementsByTagNameNS(W, 'ilvl')[0]?.getAttributeNS(W, 'val') ?? '-';
        const tabs = doc.getElementsByTagNameNS(W, 'tab').length ? 'TAB+' : '';
        return `${level}:${tabs}${Array.from(doc.getElementsByTagNameNS(W, 't'), (t) => t.textContent).join('')}`;
      });
    } finally { session.close(); }
  });
}

for (const [name, content, level, tracked, key, expected] of [
  ['tracked changes shown, a list item', run('Item plain'), 0, true, 'Tab', '1:n'],
  ['tracked changes shown, a list item holding another author\'s insertion', run('Item ') + inserted('added'), 0, true, 'Tab', '1:n'],
  ['tracked changes shown, a second-level list item', run('Item plain'), 1, true, 'Shift+Tab', '0:n'],
  ['control: tracked changes off, a list item', run('Item plain'), 0, false, 'Tab', '1:n'],
] as const) {
  test(`${name}: Enter, then ${key} at the new item's start changes its level`, async ({ page }) => {
    await open(page, docx(content, level), tracked);
    await page.evaluate(() => {
      const block: HTMLElement = (window as any).block('Item');
      block.focus();
      const range = document.createRange();
      range.selectNodeContents(block);
      range.collapse(false);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.press('Enter');
    await page.keyboard.press(key);
    await page.keyboard.type('n');
    const levels = await savedLevels(page);
    expect({ newItem: levels[2], failures: await page.evaluate(() => (window as any).failures.length) })
      .toEqual({ newItem: expected, failures: 0 });
  });
}

test('tracked changes shown, a list item whose paragraph mark is a tracked deletion: Tab at its start indents it', async ({ page }) => {
  // Its number shows inside the deletion's chrome, as a new item's inside the insertion's.
  await open(page, docx(run('Item going'), 0, true), true);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block('Item going');
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    let node = walker.nextNode();
    while (node && !(node as Text).data.includes('Item going')) node = walker.nextNode();
    const range = document.createRange();
    range.setStart(node!, 0);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.press('Tab');
  const levels = await savedLevels(page);
  expect({ item: levels[1], failures: await page.evaluate(() => (window as any).failures.length) })
    .toEqual({ item: '1:Item going', failures: 0 });
});

test('tracked changes shown, a new list item made with Enter: indent() changes its level and listFormatAtCaret() names its list', async ({ page }) => {
  // The ribbon's Indent and Outdent call indent(), and its list buttons show listFormatAtCaret(): both asked whether the
  // block is a list item the same way as Tab.
  await open(page, docx(run('Item plain'), 0), true);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block('Item');
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.press('Enter');
  const format = await page.evaluate(() => (window as any).editor.listFormatAtCaret());
  await page.evaluate(() => (window as any).editor.indent());
  await page.keyboard.type('n');
  const levels = await savedLevels(page);
  expect({ format, newItem: levels[2], failures: await page.evaluate(() => (window as any).failures.length) })
    .toEqual({ format: 'decimal', newItem: '1:n', failures: 0 });
});
