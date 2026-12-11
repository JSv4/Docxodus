import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// Rich text pasted into a paragraph that already holds text was saved as its plain text: the commit sends the edit as
// plain text, which takes the formatting beside it, as typed text should, and nothing carried the paste's own bold,
// italic, links or pictures to the session (issue #1911). A paste into an empty paragraph kept its formatting (it is
// rewritten from markdown) but dropped its pictures.

const REV = 'w:author="Counsel A" w:date="2026-05-01T09:00:00Z"';
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const item = (text: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run(text)}</w:p>`;
/** A one-pixel PNG, as a `data:` address a paste can carry. */
const DOT = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==';

/** A package whose body is `body`, then `Other paragraph`, with one numbered list definition (numId 1). */
function docx(body: string, rels = ''): Uint8Array {
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDoc" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rNum" Type="${R_NS}/numbering" Target="numbering.xml"/>`
      + `<Relationship Id="rStyles" Type="${R_NS}/styles" Target="styles.xml"/>`
      + `<Relationship Id="rOld" Type="${R_NS}/hyperlink" Target="https://old.example/" TargetMode="External"/>${rels}</Relationships>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}<w:p><w:bookmarkStart w:id="0" w:name="_Toc1"/>${run('Other paragraph')}<w:bookmarkEnd w:id="0"/></w:p><w:sectPr/></w:body></w:document>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>`
      + '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
      + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

/** Open `body` (tracked changes shown inline when `tracked`) with the caret just after `after` in the first editable block
 *  that holds it, or at the start of the first editable block when `after` is empty. */
async function open(page: Page, body: string, after: string, tracked = false, options: { without?: string[]; throwing?: boolean; rels?: string } = {}) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, after, tracked, options }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    // A host whose session bridge lacks some methods (`without`), or whose failure handler throws (`throwing`).
    const bridge = new Proxy(w.Docxodus.DocxSessionBridge, { get: (target, key) => (options.without ?? []).includes(String(key)) ? undefined : target[key] });
    const exports = new Proxy(w.Docxodus, { get: (target, key) => key === 'DocxSessionBridge' ? bridge : target[key] });
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), exports, {
      ...(tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {}),
      onEditFailed: (failure: unknown) => {
        w.failures.push(failure);
        if (options.throwing) throw new Error('the host failed');
      },
    });
    w.container = container;
    const blocks = Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
    const target = blocks.find((candidate) => after && (candidate.textContent ?? '').includes(after)) ?? blocks[0];
    w.target = blocks.indexOf(target);
    // The block as the page holds it now: a commit can redraw it.
    w.block = () => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))[w.target];
    const block = target;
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
  }, { bytes: Array.from(docx(body, options.rels)), after, tracked, options });
}

/** Put `html` (and `text`) on the clipboard and paste it with a real Ctrl+V. */
async function paste(page: Page, html: string, text: string) {
  await page.evaluate(async ({ html, text }) => {
    await navigator.clipboard.write([new ClipboardItem({
      'text/html': new Blob([html], { type: 'text/html' }),
      'text/plain': new Blob([text], { type: 'text/plain' }),
    })]);
  }, { html, text });
  await page.keyboard.press('Control+V');
}

/** Leave the paragraph, then read the saved first paragraph as text: `**…**` around bold runs, `_…_` around italic
 *  ones, `[…](target)` around a hyperlink, `[picture]` for a picture, `+…+` around a tracked insertion; whether its XML
 *  holds a property change; and the codes of the edit failures reported. */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
      const ids = Object.keys(session.project().anchorIndex).filter((anchor) => /^(p|li):/.test(anchor));
      const id = ids[w.target ?? 0];
      const raw: string = session.raw.getXml(id);
      const links = session.listHyperlinks().filter((link: any) => link.anchorId === id);
      const targets = new Map(links.map((link: any) => [link.text, link.target]));
      const on = (rPr: Element | null, name: string) => {
        const el = rPr && Array.from(rPr.children).find((child) => child.localName === name);
        return !!el && !['0', 'false'].includes(el.getAttributeNS(W, 'val') ?? '');
      };
      const walk = (el: Element): string => {
        if (el.namespaceURI === W && el.localName === 'r') {
          const rPr = Array.from(el.children).find((child) => child.localName === 'rPr') ?? null;
          const picture = (drawing: Element) => {
            const descr = drawing.getElementsByTagNameNS('*', 'docPr')[0]?.getAttribute('descr');
            const extent = drawing.getElementsByTagNameNS('*', 'extent')[0];
            const size = `${Number(extent?.getAttribute('cx')) / 12700}x${Number(extent?.getAttribute('cy')) / 12700}`;
            return descr ? `[picture ${descr} ${size}]` : '[picture]';
          };
          let text = Array.from(el.children).map((child) => child.localName === 't' ? child.textContent
            : child.localName === 'drawing' ? picture(child) : child.localName === 'br' ? '|' : '').join('');
          if (on(rPr, 'b')) text = `**${text}**`;
          if (on(rPr, 'i')) text = `_${text}_`;
          return text;
        }
        if (el.namespaceURI === W && el.localName === 'pPr') return '';
        const inner = Array.from(el.children).map(walk).join('');
        const text = Array.from(el.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).join('');
        if (el.namespaceURI === W && el.localName === 'hyperlink') {
          const anchor = el.getAttributeNS(W, 'anchor');
          return `[${inner}](${anchor ? `#${anchor}` : targets.get(text) ?? el.getAttributeNS(R, 'id')})`;
        }
        if (el.namespaceURI === W && el.localName === 'ins') return `+${inner}+`;
        return inner;
      };
      const doc = new DOMParser().parseFromString(raw, 'application/xml');
      return {
        text: walk(doc.documentElement).replace(/\*\*\*\*/g, '').replace(/__/g, ''),
        propertyChange: /<w:rPrChange\b/.test(raw),
        failures: (w.failures as { code?: string }[]).map((failure) => failure.code),
      };
    } finally {
      session.close();
    }
  });
}

const PASTE = '<b>Bold</b> <a href="https://example.com/">link</a> ';

test('a paste into a paragraph that holds text keeps its bold and its link', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, PASTE, 'Bold link ');
  expect(await saved(page)).toEqual({ text: 'Lead **Bold** [link](https://example.com/) tail', propertyChange: false, failures: [] });
});

test('markup a host inserts with insertHTML keeps its bold and its link too', async ({ page }) => {
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await page.evaluate((html) => document.execCommand('insertHTML', false, html), PASTE);
  expect(await saved(page)).toEqual({ text: 'Lead **Bold** [link](https://example.com/) tail', propertyChange: false, failures: [] });
});

test('a paste shaped as a Google Docs copy keeps its bold and italic, and not the wrapper\'s', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, '<meta charset="utf-8"><b style="font-weight:normal;" id="docs-internal-guid-0">'
    + '<span style="font-weight:700;">Strong</span><span style="font-weight:400;"> and </span>'
    + '<span style="font-weight:400;font-style:italic;">slanted</span></b>', 'Strong and slanted');
  expect(await saved(page)).toEqual({ text: 'Lead **Strong** and _slanted_tail', propertyChange: false, failures: [] });
});

test('a paste of two paragraphs keeps the bold and italic of each, a line apart', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, '<p><b>One</b></p><p><i>Two</i></p>', 'One\n\nTwo');
  expect(await saved(page)).toEqual({ text: 'Lead **One**|_Two_tail', propertyChange: false, failures: [] });
});

test('text a paste sets in normal weight inside a bold run is saved as the page shows it, not bold', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Bold lead', '<w:b/>')}${run(' tail')}</w:p>`, 'Bold');
  await paste(page, '<span style="font-weight:400">plain</span>', 'plain');
  expect(await saved(page)).toEqual({ text: '**Bold**plain** lead** tail', propertyChange: false, failures: [] });
});

test('a paste over a selection in the paragraph keeps its bold', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead middle tail')}</w:p>`, 'Lead ');
  await page.keyboard.down('Shift');
  for (let k = 0; k < 'middle'.length; k++) await page.keyboard.press('ArrowRight');
  await page.keyboard.up('Shift');
  await paste(page, '<b>Bold</b>', 'Bold');
  expect(await saved(page)).toEqual({ text: 'Lead **Bold** tail', propertyChange: false, failures: [] });
});

test('a bold paste over a selection of the same text keeps its bold', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead middle tail')}</w:p>`, 'Lead ');
  await page.keyboard.down('Shift');
  for (let k = 0; k < 'middle'.length; k++) await page.keyboard.press('ArrowRight');
  await page.keyboard.up('Shift');
  await paste(page, '<b>middle</b>', 'middle');
  expect(await saved(page)).toEqual({ text: 'Lead **middle** tail', propertyChange: false, failures: [] });
});

test('a paste whose link is not kept is made once, even when the host\'s failure handler throws', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ', false, { throwing: true });
  await paste(page, '<a href="/relative/page">X</a>', 'X');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  // Into the paragraph and out again: nothing more to commit.
  await page.evaluate(() => (window as any).block().focus());
  expect(await saved(page)).toEqual({ text: 'Lead Xtail', propertyChange: false, failures: ['invalid_hyperlink_target'] });
});

test('a link the editor does not keep, pasted over the same text, leaves the page and is reported once', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead here tail')}</w:p>`, 'Lead ');
  await page.keyboard.down('Shift');
  for (let k = 0; k < 'here'.length; k++) await page.keyboard.press('ArrowRight');
  await page.keyboard.up('Shift');
  await paste(page, '<a href="/relative/page">here</a>', 'here');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('a[href]').length)).toBe(0);
  // Into the paragraph and out again: nothing left to commit or report.
  await page.evaluate(() => (window as any).block().focus());
  expect(await saved(page)).toEqual({ text: 'Lead here tail', propertyChange: false, failures: ['invalid_hyperlink_target'] });
});

test('a host bridge that cannot read formatting still gets the pasted bold', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ', false, { without: ['GetFormatting'] });
  await paste(page, '<b>Bold</b> ', 'Bold ');
  expect(await saved(page)).toEqual({ text: 'Lead **Bold** tail', propertyChange: false, failures: [] });
});

test('a link pasted into a link to somewhere else is not kept, and is reported; its text is', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead ')}<w:hyperlink r:id="rOld">${run('old link')}</w:hyperlink>${run(' tail')}</w:p>`, 'old ');
  await paste(page, '<a href="https://new.example/">new </a>', 'new ');
  const result = await saved(page);
  expect(result.failures).toEqual(['invalid_hyperlink_target']);
  expect(result.text).toContain('new ');
  expect(result.text).not.toContain('new.example');
});

test('a paste into an empty paragraph keeps its bold and its link', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:p/>', '');
  await paste(page, '<b>Bold</b> <a href="https://example.com/">link</a>', 'Bold link');
  expect(await saved(page)).toEqual({ text: '**Bold** [link](https://example.com/)', propertyChange: false, failures: [] });
});

/** The links of the saved first paragraph, each its text and its address, read apart (the text `saved` gives a link to
 *  `a_(b` followed by `)` the same as a link to `a_(b)`). */
async function savedLinks(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(session.project().anchorIndex).filter((anchor) => /^(p|li):/.test(anchor))[w.target ?? 0];
      return session.listHyperlinks().filter((link: any) => link.anchorId === id).map((link: any) => [link.text, link.target]);
    } finally {
      session.close();
    }
  });
}

// A pasted link goes into a paragraph that was empty as it does into one that holds text: its address whole, brackets
// included, and one with a space in it is not reported as another link's.
test('a link pasted into an empty paragraph keeps the brackets of its address, and nothing is reported', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:p/>', '');
  await paste(page, '<a href="https://example.com/a_(b)">site</a>', 'site');
  expect(await saved(page)).toEqual({ text: '[site](https://example.com/a_(b))', propertyChange: false, failures: [] });
  expect(await savedLinks(page)).toEqual([['site', 'https://example.com/a_(b)']]);
});

test('a link whose text holds a bracket, an underscore or a backslash pasted into an empty paragraph keeps its text', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:p/>', '');
  await paste(page, '<a href="https://example.com/">a]b_c\\d</a>', 'a]b_c\\d');
  expect(await saved(page)).toEqual({ text: '[a]b_c\\d](https://example.com/)', propertyChange: false, failures: [] });
  expect(await savedLinks(page)).toEqual([['a]b_c\\d', 'https://example.com/']]);
});

test('a link with a space in its address pasted into an empty paragraph is kept, and nothing is reported', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:p/>', '');
  await paste(page, '<a href="https://example.com/a b">site</a>', 'site');
  const result = await saved(page);
  expect({ ...result, text: decodeURI(result.text) }).toEqual({ text: '[site](https://example.com/a b)', propertyChange: false, failures: [] });
});

// A paragraph whose text is only a link's space commits whole from its start: the link is the document's, and stays.
test('text typed after a link the document has, showing only a space, keeps the link', async ({ page }) => {
  await open(page, `<w:p><w:hyperlink w:anchor="_Toc1">${run(' ')}</w:hyperlink></w:p>`, ' ');
  await page.keyboard.type('xyz');
  expect(await saved(page)).toEqual({ text: '[ ](#_Toc1)xyz', propertyChange: false, failures: [] });
});

test('text typed before such a link keeps the link, and no second space', async ({ page }) => {
  await open(page, `<w:p><w:hyperlink w:anchor="_Toc1">${run(' ')}</w:hyperlink></w:p>`, '');
  await page.keyboard.type('xyz');
  expect(await saved(page)).toEqual({ text: 'xyz[ ](#_Toc1)', propertyChange: false, failures: [] });
});

test('such a link to a file address with spaces and brackets keeps its whole address, and nothing of it becomes text', async ({ page }) => {
  const rels = `<Relationship Id="rFile" Type="${R_NS}/hyperlink" Target="file:///C:/My%20Docs%20(2)/My%20File.docx" TargetMode="External"/>`;
  await open(page, `<w:p><w:hyperlink r:id="rFile">${run(' ')}</w:hyperlink></w:p>`, ' ', false, { rels });
  await page.keyboard.type('xyz');
  const links = await savedLinks(page);
  expect(links.map(([text, target]: [string, string]) => [text, decodeURI(target)])).toEqual([[' ', 'file:///C:/My Docs (2)/My File.docx']]);
  expect(await saved(page)).toEqual({ text: `[ ](${links[0][1]})xyz`, propertyChange: false, failures: [] });
});

test('such a link to an address with an unpaired closing bracket keeps its whole address', async ({ page }) => {
  const rels = `<Relationship Id="rClose" Type="${R_NS}/hyperlink" Target="Docs)2.docx" TargetMode="External"/>`;
  await open(page, `<w:p><w:hyperlink r:id="rClose">${run(' ')}</w:hyperlink></w:p>`, ' ', false, { rels });
  await page.keyboard.type('xyz');
  expect(await saved(page)).toEqual({ text: '[ ](Docs)2.docx)xyz', propertyChange: false, failures: [] });
  expect(await savedLinks(page)).toEqual([[' ', 'Docs)2.docx']]);
});

test('text typed beside such a link to a bookmark the document lacks is saved, and the link stays', async ({ page }) => {
  await open(page, `<w:p><w:hyperlink w:anchor="Missing">${run(' ')}</w:hyperlink></w:p>`, ' ');
  await page.keyboard.type('xyz');
  expect(await saved(page)).toEqual({ text: '[ ](#Missing)xyz', propertyChange: false, failures: [] });
});

// A no-break space the document has, at the paragraph's end, is the same character once text is typed after it: the text
// goes in after the link that holds it, not into the link.
test('text typed after a link whose text is a no-break space goes after the link', async ({ page }) => {
  const rels = `<Relationship Id="rW" Type="${R_NS}/hyperlink" Target="https://example.com/w" TargetMode="External"/>`;
  await open(page, `<w:p><w:hyperlink r:id="rW">${run('\u00a0')}</w:hyperlink></w:p>`, '\u00a0', false, { rels });
  await page.keyboard.type('xyz');
  expect(await saved(page)).toEqual({ text: '[\u00a0](https://example.com/w)xyz', propertyChange: false, failures: [] });
});

test('text typed after such a link at the end of a paragraph with text goes after the link', async ({ page }) => {
  await open(page, `<w:p>${run('Lead ')}<w:hyperlink w:anchor="_Toc1">${run('\u00a0')}</w:hyperlink></w:p>`, '\u00a0');
  await page.keyboard.type('xyz');
  expect(await saved(page)).toEqual({ text: 'Lead [\u00a0](#_Toc1)xyz', propertyChange: false, failures: [] });
});

test('a bracket typed after such a link to an address with an unpaired bracket stays text', async ({ page }) => {
  const rels = `<Relationship Id="rOpen" Type="${R_NS}/hyperlink" Target="https://x.example/p(q" TargetMode="External"/>`;
  await open(page, `<w:p><w:hyperlink r:id="rOpen">${run(' ')}</w:hyperlink></w:p>`, ' ', false, { rels });
  await page.keyboard.type('b) x');
  expect(await saved(page)).toEqual({ text: '[ ](https://x.example/p(q)b) x', propertyChange: false, failures: [] });
  expect(await savedLinks(page)).toEqual([[' ', 'https://x.example/p(q']]);
});

test('such a link to an address with brackets keeps its whole address, and nothing of it becomes text', async ({ page }) => {
  const rels = `<Relationship Id="rBrackets" Type="${R_NS}/hyperlink" Target="Docs(2).docx" TargetMode="External"/>`;
  await open(page, `<w:p><w:hyperlink r:id="rBrackets">${run(' ')}</w:hyperlink></w:p>`, ' ', false, { rels });
  await page.keyboard.type('xyz');
  expect(await saved(page)).toEqual({ text: '[ ](Docs(2).docx)xyz', propertyChange: false, failures: [] });
  expect(await savedLinks(page)).toEqual([[' ', 'Docs(2).docx']]);
});

// Under tracking the paste is the author's insertion, and its bold is recorded as their formatting change, as Bold applied
// to their own insertion is: accepting everything gives the bold text, rejecting everything the paragraph as it was.
test('a tracked paste is an insertion that keeps its bold when accepted, and goes when rejected', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ', true);
  await paste(page, '<b>Bold</b> ', 'Bold ');
  const tracked = await saved(page);
  expect(tracked.failures).toEqual([]);
  expect(tracked.text).toBe('Lead +**Bold** +tail');
  const outcome = (accept: boolean) => page.evaluate((accept) => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      if (accept) session.acceptAllRevisions(); else session.rejectAllRevisions();
      const id = Object.keys(session.project().anchorIndex).find((anchor) => /^p:/.test(anchor))!;
      const raw: string = session.raw.getXml(id);
      return { text: session.getAnchorInfo(id).visibleText, bold: /<w:b\b/.test(raw), revisions: /<w:(ins|del|rPrChange)\b/.test(raw) };
    } finally {
      session.close();
    }
  }, accept);
  expect(await outcome(true)).toEqual({ text: 'Lead Bold tail', bold: true, revisions: false });
  expect(await outcome(false)).toEqual({ text: 'Lead tail', bold: false, revisions: false });
});

test('a paste into a list item keeps its bold', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, item('Lead tail'), 'Lead ');
  await paste(page, '<b>Bold</b> ', 'Bold ');
  expect(await saved(page)).toEqual({ text: 'Lead **Bold** tail', propertyChange: false, failures: [] });
});

test('a paste into a table cell keeps its italic', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>'
    + `<w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p>${run('Lead tail')}</w:p></w:tc></w:tr></w:tbl>`, 'Lead ');
  await paste(page, '<i>Slanted</i> ', 'Slanted ');
  expect(await saved(page)).toEqual({ text: 'Lead _Slanted_ tail', propertyChange: false, failures: [] });
});

test('one undo takes the whole paste back', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, PASTE, 'Bold link ');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await page.evaluate(() => (window as any).block().focus());
  await page.keyboard.press('Control+Z');
  expect(await saved(page)).toEqual({ text: 'Lead tail', propertyChange: false, failures: [] });
});

test('a pasted picture whose image the clipboard holds is saved where it was pasted, and shown', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, `<img src="${DOT}" alt="dot">X`, 'X');
  expect(await saved(page)).toEqual({ text: 'Lead [picture dot 0.75x0.75]Xtail', propertyChange: false, failures: [] });
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('img').length)).toBe(1);
});

test('a pasted picture is saved in an empty paragraph too', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:p/>', '');
  await paste(page, `<img src="${DOT}" alt="dot"><b>X</b>`, 'X');
  expect(await saved(page)).toEqual({ text: '[picture dot 0.75x0.75]**X**', propertyChange: false, failures: [] });
});

test('a pasted picture whose image is elsewhere is not shown, and is reported; the rest of the paste is kept', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, '<b>Web</b> <img src="https://example.com/picture.png" alt="remote">X', 'Web X');
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('img').length)).toBe(0);
  expect(await saved(page)).toEqual({ text: 'Lead **Web** Xtail', propertyChange: false, failures: ['image_insert_not_supported'] });
});

test('a pasted picture the session cannot insert (an SVG image) is not shown, and is reported', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, `<img src="data:image/svg+xml;base64,${btoa('<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"/>')}" alt="vector">X`, 'X');
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('img').length)).toBe(0);
  expect(await saved(page)).toEqual({ text: 'Lead Xtail', propertyChange: false, failures: ['image_insert_not_supported'] });
});

test('pictures pasted together are saved in the order the page shows them', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, `<img src="${DOT}" alt="A"><img src="${DOT}" alt="B"><img src="${DOT}" alt="C">X`, 'X');
  expect(await saved(page)).toEqual({ text: 'Lead [picture A 0.75x0.75][picture B 0.75x0.75][picture C 0.75x0.75]Xtail',
    propertyChange: false, failures: [] });
});

test('a picture pasted just before a picture the paragraph holds is not kept out of order, and is reported', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, `<img src="${DOT}" alt="A">`, '');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await page.evaluate(() => {
    const block = (window as any).block() as HTMLElement;
    block.focus();
    const picture = block.querySelector('img')!;
    const range = document.createRange();
    range.setStartBefore(picture);
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await paste(page, `<img src="${DOT}" alt="B">`, '');
  expect(await saved(page)).toEqual({ text: 'Lead [picture A 0.75x0.75]tail', propertyChange: false, failures: ['image_insert_not_supported'] });
  expect(await page.evaluate(() => Array.from((window as any).block().querySelectorAll('img')).map((img: any) => img.alt))).toEqual(['A']);
});

test('a picture pasted with text just before a picture the paragraph holds is not kept out of order either', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, `<img src="${DOT}" alt="A">`, '');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await page.evaluate(() => {
    const block = (window as any).block() as HTMLElement;
    block.focus();
    const range = document.createRange();
    range.setStartBefore(block.querySelector('img')!);
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await paste(page, `XY<img src="${DOT}" alt="B">`, 'XY');
  expect(await saved(page)).toEqual({ text: 'Lead XY[picture A 0.75x0.75]tail', propertyChange: false, failures: ['image_insert_not_supported'] });
});

test('a pasted picture is saved at the size the page shows it', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, `<img src="${DOT}" alt="sized" style="width:200px;height:100px">X`, 'X');
  expect(await saved(page)).toEqual({ text: 'Lead [picture sized 150x75]Xtail', propertyChange: false, failures: [] });
});

test('a pasted link to a bookmark of the document is saved as a link to that bookmark', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, '<a href="#_Toc1">see above</a> ', 'see above ');
  expect(await saved(page)).toEqual({ text: 'Lead [see above](#_Toc1) tail', propertyChange: false, failures: [] });
});

test('a pasted link to a bookmark is kept as one in an empty paragraph too', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:p/>', '');
  const href = await page.evaluate(() => `${location.href.split('#')[0]}#_Toc1`);
  await paste(page, `<a href="${href}">see above</a>`, 'see above');
  expect(await saved(page)).toEqual({ text: '[see above](#_Toc1)', propertyChange: false, failures: [] });
});

test('a pasted relative link is not kept in an empty paragraph either, and is reported', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:p/>', '');
  await paste(page, '<a href="/relative/page">there</a>', 'there');
  expect(await saved(page)).toEqual({ text: 'there', propertyChange: false, failures: ['invalid_hyperlink_target'] });
});

test('a pasted relative link, which the browser resolves against the host page, is not kept, and is reported', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, '<a href="/relative/page">there</a> ', 'there ');
  expect(await saved(page)).toEqual({ text: 'Lead there tail', propertyChange: false, failures: ['invalid_hyperlink_target'] });
});

test('a formatted emoji pasted just before another emoji keeps its bold, and the document still saves', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead \u{1F600} tail')}</w:p>`, 'Lead ');
  await paste(page, '<b>\u{1F603}</b>', '\u{1F603}');
  expect(await saved(page)).toEqual({ text: 'Lead **\u{1F603}**\u{1F600} tail', propertyChange: false, failures: [] });
});

test('a formatted emoji pasted over a selected emoji keeps its bold, and the document still saves', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead \u{1F600} tail')}</w:p>`, 'Lead ');
  await page.keyboard.press('Shift+ArrowRight');
  await paste(page, '<b>\u{1F603}</b>', '\u{1F603}');
  expect(await saved(page)).toEqual({ text: 'Lead **\u{1F603}** tail', propertyChange: false, failures: [] });
});

test('a bold word pasted just before the same word keeps its bold', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await paste(page, '<b>tail</b>', 'tail');
  expect(await saved(page)).toEqual({ text: 'Lead **tail**tail', propertyChange: false, failures: [] });
});

test('a paste with leading spaces into an empty paragraph keeps its bold on the right words', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, '<w:p/>', '');
  await paste(page, '&nbsp; x <b>Bold</b> y', '  x Bold y');
  expect(await saved(page)).toEqual({ text: 'x **Bold** y', propertyChange: false, failures: [] });
});

test('a list item that takes a paste with a picture the session refuses no longer shows it once the edit commits', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, item('Lead tail'), 'Lead ');
  await page.evaluate((html) => document.execCommand('insertHTML', false, html),
    `<img src="data:image/svg+xml;base64,${btoa('<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"/>')}" alt="vector">`);
  expect(await saved(page)).toEqual({ text: 'Lead tail', propertyChange: false, failures: ['image_insert_not_supported'] });
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('img').length)).toBe(0);
});

// With revisions hidden a list item is not redrawn after typing; one that took a paste is, so a link the session did not
// keep is not left on the page. Its number is the document's.
test('a list item that takes a paste with a link the editor does not keep no longer shows it, under its own number', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, item('First item') + `<w:p>${run('Between')}</w:p>` + item('Lead tail'), 'Lead ');
  await paste(page, '<a href="/relative/page">there</a> ', 'there ');
  expect(await saved(page)).toEqual({ text: 'Lead there tail', propertyChange: false, failures: ['invalid_hyperlink_target'] });
  expect(await page.evaluate(() => {
    const block = (window as any).block() as HTMLElement;
    return { links: block.querySelectorAll('a[href]').length, number: block.querySelector(':scope > [data-list-marker]')?.textContent };
  })).toEqual({ links: 0, number: '2.' });
});

test('a pasted link to a bookmark is kept on a page with a base address of its own', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  // A link to a bookmark copied in the page is written against the page's base address.
  const base = await page.evaluate(() => {
    const element = document.createElement('base');
    element.href = `${location.origin}/assets/`;
    document.head.prepend(element);
    return element.href;
  });
  await paste(page, `<a href="${base}#_Toc1">see above</a> `, 'see above ');
  expect(await saved(page)).toEqual({ text: 'Lead [see above](#_Toc1) tail', propertyChange: false, failures: [] });
});

test('a link to a script a host inserts with insertHTML is not kept, and is reported; its text is', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Lead tail')}</w:p>`, 'Lead ');
  await page.evaluate(() => document.execCommand('insertHTML', false, '<a href="javascript:void(0)">here</a> '));
  expect(await saved(page)).toEqual({ text: 'Lead here tail', propertyChange: false, failures: ['invalid_hyperlink_target'] });
});

test('control: plain text pasted into a bold run takes its bold, as typed text does', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page, `<w:p>${run('Bold lead', '<w:b/>')}${run(' tail')}</w:p>`, 'Bold');
  await paste(page, '<span>plain</span>', 'plain');
  expect(await saved(page)).toEqual({ text: '**Boldplain lead** tail', propertyChange: false, failures: [] });
});

test('control: text typed at the start of a bold run after plain text is saved as before', async ({ page }) => {
  await open(page, `<w:p>${run('Plain ')}${run('bold', '<w:b/>')}</w:p>`, 'Plain ');
  await page.keyboard.type('x');
  const result = await saved(page);
  expect(result.failures).toEqual([]);
  expect(result.text).toBe('Plain x**bold**');
});

// The page shows text typed at the start of a bold run just after a tab in bold, where the session gives it the tab's run;
// no paste is involved, so it is saved as before, not as the page shows it.
test('control: text typed just after a tab, at the start of a bold run, is saved as before', async ({ page }) => {
  await open(page, `<w:p>${run('Plain')}<w:r><w:tab/></w:r>${run('bold', '<w:b/>')}</w:p>`, '');
  await page.evaluate(() => {
    const block = (window as any).block() as HTMLElement;
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    let bold: Node | null = null;
    for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.textContent === 'bold') bold = node;
    const range = document.createRange();
    range.setStart(bold!, 0);
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.type('x');
  expect(await page.evaluate(() => window.getComputedStyle(window.getSelection()!.anchorNode!.parentElement!).fontWeight)).toBe('700');
  expect(await saved(page)).toEqual({ text: 'Plainx**bold**', propertyChange: false, failures: [] });
});

