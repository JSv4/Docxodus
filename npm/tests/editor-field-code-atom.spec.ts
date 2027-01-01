import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';
import { test, expect, Page } from '@playwright/test';
import { build } from 'esbuild';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// Issue #1875: a field whose code holds another field's result shows only its own result. The session still counts
// the hidden result as the paragraph's text, so in the editor the field is one atom, a field marker whose cached text is
// the session's text for the whole field. Backspace or Delete beside it removes that text whole (not just the hidden
// part), typing goes before or after the field, the arrow keys step over it, and a link around it stays inert to a
// click, as every link in the editor is. A link built from a merged address is no atom (issue #1899): see below.

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const code = (text: string) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instruction: string, result: string) => char('begin') + instruction + char('separate') + result + char('end');

const fields = [
  // { IF { PAGE } > 1 "Later" "First" }: the nested PAGE's cached 1 is code.
  { name: 'an IF atom', hidden: '1', shown: 'First', link: null,
    xml: field(code(' IF ') + field(code(' PAGE '), run('1')) + code(' &gt; 1 "Later" "First" '), run('First')) },
  // The same in a link holding nothing else: the link is the atom's box, taken and stepped over with it.
  { name: 'an IF atom alone in a link', hidden: '1', shown: 'Linked', link: '#linked',
    xml: '<w:hyperlink w:anchor="linked">'
      + field(code(' IF ') + field(code(' PAGE '), run('1')) + code(' &gt; 1 "Later" "Linked" '), run('Linked')) + '</w:hyperlink>' },
] as const;
const linkedIf = fields[1].xml;

// { HYPERLINK "{ MERGEFIELD Url }" }: the merged address is code, and the link's target. The link shows Visit.
const mergedLink = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '), run('Visit'));

/** Where the field's characters sit: in runs of their own, or the begin character in the run of the text before the
 *  field, or the end character in the run of the text after it, as generated documents often write them. */
type Shape = 'apart' | 'lead' | 'tail';

function paragraph(fieldXml: string, shape: Shape, tail = ' tail') {
  if (shape === 'lead') return '<w:r><w:t xml:space="preserve">Lead </w:t><w:fldChar w:fldCharType="begin"/></w:r>'
    + fieldXml.slice(char('begin').length) + run(tail);
  if (shape === 'tail') return run('Lead ') + fieldXml.slice(0, -char('end').length)
    + `<w:r><w:fldChar w:fldCharType="end"/><w:t xml:space="preserve">${tail}</w:t></w:r>`;
  return run('Lead ') + fieldXml + (tail ? run(tail) : '');
}

/** Open the paragraph `paragraph` builds around `fieldXml`, ending in `around.tail`, after the paragraphs
 *  `around.before` and before `around.after`; with `noteAt`, a footnote cited at that offset of it (or at each), the first
 *  citation's run then moved beside the run of the paragraph's `n`th field character of a type, when `noteBeside` gives
 *  them as [type, n, side]. */
async function open(page: Page, fieldXml: string, tracked = false, shape: Shape = 'apart', noteAt?: number | number[],
  noteBeside?: readonly ['separate' | 'end', number, 'before' | 'after'],
  around: { tail?: string, before?: string[], after?: string[] } = {}) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ content, tracked, noteAt, noteBeside, before, after }) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    for (const [where, xmls] of [['before', before], ['after', [...after].reverse()]] as const) {
      for (const xml of xmls) {
        if (!s.raw.insertXml(anchor, where, xml.replace(/^<w:(\w+)/, `<w:$1 ${ns}`)).success) throw new Error(`insert ${where}`);
      }
    }
    const edit = s.raw.replaceXml(anchor, `${start}${content}</w:p>`);
    if (!edit.success) throw new Error(JSON.stringify(edit));
    // The paragraph is the one holding the field's code.
    const own = () => Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:') && s.raw.getXml(a).includes('instrText'))!;
    if (noteAt !== undefined) {
      for (const at of [noteAt].flat().reverse()) {
        if (!s.insertFootnote(own(), at, 'A note.').success) throw new Error('insertFootnote');
      }
      if (noteBeside !== undefined) {
        const [type, n, side] = noteBeside;
        const id = own();
        const doc = new DOMParser().parseFromString(s.raw.getXml(id), 'application/xml');
        const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const citation = doc.getElementsByTagNameNS(W, 'footnoteReference')[0].parentNode as Element;
        const marks = Array.from(doc.getElementsByTagNameNS(W, 'fldChar')).filter((c) => c.getAttributeNS(W, 'fldCharType') === type);
        citation.remove();
        (marks[n - 1].parentNode as Element)[side](citation);
        if (!s.raw.replaceXml(id, new XMLSerializer().serializeToString(doc)).success) throw new Error('move citation');
      }
    }
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.edits = [];
    w.editor = D.DocxEditor.open(container, bytes, D, {
      onEditFailed: (e: unknown) => w.failures.push(e),
      onEdit: (e: unknown) => { w.edits.push(e); w.onEditHook?.(e); },
      ...(tracked ? { trackedChanges: 1 /* TrackedChangeMode.RenderInline */, revisionAuthor: 'Reviewer' } : {}),
    });
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('p[data-anchor][contenteditable="true"]'));
    const index = before.length;
    w.block = () => w.blocks()[index];
  }, { content: paragraph(fieldXml, shape, around.tail), tracked, noteAt, noteBeside, before: around.before ?? [],
    after: around.after ?? [] });
}

/** Collapse the caret at the end of `lead` (before the field) or before ` tail` (after it). */
async function caret(page: Page, side: 'before' | 'after', lead = 'Lead ') {
  await page.evaluate(({ side, lead }) => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const text = n.textContent ?? '';
      if (side === 'before' && text.endsWith(lead)) return window.getSelection()!.collapse(n, text.length);
      if (side === 'after' && text.includes(' tail')) return window.getSelection()!.collapse(n, text.indexOf(' tail'));
    }
    throw new Error(`no text ${side} the field`);
  }, { side, lead });
}

/** The paragraph's text as the saved session holds it, and any edit the editor reported failed. */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
      return { text: s.getAnchorInfo(id).visibleText as string, failures: w.failures as unknown[] };
    } finally { s.close(); }
  });
}

/** The list item's text as the saved session holds it, and any edit the editor reported failed. */
async function savedItem(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const item = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('li:body:'))!;
      return { text: s.getAnchorInfo(item).visibleText as string, failures: w.failures as unknown[] };
    } finally { s.close(); }
  });
}

/** The paragraph's text as the saved session renders it: what a reader sees. */
async function shownText(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
      const body = new DOMParser().parseFromString(s.renderBlock(id), 'text/html').body;
      return (body.textContent ?? '').replace(/[\u200e\u200f]/g, '');
    } finally { s.close(); }
  });
}

for (const { name, hidden, shown, link, xml } of fields) {
  test.describe(`${name}, a field whose code holds a nested result`, () => {
    test('renders one atom that counts the whole field', async ({ page }) => {
      await open(page, xml);
      const atom = await page.evaluate(() => {
        const block: HTMLElement = (window as any).block();
        const markers = Array.from(block.querySelectorAll<HTMLElement>('[data-field]'));
        return {
          count: markers.length,
          kind: markers[0]?.dataset.field,
          type: markers[0]?.dataset.fieldType,
          cached: (window as any).editor.hiddenTextOf(markers[0]),
          editable: markers[0]?.getAttribute('contenteditable'),
          inLink: markers[0]?.closest('a')?.getAttribute('href') ?? null,
          shown: (block.textContent ?? '').replace(/[\u200e\u200f]/g, ''),
          committed: (window as any).editor.hiddenTextOf(block),
        };
      });
      expect(atom).toEqual({
        count: 1, kind: 'atom', type: 'IF', cached: hidden + shown, editable: 'false',
        inLink: link, shown: `Lead ${shown} tail`, committed: `Lead ${hidden}${shown} tail`,
      });
    });

    test('Backspace after the atom removes the field whole', async ({ page }) => {
      await open(page, xml);
      await caret(page, 'after');
      await page.keyboard.press('Backspace');
      expect(await saved(page)).toEqual({ text: 'Lead  tail', failures: [] });
    });

    test('Delete before the atom removes the field whole', async ({ page }) => {
      await open(page, xml);
      await caret(page, 'before');
      await page.keyboard.press('Delete');
      expect(await saved(page)).toEqual({ text: 'Lead  tail', failures: [] });
    });

    test('typing on either side goes before or after the field', async ({ page }) => {
      await open(page, xml);
      await caret(page, 'before');
      await page.keyboard.type('X');
      await caret(page, 'after');
      await page.keyboard.type('Y');
      expect(await saved(page)).toEqual({ text: `Lead X${hidden}${shown}Y tail`, failures: [] });
    });

    test('typing over the selected atom replaces the field with text that shows', async ({ page }) => {
      await open(page, xml);
      await page.evaluate(() => {
        const block: HTMLElement = (window as any).block();
        block.focus();
        const range = document.createRange();
        range.selectNode(block.querySelector('[data-field]')!);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      });
      await page.keyboard.type('R');
      expect(await saved(page)).toEqual({ text: 'Lead R tail', failures: [] });
      expect(await shownText(page)).toBe('Lead R tail');
    });

    test('Shift+ArrowRight selects the atom, and typing replaces the field with text that shows', async ({ page }) => {
      await open(page, xml);
      await caret(page, 'before');
      await page.keyboard.press('Shift+ArrowRight');
      await page.keyboard.type('R');
      expect(await saved(page)).toEqual({ text: 'Lead R tail', failures: [] });
      expect(await shownText(page)).toBe('Lead R tail');
    });

    for (const how of ['Control+C', 'Control+X'] as const) {
      test(`a field copied with ${how} pastes as the text it shows`, async ({ page, context }) => {
        await context.grantPermissions(['clipboard-read', 'clipboard-write']);
        await open(page, xml);
        await page.evaluate(() => {
          const block: HTMLElement = (window as any).block();
          block.focus();
          const range = document.createRange();
          range.selectNode(block.querySelector('[data-field]')!);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        });
        await page.keyboard.press(how);
        await page.evaluate(() => {
          const block: HTMLElement = (window as any).block();
          window.getSelection()!.selectAllChildren(block);
          window.getSelection()!.collapseToEnd();
        });
        await page.keyboard.press('Control+V');
        const kept = how === 'Control+C' ? `${hidden}${shown}` : '';
        expect(await saved(page)).toEqual({ text: `Lead ${kept} tail${shown}`, failures: [] });
        expect(await shownText(page)).toBe(`Lead ${how === 'Control+C' ? shown : ''} tail${shown}`);
      });
    }

    test('ArrowRight steps from before the atom to after it', async ({ page }) => {
      await open(page, xml);
      await caret(page, 'before');
      await page.keyboard.press('ArrowRight');
      await page.keyboard.type('Y');
      expect(await saved(page)).toEqual({ text: `Lead ${hidden}${shown}Y tail`, failures: [] });
    });

    test('ArrowLeft steps from after the atom to before it', async ({ page }) => {
      await open(page, xml);
      await caret(page, 'after');
      await page.keyboard.press('ArrowLeft');
      await page.keyboard.type('Z');
      expect(await saved(page)).toEqual({ text: `Lead Z${hidden}${shown} tail`, failures: [] });
    });
  });
}

test('clicking a link around an atom does not follow it', async ({ page }) => {
  await open(page, linkedIf);
  const before = page.url();
  await page.locator('p[data-anchor][contenteditable="true"] [data-field="atom"]').click();
  await page.waitForTimeout(200);
  expect(page.url()).toBe(before);
  expect(await page.evaluate(() => location.hash)).toBe('');
  expect(await saved(page)).toEqual({ text: 'Lead 1Linked tail', failures: [] });
});

test('clicking a link in an atom\'s result does not follow it', async ({ page }) => {
  // { IF { PAGE } > 1 "Later" "{ HYPERLINK "#inner" }" }: the IF is one atom, the link inside its result.
  await open(page, field(code(' IF ') + field(code(' PAGE '), run('1')) + code(' &gt; 1 "Later" "Inner" '),
    field(code(' HYPERLINK "#inner" '), run('Inner'))));
  const before = page.url();
  await page.locator('p[data-anchor][contenteditable="true"] [data-field="atom"] a').click();
  await page.waitForTimeout(200);
  expect(page.url()).toBe(before);
  expect(await page.evaluate(() => location.hash)).toBe('');
  expect(await saved(page)).toEqual({ text: 'Lead 1Inner tail', failures: [] });
});

// Issue #1899: a link built from a merged address is an ordinary link whose display text is edited in place, not an atom.
// A hidden code marker at the link's start counts the merged address, as the session does. It shows nothing: Backspace
// and Delete act past it, and while the link shows text, an edit that takes it with the text beside it leaves it, which
// would otherwise take the address from the field's code.

/** Select [start, end) of the merged link's display text, Visit: a caret when they are equal. */
async function inDisplayText(page: Page, start: number, end = start) {
  await page.evaluate(({ start, end }) => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const walker = document.createTreeWalker(block.querySelector('a[href]:not(.footnote-ref)')!, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const at = (n.textContent ?? '').indexOf('Visit');
      if (at < 0) continue;
      const range = document.createRange();
      range.setStart(n, at + start);
      range.setEnd(n, at + end);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      return;
    }
    throw new Error('no display text');
  }, { start, end });
}

/** The saved paragraph's link as the session renders it, without tracked deletions: its target and the text it shows. */
async function savedLink(page: Page, n = 0) {
  return page.evaluate((n) => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
      const a = new DOMParser().parseFromString(s.renderBlock(id), 'text/html').querySelectorAll('a[href]')[n];
      a?.querySelectorAll('del').forEach((deleted) => deleted.remove());
      return a ? { href: a.getAttribute('href'), text: (a.textContent ?? '').replace(/[‎‏]/g, '') } : null;
    } finally { s.close(); }
  }, n);
}

test.describe('a link built from a merged address', () => {
  test('is a link whose start holds a code marker counting the address', async ({ page }) => {
    await open(page, mergedLink);
    expect(await page.evaluate(() => {
      const w = window as any;
      const block: HTMLElement = w.block();
      const link = block.querySelector<HTMLElement>('a[href]')!;
      const marker = link.querySelector<HTMLElement>('[data-field]')!;
      const before = document.createRange();
      before.setStart(link, 0);
      before.setEndBefore(marker);
      return {
        href: link.getAttribute('href'), fields: block.querySelectorAll('[data-field]').length, kind: marker.dataset.field,
        atStart: before.toString(), counted: w.editor.hiddenTextOf(marker),
        shown: (link.textContent ?? '').replace(/[‎‏]/g, ''), committed: w.editor.hiddenTextOf(block),
      };
    })).toEqual({ href: '#merged', fields: 1, kind: 'code', atStart: '', counted: '#merged', shown: 'Visit',
      committed: 'Lead #mergedVisit tail' });
  });

  // Typed at the display text's start or inside it, the text goes into the link, after the hidden address. Typed at its
  // end, it goes after the link, where Chromium types at any link's end.
  for (const shape of ['apart', 'lead', 'tail'] as const) {
    for (const tracked of shape === 'apart' ? [false, true] : [false]) {
      for (const [where, at, linkText, counted] of [
        ['start', 0, 'XVisit', '#mergedXVisit'], ['middle', 2, 'ViXsit', '#mergedViXsit'], ['end', 5, 'Visit', '#mergedVisitX'],
      ] as const) {
        test(`text typed at the ${where} of the display text is saved where typed (${shape} runs${tracked ? ', tracked' : ''})`,
          async ({ page }) => {
            await open(page, mergedLink, tracked, shape);
            await inDisplayText(page, at);
            await page.keyboard.type('X');
            expect(await saved(page)).toEqual({ text: `Lead ${counted} tail`, failures: [] });
            expect(await savedLink(page)).toEqual({ href: '#merged', text: linkText });
            expect((await outsideFields(page)).text).toBe(where === 'end' ? 'Lead X tail' : 'Lead  tail');
            expect(await fieldCount(page)).toBe(2);
            expect((await savedXml(page)).includes('<w:ins ')).toBe(tracked);
          });
      }
    }
  }

  for (const tracked of [false, true]) {
    const suffix = tracked ? ' (tracked)' : '';
    for (const [name, act, text, linkText] of [
      ['Backspace at the start of the display text takes the character before the link',
        async (page: Page) => { await inDisplayText(page, 0); await page.keyboard.press('Backspace'); }, 'Lead#mergedVisit tail', 'Visit'],
      ['Delete just before the link takes the first character of its display text',
        async (page: Page) => { await caret(page, 'before'); await page.keyboard.press('Delete'); }, 'Lead #mergedisit tail', 'isit'],
      ['deleting part of the display text keeps the link',
        async (page: Page) => { await inDisplayText(page, 1, 4); await page.keyboard.press('Delete'); }, 'Lead #mergedVt tail', 'Vt'],
      ['deleting from the text before the link into its display text keeps the link',
        async (page: Page) => {
          await page.evaluate(() => {
            const block: HTMLElement = (window as any).block();
            block.focus();
            const lead = document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode() as Text;
            const walker = document.createTreeWalker(block.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
            let shown = walker.nextNode() as Text;
            while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
            const range = document.createRange();
            range.setStart(lead, 1);
            range.setEnd(shown, shown.data.indexOf('Visit') + 2);
            window.getSelection()!.removeAllRanges();
            window.getSelection()!.addRange(range);
          });
          await page.keyboard.press('Delete');
        }, 'L#mergedsit tail', 'sit'],
      ['typing over all of the display text keeps the link',
        async (page: Page) => { await inDisplayText(page, 0, 5); await page.keyboard.type('Go'); }, 'Lead #mergedGo tail', 'Go'],
    ] as const) {
      test(`${name}${suffix}`, async ({ page }) => {
        await open(page, mergedLink, tracked);
        await act(page);
        expect(await saved(page)).toEqual({ text, failures: [] });
        expect(await savedLink(page)).toEqual({ href: '#merged', text: linkText });
        expect(await fieldCount(page)).toBe(2);
      });
    }

    // With nothing left to show, the link goes, and its field with it: its code alone would be text nobody sees.
    for (const [how, act] of [
      ['a selection', async (page: Page) => { await inDisplayText(page, 0, 5); await page.keyboard.press('Delete'); }],
      ['Backspace', async (page: Page) => {
        await inDisplayText(page, 5);
        for (let i = 0; i < 5; i++) await page.keyboard.press('Backspace');
      }],
    ] as const) {
      test(`deleting all of the display text by ${how} removes the field, its address too${suffix}`, async ({ page }) => {
        await open(page, mergedLink, tracked);
        await act(page);
        expect(await saved(page)).toEqual({ text: 'Lead  tail', failures: [] });
        expect(await outsideFields(page)).toEqual({ text: 'Lead  tail', inserted: false });
        if (tracked) {
          // The field stays as a deletion, its address with it.
          expect(await savedXml(page)).toMatch(/<w:delText[^>]*>#merged<\/w:delText>[\s\S]*<w:delText[^>]*>Visit<\/w:delText>/);
        } else {
          expect(await blockText(page)).toBe('Lead  tail');
          expect(await fieldCount(page)).toBe(0);
        }
      });
    }

    // So it does when the page shows the link with no target, as for a merged address that is a script: the markers are
    // still the link's.
    test(`deleting all of the display text of a link to a merged script address removes the field, its address too${suffix}`,
      async ({ page }) => {
        await open(page, mergedLink.replace('#merged', 'javascript:void(0)'), tracked);
        expect(await page.evaluate(() => !!(window as any).block().querySelector('a:not([href]) [data-field="code"]'))).toBe(true);
        await selectTexts(page, ['Visit', 0], ['Visit', 5]);
        await page.keyboard.press('Delete');
        expect(await saved(page)).toEqual({ text: 'Lead  tail', failures: [] });
        expect(await outsideFields(page)).toEqual({ text: 'Lead  tail', inserted: false });
      });
  }

  test('a copy of part of the display text is that text', async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, mergedLink);
    await inDisplayText(page, 1, 4);
    const { text, html } = await clipboardAfter(page, 'Control+C');
    expect(text).toBe('isi');
    expect(html).not.toMatch(/data-committed-text|data-field-cached|data-field-text/);
  });

  // The selection holds the code marker: the link goes whole, and the clipboard holds the text it showed.
  test('a cut of the whole link takes the field and puts its display text on the clipboard', async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, mergedLink);
    await page.evaluate(() => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      const range = document.createRange();
      range.selectNode(block.querySelector('a[href]')!);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    const { text, html } = await clipboardAfter(page, 'Control+X');
    expect(text).toBe('Visit');
    expect(html).not.toMatch(/data-committed-text|data-field-cached|data-field-text/);
    expect(await saved(page)).toEqual({ text: 'Lead  tail', failures: [] });
    expect(await fieldCount(page)).toBe(0);
  });

  test('a click in the display text does not follow the link, and typing there edits it', async ({ page }) => {
    await open(page, mergedLink);
    const before = page.url();
    // The left edge of the display text's "s".
    const at = await page.evaluate(() => {
      const walker = document.createTreeWalker((window as any).block().querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
      let shown = walker.nextNode() as Text;
      while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
      const range = document.createRange();
      range.setStart(shown, shown.data.indexOf('Visit') + 2);
      range.setEnd(shown, shown.data.indexOf('Visit') + 3);
      const box = range.getBoundingClientRect();
      return { x: box.left + 1, y: box.top + box.height / 2 };
    });
    await page.mouse.click(at.x, at.y);
    await page.waitForTimeout(200);
    expect(page.url()).toBe(before);
    expect(await page.evaluate(() => location.hash)).toBe('');
    await page.keyboard.type('Z');
    expect(await saved(page)).toEqual({ text: 'Lead #mergedViZsit tail', failures: [] });
    expect(await savedLink(page)).toEqual({ href: '#merged', text: 'ViZsit' });
  });

  // A drag would move the link's code marker as the browser's own markup, which the session never receives.
  test('a drag of the whole link is not started', async ({ page }) => {
    await open(page, mergedLink);
    expect(await page.evaluate(() => {
      const block: HTMLElement = (window as any).block();
      const link = block.querySelector('a[href]')!;
      const range = document.createRange();
      range.selectNode(link);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      const event = new DragEvent('dragstart', { bubbles: true, cancelable: true, dataTransfer: new DataTransfer() });
      link.dispatchEvent(event);
      return event.defaultPrevented;
    })).toBe(true);
  });
});

// Whatever takes a link's hidden code markers with the text beside them, a word deletion, a selection from the paragraph
// before or a key at the paragraph's start among them, the address stays in the field's code while the link shows text.

// { HYPERLINK "{ MERGEFIELD Host }{ MERGEFIELD Path }" }: two merged parts, two code markers, the address in their order.
const twoPartLink = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Host '), run('#host'))
  + field(code(' MERGEFIELD Path '), run('-path')) + code('" '), run('Visit'));

/** Make the paragraph a list item. */
async function asListItem(page: Page) {
  await page.evaluate(() => (window as any).block().focus());
  await page.evaluate(() => (window as any).editor.toggleList('decimal'));
  await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
    .toBe(true);
}

/** Type X right after the list item's first code marker, then delete the X: the item's saved text after each. */
async function typedAfterFirstMarkerThenDeleted(page: Page) {
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const range = document.createRange();
    range.setStartAfter(block.querySelector('[data-field="code"]')!);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.type('X');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  const typed = await savedItem(page);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) {
      if (!n.parentElement!.closest('[data-field]') && n.data.includes('X')) return window.getSelection()!.collapse(n, n.data.indexOf('X') + 1);
    }
    throw new Error('no X');
  });
  await page.keyboard.press('Backspace');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return [typed, await savedItem(page)];
}

/** Select from `start` characters into the first paragraph to `end` characters into the merged link's display text. */
async function fromFirstIntoDisplayText(page: Page, start: number, end: number) {
  await page.evaluate(({ start, end }) => {
    const [first, second] = (window as any).blocks() as HTMLElement[];
    first.focus();
    const walker = document.createTreeWalker(second.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
    let shown = walker.nextNode() as Text;
    while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
    const range = document.createRange();
    range.setStart(document.createTreeWalker(first, NodeFilter.SHOW_TEXT).nextNode()!, start);
    range.setEnd(shown, shown.data.indexOf('Visit') + end);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { start, end });
}

/** Each saved paragraph's text, and its link, if it has one, as `savedLink` gives it. */
async function savedParagraphs(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      // The body's paragraphs, not a note's.
      return Object.keys(s.project().anchorIndex).filter((a) => a.startsWith('p:body:')).map((id) => {
        const text = s.getAnchorInfo(id).visibleText as string;
        // A paragraph whose mark is a tracked deletion renders with the next one, not on its own.
        if (/<w:pPr\b[\s\S]*<w:rPr\b[\s\S]*<w:del\b[\s\S]*<\/w:pPr>/.test(s.raw.getXml(id))) return { text, links: [] };
        // Each link in order; one split around a note citation is its pieces, read as one.
        const links: { href: string | null, text: string }[] = [];
        for (const piece of Array.from(new DOMParser().parseFromString(s.renderBlock(id), 'text/html')
          .querySelectorAll<HTMLElement>('a[href]:not(.footnote-ref, .endnote-ref, .comment-marker)'))) {
          piece.querySelectorAll('del').forEach((deleted) => deleted.remove());
          const shown = (piece.textContent ?? '').replace(/[\u200e\u200f]/g, '');
          if (piece.dataset.linkPiece === 'next' && links.length) links[links.length - 1].text += shown;
          else links.push({ href: piece.getAttribute('href'), text: shown });
        }
        return { text, links };
      });
    } finally { s.close(); }
  });
}

/** Saved paragraphs as one: their text run together and their links. Untracked, a join leaves one paragraph; tracked,
 *  the join is only recorded, the paragraphs stay two, and a space is inserted at the join, as between any two. */
function joined(paragraphs: { text: string, links: { href: string | null, text: string }[] }[], tracked: boolean) {
  expect(paragraphs.length).toBe(tracked ? 2 : 1);
  return { text: paragraphs.map((p) => p.text).join(''), links: paragraphs.flatMap((p) => p.links) };
}

/** The text of two paragraphs joined, `kept` and `rest` the two ends: tracked, with the space recorded between them. */
const joinOf = (kept: string, rest: string, tracked: boolean) => (tracked ? `${kept} ${rest}` : kept + rest);

/** Of the saved body paragraph holding a field's code: whether each note citation is in its first field's result,
 *  between that field's separate and end characters, and the text it shows bold. */
async function savedLinkParagraph(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const xml = Object.keys(s.project().anchorIndex).filter((a) => a.startsWith('p:body:'))
        .map((a) => s.raw.getXml(a) as string).find((x) => x.includes('instrText'))!;
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      let depth = 0, inResult = false;
      const cited: boolean[] = [];
      for (const e of Array.from(doc.getElementsByTagNameNS(W, '*'))) {
        const type = e.localName === 'fldChar' ? e.getAttributeNS(W, 'fldCharType') : null;
        if (type === 'begin') depth++;
        else if (type === 'separate' && depth === 1) inResult = true;
        else if (type === 'end' && --depth === 0) inResult = false;
        else if (e.localName === 'footnoteReference') cited.push(inResult);
      }
      const bold = Array.from(doc.getElementsByTagNameNS(W, 't')).filter((t) => {
        const b = Array.from(t.parentElement!.children).find((c) => c.localName === 'rPr')?.querySelector(':scope > b');
        return !!b && !['0', 'false'].includes(b.getAttributeNS(W, 'val') ?? '');
      }).map((t) => t.textContent).join('');
      return { cited, bold };
    } finally { s.close(); }
  });
}

/** Select in the block from `from[1]` characters into the first text holding `from[0]` to `to[1]` characters into the
 *  last text holding `to[0]`. */
async function selectTexts(page: Page, from: readonly [string, number], to: readonly [string, number]) {
  await page.evaluate(({ from, to }) => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    const texts: Text[] = [];
    for (let n = walker.nextNode(); n; n = walker.nextNode()) texts.push(n as Text);
    const start = texts.find((t) => t.data.includes(from[0]))!;
    const end = [...texts].reverse().find((t) => t.data.includes(to[0]))!;
    const range = document.createRange();
    range.setStart(start, start.data.indexOf(from[0]) + from[1]);
    range.setEnd(end, end.data.indexOf(to[0]) + to[1]);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { from, to });
}

test.describe('a link built from a merged address keeps its address', () => {
  for (const tracked of [false, true]) {
    const suffix = tracked ? ' (tracked)' : '';

    // With no space before the link, a word or a line deleted from inside the display text runs on into the text
    // before it, past the markers; one deleted forward from the text before runs on into the display text.
    const unspaced = (shown: string) =>
      run('Lead') + field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '), run(shown)) + run(' tail');
    const inLead = (page: Page) => page.evaluate(() => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      window.getSelection()!.collapse(document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode()!, 2);
    });
    // A line deletion, as Cmd+Backspace on a Mac, through the browser's own editing command.
    const deleteLineBackward = async (page: Page) => {
      const cdp = await page.context().newCDPSession(page);
      for (const type of ['rawKeyDown', 'keyUp'] as const) {
        await cdp.send('Input.dispatchKeyEvent', { type, key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8,
          ...(type === 'rawKeyDown' ? { commands: ['deleteToBeginningOfLine'] } : {}) });
      }
    };
    for (const [how, shown, place, act, text, linkText] of [
      ['a word deleted backward from inside the display text', 'Visit', (page: Page) => inDisplayText(page, 2),
        (page: Page) => page.keyboard.press('Control+Backspace'), '#mergedsit tail', 'sit'],
      ['a line deleted backward from inside the display text', 'Visit', (page: Page) => inDisplayText(page, 2),
        deleteLineBackward, '#mergedsit tail', 'sit'],
      ['a word deleted forward from the text before the link', 'Visit now', inLead,
        (page: Page) => page.keyboard.press('Control+Delete'), 'Le#merged now tail', ' now'],
    ] as const) {
      test(`${how}${suffix}`, async ({ page }) => {
        await openBlocks(page, [unspaced(shown)], tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {});
        await place(page);
        await act(page);
        expect(await saved(page)).toEqual({ text, failures: [] });
        expect(await savedLink(page)).toEqual({ href: '#merged', text: linkText });
      });
    }

    test(`two code markers taken with the text before the link come back in their order${suffix}`, async ({ page }) => {
      await open(page, twoPartLink, tracked);
      await page.evaluate(() => {
        const block: HTMLElement = (window as any).block();
        block.focus();
        const lead = document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode() as Text;
        const walker = document.createTreeWalker(block.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
        let shown = walker.nextNode() as Text;
        while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
        const range = document.createRange();
        range.setStart(lead, 1);
        range.setEnd(shown, shown.data.indexOf('Visit') + 2);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      });
      await page.keyboard.press('Delete');
      expect(await saved(page)).toEqual({ text: 'L#host-pathsit tail', failures: [] });
      expect(await savedLink(page)).toEqual({ href: '#host-path', text: 'sit' });
    });

    for (const [where, end, rest, linkText] of [
      ['into the display text', 2, '#mergedsit tail', 'sit'], ['to the display text\'s start', 0, '#mergedVisit tail', 'Visit'],
    ] as const) {
      test(`a selection from the paragraph before ${where}, deleted${suffix}`, async ({ page }) => {
        await openBlocks(page, [run('First'), `<w:p>${paragraph(mergedLink, 'apart')}</w:p>`],
          tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {});
        await fromFirstIntoDisplayText(page, 2, end);
        await page.keyboard.press('Delete');
        expect(joined(await savedParagraphs(page), tracked))
          .toEqual({ text: joinOf('Fi', rest, tracked), links: [{ href: '#merged', text: linkText }] });
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });
    }

    // The join takes out the space the engine puts between two paragraphs' texts: what follows the join is the address,
    // even where the display text left after the selection starts with a space.
    test(`a selection from the paragraph before up to a space in the display text, deleted${suffix}`, async ({ page }) => {
      const spaced = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '), run('Go now'));
      await openBlocks(page, [run('First'), `<w:p>${run('Lead ')}${spaced}${run(' tail')}</w:p>`],
        tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {});
      await page.evaluate(() => {
        const [first, second] = (window as any).blocks() as HTMLElement[];
        first.focus();
        const walker = document.createTreeWalker(second.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
        let shown = walker.nextNode() as Text;
        while (!shown.data.includes('Go now')) shown = walker.nextNode() as Text;
        const range = document.createRange();
        range.setStart(document.createTreeWalker(first, NodeFilter.SHOW_TEXT).nextNode()!, 2);
        range.setEnd(shown, shown.data.indexOf('Go now') + 2);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      });
      await page.keyboard.press('Delete');
      expect(joined(await savedParagraphs(page), tracked))
        .toEqual({ text: joinOf('Fi', '#merged now tail', tracked), links: [{ href: '#merged', text: ' now' }] });
      expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
    });

    test(`a selection from the paragraph before into the display text, typed over${suffix}`, async ({ page }) => {
      await openBlocks(page, [run('First'), `<w:p>${paragraph(twoPartLink, 'apart')}</w:p>`],
        tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {});
      await fromFirstIntoDisplayText(page, 2, 2);
      await page.keyboard.type('X');
      expect(joined(await savedParagraphs(page), tracked))
        .toEqual({ text: joinOf('FiX', '#host-pathsit tail', tracked), links: [{ href: '#host-path', text: 'sit' }] });
      expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
    });

    // A link showing nothing keeps its field however the text beside it is edited: only its code is there to take.
    // The page splits a link around a note citation in its display text into pieces, each a link to its target, the code
    // markers in the first (issue #1899). The field keeps the citation, which the editor does not delete, so it stays, and
    // keeps its address, whatever display text is deleted.
    for (const [where, from, to, text, shown] of [
      ['before', 0, 3, 'Lead #mergedit tail', 'it'],
      ['after', 3, 5, 'Lead #mergedVis tail', 'Vis'],
      ['on both sides of', 0, 5, 'Lead #merged tail', null],
    ] as const) {
      test(`the display text ${where} a note citation in the link, deleted, leaves its address${suffix}`, async ({ page }) => {
        await open(page, mergedLink, tracked, 'apart', 'Lead #mergedVis'.length);
        const pieces = () => page.evaluate(() => Array.from((window as any).block().querySelectorAll('a[href]:not(.footnote-ref)'),
          (a: HTMLElement) => [a.getAttribute('href'), a.querySelectorAll('[data-field="code"]').length]));
        expect(await pieces()).toEqual([['#merged', 1], ['#merged', 0]]);
        await page.evaluate(({ from, to }) => {
          const block: HTMLElement = (window as any).block();
          block.focus();
          const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
          const texts: Text[] = [];
          for (let n = walker.nextNode(); n; n = walker.nextNode()) if (n.parentElement!.closest('a[href]:not(.footnote-ref)')) texts.push(n as Text);
          const [vis, it] = [texts.find((t) => t.data.endsWith('Vis'))!, texts.find((t) => t.data.startsWith('it'))!];
          const range = document.createRange();
          range.setStart(from < 3 ? vis : it, from < 3 ? vis.data.length - 3 + from : from - 3);
          range.setEnd(to <= 3 ? vis : it, to <= 3 ? vis.data.length - 3 + to : to - 3);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        }, { from, to });
        await page.keyboard.press('Backspace');
        expect(await saved(page)).toEqual({ text, failures: [] });
        expect(await fieldCount(page)).toBe(2);
        // The citation stays in the field's result: its run holds no text the edit takes.
        expect((await savedLinkParagraph(page)).cited).toEqual([true]);
        // A link left showing only its citation renders as no link.
        if (shown === null) return;
        expect(await page.evaluate(() => {
          const w = window as any;
          const s = w.Docxodus.openTypedSession(w.editor.save());
          try {
            const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
            const body = new DOMParser().parseFromString(s.renderBlock(id), 'text/html').body;
            body.querySelectorAll('del').forEach((deleted) => deleted.remove());
            const links = Array.from(body.querySelectorAll('a[href]:not(.footnote-ref)'));
            return { hrefs: [...new Set(links.map((a) => a.getAttribute('href')))],
              text: links.map((a) => a.textContent ?? '').join('').replace(/[\u200e\u200f]/g, '') };
          } finally { s.close(); }
        })).toEqual({ hrefs: ['#merged'], text: shown });
      });
    }

    // A citation at the start or end of the display text renders beside the link, which the page shows whole, so the
    // editor cannot tell the field stays when all of its text goes; the session keeps the address of a link it leaves.
    for (const [where, beside] of [['start', ['separate', 2, 'after']], ['end', ['end', 2, 'before']]] as const) {
      test(`all of the display text of a link with a note citation at its ${where}, deleted, leaves its address${suffix}`,
        async ({ page }) => {
          await open(page, mergedLink, tracked, 'apart', 0, beside);
          expect(await page.evaluate(() => {
            const block: HTMLElement = (window as any).block();
            const links = Array.from(block.querySelectorAll('a[href]:not(.footnote-ref)'));
            return { links: links.map((a) => [a.textContent!.replace(/[\u200e\u200f]/g, ''), a.querySelectorAll('[data-field="code"]').length]),
              cited: links.some((a) => !!a.querySelector('a.footnote-ref')) || !block.querySelector('a.footnote-ref') };
          })).toEqual({ links: [['Visit', 1]], cited: false });
          await inDisplayText(page, 0, 'Visit'.length);
          await page.keyboard.press('Backspace');
          expect(await saved(page)).toEqual({ text: 'Lead #merged tail', failures: [] });
          expect(await fieldCount(page)).toBe(2);
          expect((await savedLinkParagraph(page)).cited).toEqual([true]);
        });
    }

    // The deletion commits without the block being rendered again when the next key edits the paragraph itself, as
    // Enter does: the page puts the address back where the session kept it, so the split goes where the caret is.
    for (const [where, beside] of [['start', ['separate', 2, 'after']], ['end', ['end', 2, 'before']]] as const) {
      test(`Enter at the paragraph's end after all of the display text of a link with a note citation at its ${where} is deleted${suffix}`,
        async ({ page }) => {
          await open(page, mergedLink, tracked, 'apart', 0, beside);
          await inDisplayText(page, 0, 'Visit'.length);
          await page.keyboard.press('Backspace');
          await page.keyboard.press('End');
          await page.keyboard.press('Enter');
          expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
          expect((await savedParagraphs(page)).map(({ text }) => text.trim())).toEqual(['Lead #merged tail', '']);
        });
    }

    // A list item is not rendered again when its edit is saved: the page puts the address back there too, so text typed
    // after the deletion is saved where it was typed. It goes where the session has it, also when the text after the
    // link starts as the address does.
    for (const tail of [' tail', '#memo123456789']) {
      test(`text typed in a list item after all of the display text of a link with a note citation is deleted, "${tail}" after it${suffix}`,
        async ({ page }) => {
          await open(page, mergedLink, tracked, 'apart', 0, ['end', 2, 'before'], { tail });
          await inDisplayText(page, 0);
          await page.evaluate(() => (window as any).editor.toggleList('decimal'));
          await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
            .toBe(true);
          await inDisplayText(page, 0, 'Visit'.length);
          await page.keyboard.press('Backspace');
          await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
          await typeAtEnd(page, 'X');
          await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
          expect(await savedItem(page)).toEqual({ text: `1. Lead #merged${tail}X`, failures: [] });
        });
    }

    // The address put back in a list item goes in its order with the others the edit took, past a link before it that
    // still shows its text, and after a link ending where it goes, not into that link, also one the page shows with no
    // target. Before a link right after it whose address reads the same or starts the same, it goes before that link,
    // where it was: in that link it was taken with its display text, or not put back at all. Each time, with tracked
    // changes off, the item keeps its markup, not shown again from the session as an item whose page cannot be given the
    // addresses back is. With them shown, every commit draws a list item again to show its tracked changes (#1916).
    const harbor = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Site '), run('#harbor')) + code('" '), run('Gate'));
    const home = '<w:hyperlink w:anchor="home"><w:r><w:t>Home</w:t></w:r></w:hyperlink>';
    const here = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '), run('here'));
    const otherPath = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Host '), run('#host'))
      + field(code(' MERGEFIELD Other '), run('-other')) + code('" '), run('here'));
    for (const [how, fieldXml, notes, act, text] of [
      ['a selection taking a link left showing only a note citation and all of the display text of another',
        mergedLink + run(' and ') + harbor, ['Lead #mergedVis'.length, 'Lead #mergedVisit and #harborGa'.length],
        async (page: Page) => {
          await selectTexts(page, ['Lead', 2], ['te', 2]);
          await page.keyboard.press('Delete');
        }, '1. Le#merged#harbor tailX'],
      ['a link before it that still shows its text', harbor + run(' and ') + mergedLink,
        ['Lead #harborGate and #mergedVis'.length], async () => {}, '1. Lead #harborGate and #merged tailX'],
      ['another link ending where the link starts', home + mergedLink, ['Lead Home#mergedVis'.length], async () => {},
        '1. Lead Home#merged tailX'],
      ['a link shown with no target ending where the link starts, then text typed inside it',
        field(code(' HYPERLINK "javascript:void(0)" '), run('Home')) + mergedLink, ['Lead Home#mergedVis'.length],
        async (page: Page) => {
          await selectTexts(page, ['Home', 2], ['Home', 2]);
          await page.keyboard.type('Y');
        }, '1. Lead HoYme#merged tailX'],
      ['a link to the same address right after it, then all of its display text deleted', mergedLink + here,
        ['Lead #mergedVis'.length], async (page: Page) => {
          await selectTexts(page, ['here', 0], ['here', 4]);
          await page.keyboard.press('Delete');
        }, '1. Lead #merged tailX'],
      ['a link right after it whose address starts the same', twoPartLink + otherPath, ['Lead #host-pathVis'.length],
        async () => {}, '1. Lead #host-path#host-otherhere tailX'],
    ] as const) {
      test(`text typed in a list item after all of the display text of a link with a note citation is deleted, ${how}${suffix}`,
        async ({ page }) => {
          await open(page, fieldXml, tracked, 'apart', [...notes]);
          await page.evaluate(() => (window as any).block().focus());
          await page.evaluate(() => (window as any).editor.toggleList('decimal'));
          await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
            .toBe(true);
          await page.evaluate(() => {
            const w = window as any;
            w.item = w.block();
            w.citations = w.item.querySelectorAll('a.footnote-ref, a.endnote-ref').length;
          });
          await selectTexts(page, ['Vis', 0], ['it', 2]);
          await page.keyboard.press('Backspace');
          await act(page);
          await typeAtEnd(page, 'X');
          await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
          expect(await savedItem(page)).toEqual({ text, failures: [] });
          // The item shows the note citations it showed: the deletion took one off the page, and the item is drawn again
          // from the session, which keeps it (#1924; with tracked changes shown, the commit draws it again anyway: #1916).
          expect(await page.evaluate(() => (window as any).block().querySelectorAll('a.footnote-ref, a.endnote-ref').length))
            .toBe(await page.evaluate(() => (window as any).citations));
        });
    }

    // So it does where nothing comes before the place: the address goes before the link starting there, not into it.
    test(`text typed in a list item after all of the display text of a link with a note citation that opens it is deleted, then all of the next link's${suffix}`,
      async ({ page }) => {
        await open(page, mergedLink + here, tracked, 'apart', 'Lead #mergedVis'.length);
        await page.evaluate(() => (window as any).block().focus());
        await page.evaluate(() => (window as any).editor.toggleList('decimal'));
        await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
          .toBe(true);
        await page.evaluate(() => {
          const w = window as any;
          w.item = w.block();
          w.citations = w.item.querySelectorAll('a.footnote-ref, a.endnote-ref').length;
        });
        await selectTexts(page, ['Lead', 0], ['Lead', 5]);
        await page.keyboard.press('Delete');
        await selectTexts(page, ['Vis', 0], ['it', 2]);
        await page.keyboard.press('Backspace');
        expect(await page.evaluate(() => !(window as any).block().querySelector('a[href] [data-field="code"] ~ [data-field="code"]')))
          .toBe(true);
        await selectTexts(page, ['here', 0], ['here', 4]);
        await page.keyboard.press('Delete');
        await typeAtEnd(page, 'X');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        expect(await savedItem(page)).toEqual({ text: '1. #merged tailX', failures: [] });
        // The item shows the note citations it showed: the deletion took one off the page, and the item is drawn again
        // from the session, which keeps it (#1924; with tracked changes shown, the commit draws it again anyway: #1916).
        expect(await page.evaluate(() => (window as any).block().querySelectorAll('a.footnote-ref, a.endnote-ref').length))
          .toBe(await page.evaluate(() => (window as any).citations));
      });

    // So it does when one edit takes several such links: an address that starts another's takes no other's place, and a
    // marker the browser copied, taken for its link at an earlier edit, goes back in its link's order.
    const path = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Path '), run('#harbor/path')) + code('" '), run('Visit'));
    for (const [how, fieldXml, notes, copied, from, to, text] of [
      ['a link whose address starts the address of a link kept for its note citation', harbor + run(' and ') + path,
        ['Lead #harborGate and #harbor/pathVis'.length], false, ['Gate', 0], ['it', 2], '1. Lead #harbor/path tailX'],
      ['the marker of the second of two links kept for their note citations copied by the browser',
        mergedLink + run(' and ') + harbor, ['Lead #mergedVis'.length, 'Lead #mergedVisit and #harborGa'.length], true,
        ['Vis', 0], ['te', 2], '1. Lead #merged#harbor tailX'],
    ] as const) {
      test(`text typed in a list item after a selection taking all of the display text of two links, ${how}${suffix}`,
        async ({ page }) => {
          await open(page, fieldXml, tracked, 'apart', [...notes]);
          await page.evaluate(() => (window as any).block().focus());
          await page.evaluate(() => (window as any).editor.toggleList('decimal'));
          await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
            .toBe(true);
          if (copied) {
            await page.evaluate(() => {
              const marker = (window as any).block().querySelectorAll('[data-field="code"]')[1] as HTMLElement;
              marker.replaceWith(marker.cloneNode(true));
            });
            // An edit the page saves nothing for yet takes the copy for its link: a letter typed and taken back.
            await typeAtEnd(page, 'Y');
            await page.keyboard.press('Backspace');
          }
          await selectTexts(page, from, to);
          await page.keyboard.press('Delete');
          await typeAtEnd(page, 'X');
          await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
          expect(await savedItem(page)).toEqual({ text, failures: [] });
        });
    }

    // Review of #1915: links whose addresses are alike, each starting the next's, read the same in many places, which
    // made many ways to try while the page searched its text for where the addresses the edit took go back. All of their
    // display text deleted, the session keeps only the last address, of the link with a note citation, and the page gives
    // back that one exactly.
    for (const [how, addresses, last] of [
      ['twelve to `a` before one to `aaaaaaaaaaaab`', Array.from({ length: 12 }, () => 'a'), 'aaaaaaaaaaaab'],
      ['to `a`, `aa` and so on up to thirty `a`s before one to 465 `a`s and `b`',
        Array.from({ length: 30 }, (_, k) => 'a'.repeat(k + 1)), `${'a'.repeat(465)}b`],
    ] as const) {
      test(`text typed in a list item after the display text of links with alike addresses is deleted, ${how}${suffix}`,
        async ({ page }) => {
          const link = (address: string, shown: string) =>
            field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run(address)) + code('" '), run(shown));
          const shown = addresses.map((_, k) => (k ? 'x' : 'Start'));
          const links = addresses.map((address, k) => link(address, shown[k])).join('') + link(last, 'Visit');
          const cited = `Lead ${addresses.map((address, k) => address + shown[k]).join('')}${last}Vis`.length;
          await open(page, links, tracked, 'apart', [cited]);
          await page.evaluate(() => (window as any).block().focus());
          await page.evaluate(() => (window as any).editor.toggleList('decimal'));
          await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
            .toBe(true);
          await selectTexts(page, ['Start', 0], ['it', 2]);
          await page.keyboard.press('Delete');
          await typeAtEnd(page, 'X');
          await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
          expect(await savedItem(page)).toEqual({ text: `1. Lead ${last} tailX`, failures: [] });
        });
    }

    // Where the session's render of the item cannot be read as the page's markers and the ones the edit took, or there
    // is none, the page's text already differs from the session's: the item is shown again from the session rather than
    // left short of the address, so text typed after it goes at its end. The render is made to differ here by giving its
    // marker another text.
    for (const missing of [false, true]) {
      const how = missing ? 'that cannot be rendered' : 'whose render does not match its page';
      test(`text typed in a list item ${how} after a link's display text is deleted${suffix}`, async ({ page }) => {
        await open(page, harbor, tracked, 'apart', ['Lead #harborGa'.length]);
        await page.evaluate(() => (window as any).block().focus());
        await page.evaluate(() => (window as any).editor.toggleList('decimal'));
        await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
          .toBe(true);
        await page.evaluate((missing) => {
          const w = window as any, editor = w.editor;
          const renderInto = w.renderInto = editor.renderInto;
          editor.renderInto = (id: string) => {
            w.stubbed = true;
            if (missing) return null; // every time, until the test gives it back
            editor.renderInto = renderInto;
            const rendered = renderInto.call(editor, id) as HTMLElement;
            rendered.querySelector('[data-field="code"]')!.setAttribute('data-field-cached', '#elsewhere');
            return rendered;
          };
        }, missing);
        await selectTexts(page, ['Ga', 0], ['te', 2]);
        await page.keyboard.press('Delete');
        expect(await page.evaluate(() => (window as any).stubbed)).toBe(true);
        await page.evaluate(() => { const w = window as any; w.editor.renderInto = w.renderInto; });
        await typeAtEnd(page, 'X');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        expect(await savedItem(page)).toEqual({ text: '1. Lead #harbor tailX', failures: [] });
      });
    }

    // A command first commits the block's pending edit, and where the page cannot be given the addresses back the block is
    // shown again from the session and the command stops. The edit the engine took stays, and the host is told of it:
    // a selection across paragraphs typed over stops before its replacement, which it makes in one transaction where the
    // engine has them, and keeps that edit as a footnote inserted does. The host hears of the paragraph that stopped, also
    // where the selection starts in the paragraph before it. The display text goes here with no input event, as while a
    // composition holds it, and the render is made to differ as above.
    for (const command of ['a selection across paragraphs typed over', 'a selection across paragraphs typed over with no transaction',
      'a selection from the paragraph before typed over', 'a footnote inserted'] as const) {
      const across = command !== 'a footnote inserted', from = command.includes('before');
      test(`${command} after all of the display text of a link kept for its note citation went unsettled${suffix}`,
      async ({ page }) => {
        await open(page, harbor, tracked, 'apart', ['Lead #harborGa'.length], undefined,
          { after: [`<w:p>${run('Next')}</w:p>`], before: from ? [`<w:p>${run('First')}</w:p>`] : [] });
        expect(await page.evaluate(({ across, bare, from }) => {
          const w = window as any, block: HTMLElement = w.block(), editor = w.editor;
          if (bare) editor.exports.DocxSessionBridge.BeginTransaction = undefined;
          const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
          for (let n = walker.nextNode(); n; n = walker.nextNode()) {
            if ((n as Text).parentElement!.closest('a[href]:not([data-field])') && ['Ga', 'te'].includes((n as Text).data)) (n as Text).data = '';
          }
          const renderInto = editor.renderInto;
          editor.renderInto = (id: string) => {
            editor.renderInto = renderInto;
            w.stubbed = true;
            const rendered = renderInto.call(editor, id) as HTMLElement;
            rendered.querySelector('[data-field="code"]')!.setAttribute('data-field-cached', '#elsewhere');
            return rendered;
          };
          block.focus();
          const first = (b: HTMLElement) => document.createTreeWalker(b, NodeFilter.SHOW_TEXT).nextNode()!;
          // From the paragraph before, the selection is extended back from this one, where the caret was.
          if (from) window.getSelection()!.setBaseAndExtent(first(block), 2, first(w.blocks()[0]), 1);
          else window.getSelection()!.setBaseAndExtent(first(block), 1, first(w.blocks()[1]), 2);
          if (!across) window.getSelection()!.collapseToStart();
          return typeof editor.exports.DocxSessionBridge.BeginTransaction;
        }, { across, bare: command.endsWith('no transaction'), from })).toBe(command.endsWith('no transaction') ? 'undefined' : 'function');
        expect(await page.evaluate(() => (window as any).block().textContent.includes('Ga'))).toBe(false);
        if (across) await page.keyboard.press('X');
        else await page.evaluate(() => (window as any).editor.insertFootnote('Another.'));
        expect(await page.evaluate(() => (window as any).stubbed)).toBe(true);
        expect(await page.evaluate(() => {
          const w = window as any;
          return w.edits.map((edit: { anchorId: string }) => edit.anchorId === w.editor.anchorIdOf(w.block()));
        })).toEqual([true]);
        expect((await savedParagraphs(page)).map(({ text }) => text.trim()))
          .toEqual([...(from ? ['First'] : []), 'Lead #harbor tail', 'Next']);
        // The command stopped: the document still has its one note.
        expect(await page.evaluate(() => {
          const w = window as any, s = w.Docxodus.openTypedSession(w.editor.save());
          try { return Object.keys(s.project().anchorIndex).filter((a) => /^(p|li):fn:/.test(a)).length; } finally { s.close(); }
        })).toBe(1);
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });
    }

    // A refusal of part of a commit the engine made, as of a paste's link (#1911), is no refusal of the typing: the
    // replacement still stops there and keeps the edit, and the host hears of the refusal once, after the stop. A flush
    // the engine refuses, of the next paragraph's typing, still rolls the whole replacement back.
    for (const refusing of ['part', 'flush'] as const) {
      test(`a selection across paragraphs typed over ${refusing === 'part' ? 'stops and keeps the edit when its flush had a part refused'
        : "rolls back when the next paragraph's flush is refused"}${suffix}`, async ({ page }) => {
        await open(page, harbor, tracked, 'apart', ['Lead #harborGa'.length], undefined, { after: [`<w:p>${run('Next')}</w:p>`] });
        await page.evaluate((refusing) => {
          const w = window as any, block: HTMLElement = w.block(), editor = w.editor;
          const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
          for (let n = walker.nextNode(); n; n = walker.nextNode()) {
            if ((n as Text).parentElement!.closest('a[href]:not([data-field])') && ['Ga', 'te'].includes((n as Text).data)) (n as Text).data = '';
          }
          const renderInto = editor.renderInto;
          editor.renderInto = (id: string) => {
            editor.renderInto = renderInto;
            w.stubbed = true;
            const rendered = renderInto.call(editor, id) as HTMLElement;
            rendered.querySelector('[data-field="code"]')!.setAttribute('data-field-cached', '#elsewhere');
            return rendered;
          };
          const commit = editor.commitTextChange;
          editor.commitTextChange = function (this: any, el: HTMLElement, fullId: string) {
            const error = { code: 'refused', message: 'The engine refused it.' };
            if (refusing === 'flush' && el.textContent!.includes('Next')) {
              w.refused = true;
              this.reportEditFailure(error);
              return { success: false, error };
            }
            const result = commit.call(this, el, fullId);
            if (refusing === 'part' && result?.success && !w.refused) {
              w.refused = true;
              this.reportEditFailure(error);
            }
            return result;
          };
          block.focus();
          const first = (b: HTMLElement) => document.createTreeWalker(b, NodeFilter.SHOW_TEXT).nextNode()!;
          window.getSelection()!.setBaseAndExtent(first(block), 1, first(w.blocks()[1]), 2);
        }, refusing);
        await page.keyboard.press('X');
        expect(await page.evaluate(() => [(window as any).stubbed, (window as any).refused])).toEqual([true, true]);
        expect(await page.evaluate(() => {
          const w = window as any;
          return w.edits.map((edit: { anchorId: string }) => edit.anchorId === w.editor.anchorIdOf(w.block()));
        })).toEqual(refusing === 'part' ? [true] : []);
        expect((await savedParagraphs(page)).map(({ text }) => text.trim()))
          .toEqual([refusing === 'part' ? 'Lead #harbor tail' : 'Lead #harborGate tail', 'Next']);
        expect(await page.evaluate(() => (window as any).failures.map((f: { code?: string }) => f.code))).toEqual(['refused']);
      });
    }

    // Where the session gives no render of the paragraph that stopped alone, it is shown again with the rest of the page.
    // The next paragraph, which the page then holds in a new element, keeps its own link's address: a replacement stops
    // at the paragraph before it, and a format, which each paragraph takes in turn, still reaches it, on the page too.
    for (const command of ['typed over', 'made bold'] as const) {
      test(`a selection across paragraphs ${command} after all of the display text of a link kept for its note citation went unsettled, then shown again with the page, keeps the next paragraph's link${suffix}`,
        async ({ page }) => {
          await open(page, harbor, tracked, 'apart', ['Lead #harborGa'.length], undefined,
            { after: [`<w:p>${run('Next ')}${mergedLink}</w:p>`] });
          await page.evaluate(() => {
            const w = window as any, block: HTMLElement = w.block(), editor = w.editor;
            const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
            for (let n = walker.nextNode(); n; n = walker.nextNode()) {
              if ((n as Text).parentElement!.closest('a[href]:not([data-field])') && ['Ga', 'te'].includes((n as Text).data)) (n as Text).data = '';
            }
            // The reading's render differs from the page; the one to show the paragraph again with is withheld.
            const renderInto = editor.renderInto;
            let calls = 0;
            editor.renderInto = (id: string) => {
              if (++calls === 2) {
                editor.renderInto = renderInto;
                w.withheld = true;
                return null;
              }
              const rendered = renderInto.call(editor, id) as HTMLElement;
              rendered.querySelector('[data-field="code"]')!.setAttribute('data-field-cached', '#elsewhere');
              return rendered;
            };
            block.focus();
            const first = (b: HTMLElement) => document.createTreeWalker(b, NodeFilter.SHOW_TEXT).nextNode()!;
            window.getSelection()!.setBaseAndExtent(first(block), 1, first(w.blocks()[1]), 2);
          });
          if (command === 'typed over') await page.keyboard.press('X');
          else await page.evaluate(() => (window as any).editor.format('bold'));
          expect(await page.evaluate(() => (window as any).withheld)).toBe(true);
          expect((await savedParagraphs(page)).map(({ text }) => text.trim())).toEqual(['Lead #harbor tail', 'Next #mergedVisit']);
          expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
          if (command === 'typed over') {
            // The host hears once, of the paragraph that stopped.
            expect(await page.evaluate(() => {
              const w = window as any;
              return w.edits.map((edit: { anchorId: string }) => edit.anchorId === w.editor.anchorIdOf(w.block()));
            })).toEqual([true]);
          } else expect(await boldInNext(page)).toEqual({ page: true, saved: true });
        });
    }

    // In page view, a refused edit in a paragraph shown over a page break lays the pages out again, the next paragraph's
    // with them: a format across both still reaches the next paragraph, whose link keeps its address.
    test(`a format across a paragraph shown over a page break, whose edit is refused, and the next one keeps the next paragraph's link, in page view${suffix}`,
      async ({ page }) => {
        await openBlocks(page, [run('Alpha') + '<w:r><w:br w:type="page"/></w:r>' + run('Omega'), `<w:p>${run('Next ')}${mergedLink}</w:p>`],
          { paginated: true, ...(tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {}) });
        expect(await page.evaluate(() => {
          const w = window as any, block: HTMLElement = w.block(), editor = w.editor, id = editor.anchorIdOf(block);
          const bridge = editor.exports.DocxSessionBridge;
          for (const name of ['ReplaceText', 'ReplaceTextAtSpan']) {
            const own = bridge[name];
            bridge[name] = (handle: number, target: string, ...rest: unknown[]) => target === id
              ? JSON.stringify({ success: false, error: { code: 'refused', message: 'refused by the test' } })
              : own.call(bridge, handle, target, ...rest);
          }
          const text = document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode() as Text;
          text.data += 'x';
          block.focus();
          w.next = w.blocks().find((b: HTMLElement) => b.textContent!.includes('Next'));
          window.getSelection()!.setBaseAndExtent(text, 1, document.createTreeWalker(w.next, NodeFilter.SHOW_TEXT).nextNode()!, 2);
          return block.getAttribute('data-docx-split-paragraph');
        })).toBe('true');
        await page.evaluate(() => (window as any).editor.format('bold'));
        // The pages were laid out again: the next paragraph is a new element.
        expect(await page.evaluate(() => (window as any).next.isConnected)).toBe(false);
        expect((await savedParagraphs(page)).map(({ text }) => text.trim())).toEqual(['Alpha\nOmega', 'Next #mergedVisit']);
        expect(await boldInNext(page)).toEqual({ page: true, saved: true });
        expect((await page.evaluate(() => (window as any).failures)).length).toBe(1);
      });

    // The address goes back where the session keeps it also where the text before the link reads as the address, so
    // either place gives the same text: deleting that text then deletes it, and the link keeps its address.
    test(`text before a link kept for its note citation that reads as its address, deleted from a list item${suffix}`,
      async ({ page }) => {
        await open(page, run('#harbor') + harbor, tracked, 'apart', ['Lead #harbor#harborGa'.length]);
        await page.evaluate(() => (window as any).block().focus());
        await page.evaluate(() => (window as any).editor.toggleList('decimal'));
        await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
          .toBe(true);
        await selectTexts(page, ['Ga', 0], ['te', 2]);
        await page.keyboard.press('Delete');
        await selectTexts(page, ['#harbor', 0], ['#harbor', 7]);
        await page.keyboard.press('Delete');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        expect((await outsideFields(page, 'li:')).text).toBe('Lead  tail');
        expect(await savedItem(page)).toEqual({ text: '1. Lead #harbor tail', failures: [] });
      });

    // The paragraph is shown again before the host hears of the edit, so a host that moves the focus then keeps it.
    test(`a host that moves the focus as it hears all of a link's display text deleted keeps it${suffix}`, async ({ page }) => {
      await open(page, mergedLink, tracked);
      await page.evaluate(() => {
        const input = document.body.appendChild(document.createElement('input'));
        input.id = 'host-input';
        (window as any).onEditHook = () => input.focus();
      });
      await inDisplayText(page, 0, 'Visit'.length);
      await page.keyboard.press('Backspace');
      await expect.poll(() => page.evaluate(() => (window as any).edits.length)).toBe(1);
      expect(await page.evaluate(() => document.activeElement?.id)).toBe('host-input');
      expect(await saved(page)).toEqual({ text: 'Lead  tail', failures: [] });
    });

    // The edit is committed as any is: when the paragraph is left, the page shows the document's paragraph, the link's
    // display text struck through as a tracked deletion.
    if (tracked) {
      test('all of the display text of a link deleted shows as a tracked deletion once the paragraph is left', async ({ page }) => {
        await open(page, mergedLink, true);
        await inDisplayText(page, 0, 'Visit'.length);
        await page.keyboard.press('Backspace');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        expect(await page.evaluate(() =>
          Array.from((window as any).block().querySelectorAll('del'), (d: Element) => d.textContent).join(''))).toContain('Visit');
      });
    }

    // A marker copy a link took at one edit is that link's at the next: an edit taking another link with the same address
    // whole leaves it.
    test(`a code marker the browser copied stays its link's when another link with the same address is taken${suffix}`,
      async ({ page }) => {
        const gate = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '), run('Gate'));
        await open(page, mergedLink + run(' and ') + gate, tracked);
        await page.evaluate(() => {
          const marker: HTMLElement = (window as any).block().querySelector('[data-field="code"]');
          marker.replaceWith(marker.cloneNode(true));
        });
        await typeAtEnd(page, 'X');
        await selectTexts(page, [' and ', 3], ['Gate', 4]);
        await page.keyboard.press('Delete');
        expect(await saved(page)).toEqual({ text: 'Lead #mergedVisit an tailX', failures: [] });
        expect(await savedLink(page)).toEqual({ href: '#merged', text: 'Visit' });
      });

    // So it does when the next key's edit runs without the block being rendered again: the deletion goes in as its input
    // is read, and the address comes back where the session keeps it.
    for (const tail of ['# tail', '#memo123456789']) {
      test(`text typed at the end after all of the display text of a link with a note citation is deleted, "${tail}" after it${suffix}`,
        async ({ page }) => {
          await open(page, mergedLink, tracked, 'apart', 0, ['end', 2, 'before'], { tail });
          await inDisplayText(page, 0, 'Visit'.length);
          await page.keyboard.press('Backspace');
          // The host hears of the deletion as it goes in.
          expect(await page.evaluate(() => (window as any).edits.length)).toBe(1);
          await page.keyboard.press('End');
          await page.keyboard.type('X');
          expect(await saved(page)).toEqual({ text: `Lead #merged${tail}X`, failures: [] });
          expect((await savedLinkParagraph(page)).cited).toEqual([true]);
        });
    }

    // A word deletion that takes the markers with text before the link leaves them off the page only until its input is
    // read: a command right after it measures the text as the session holds it, the address counted.
    for (const [command, act, text, bold] of [
      ['Control+B on a character of the display text', async (page: Page) => {
        await page.evaluate(() => {
          const block: HTMLElement = (window as any).block();
          const walker = document.createTreeWalker(block.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
          let shown = walker.nextNode() as Text;
          while (!shown.data.includes('sit')) shown = walker.nextNode() as Text;
          const range = document.createRange();
          range.setStart(shown, shown.data.indexOf('sit'));
          range.setEnd(shown, shown.data.indexOf('sit') + 1);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        });
        await page.keyboard.press('Control+b');
      }, '#mergedsit tail', 's'],
      ['Tab at the end', async (page: Page) => {
        await page.keyboard.press('End');
        await page.keyboard.press('Tab');
      }, '#mergedsit tail\t', ''],
    ] as const) {
      test(`${command} right after a word deletion took the link's code markers${suffix}`, async ({ page }) => {
        await openBlocks(page, [unspaced('Visit')], tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {});
        await inDisplayText(page, 2);
        await page.keyboard.press('Control+Backspace');
        await act(page);
        expect(await saved(page)).toEqual({ text, failures: [] });
        expect(await savedLink(page)).toEqual({ href: '#merged', text: 'sit' });
        expect((await savedLinkParagraph(page)).bold).toBe(bold);
      });
    }

    // The markers of a link the session kept showing only a citation stand outside any link: a selection taking them with
    // the text before leaves the address, which the session keeps with the field, and the page puts them back.
    test(`a selection taking the code markers of a link left showing only a note citation${suffix}`, async ({ page }) => {
      await open(page, mergedLink, tracked, 'apart', 0, ['end', 2, 'before']);
      await inDisplayText(page, 0, 'Visit'.length);
      await page.keyboard.press('Backspace');
      await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
      await page.evaluate(() => {
        const block: HTMLElement = (window as any).block();
        block.focus();
        const markers = block.querySelectorAll('[data-field="code"]');
        if (!markers.length) throw new Error('no code markers');
        const range = document.createRange();
        range.setStart(document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode()!, 2);
        range.setEndAfter(markers[markers.length - 1]);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      });
      await page.keyboard.press('Delete');
      await page.keyboard.press('End');
      await page.keyboard.type('X');
      expect(await saved(page)).toEqual({ text: 'Le#merged tailX', failures: [] });
      expect((await savedLinkParagraph(page)).cited).toEqual([true]);
    });

    // Text typed between them goes after them, where the session puts it after the address, so the page's text stays the
    // session's. A list item is not shown again when its edit is saved: deleting that text then takes it, none of the
    // address.
    test(`text typed in a list item between the code markers of a link left showing only a note citation, then deleted${suffix}`,
      async ({ page }) => {
        await open(page, twoPartLink, tracked, 'apart', 0, ['end', 3, 'before']);
        await asListItem(page);
        await inDisplayText(page, 0, 'Visit'.length);
        await page.keyboard.press('Backspace');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        expect(await typedAfterFirstMarkerThenDeleted(page)).toEqual([
          { text: '1. Lead #host-pathX tail', failures: [] }, { text: '1. Lead #host-path tail', failures: [] }]);
      });

    // The markers of two such links stand apart when only a citation is between them: text typed after the first link's
    // citation goes between the two links, where the page shows it.
    test(`text typed after the citation of the first of two links left showing only their note citations${suffix}`,
      async ({ page }) => {
        await open(page, mergedLink + harbor, tracked, 'apart', ['Lead #mergedVis'.length, 'Lead #mergedVisit#harborGa'.length]);
        await selectTexts(page, ['Vis', 0], ['it', 2]);
        await page.keyboard.press('Backspace');
        await selectTexts(page, ['Ga', 0], ['te', 2]);
        await page.keyboard.press('Backspace');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        await page.evaluate(() => {
          const block: HTMLElement = (window as any).block();
          block.focus();
          const range = document.createRange();
          range.setStartAfter(block.querySelector('a.footnote-ref')!);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        });
        await page.keyboard.type('X');
        expect(await saved(page)).toEqual({ text: 'Lead #mergedX#harbor tail', failures: [] });
      });

    // Enter or Backspace at the start of the next link's display text steps over that link's markers only, not the citation
    // the link before still shows: Enter leaves the citation in its paragraph, with its link, and Backspace there, as Delete
    // just before the citation, does nothing, as beside any citation, which the session keeps where it was, and the page
    // too. The browser's own deletion of a citation between two links' markers took the next link and the rest of the
    // paragraph with it.
    for (const [key, where, paragraphs] of [
      ['Enter', 'display text', ['Lead #harbor', '#mergedVisit tail']],
      ['Backspace', 'display text', ['Lead #harbor#mergedVisit tail']],
      ['Delete', 'citation', ['Lead #harbor#mergedVisit tail']],
    ] as const) {
      const how = where === 'citation' ? 'just before the note citation a link left showing only it shows, the next link right after it'
        : 'at the start of the display text of a link right after one left showing only its note citation';
      test(`${key} ${how}${suffix}`, async ({ page }) => {
        await open(page, harbor + mergedLink, tracked, 'apart', 'Lead #harborGa'.length);
        await selectTexts(page, ['Ga', 0], ['te', 2]);
        await page.keyboard.press('Backspace');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        if (where === 'display text') await selectTexts(page, ['Visit', 0], ['Visit', 0]);
        else {
          await page.evaluate(() => {
            const block: HTMLElement = (window as any).block();
            block.focus();
            const range = document.createRange();
            range.setStartBefore(block.querySelector('a.footnote-ref')!);
            window.getSelection()!.removeAllRanges();
            window.getSelection()!.addRange(range);
          });
        }
        await page.keyboard.press(key);
        expect(await page.evaluate(() => (window as any).block().querySelectorAll('a.footnote-ref').length)).toBe(1);
        expect((await savedParagraphs(page)).map(({ text }) => text.trim())).toEqual(paragraphs);
        expect((await savedLinkParagraph(page)).cited).toEqual([true]);
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });
    }

    // The page keeps the citation as the session does: a citation taken from the page alone left the paragraphs after it
    // citing the notes before theirs once one of them was shown again, as the editor numbers the page's citations by the
    // session's notes in order.
    test(`Backspace just after a note citation, then text typed in a later paragraph citing another note${suffix}`,
      async ({ page }) => {
        await open(page, mergedLink, tracked, 'apart', 'Lead'.length, undefined, { after: [`<w:p>${run('Next')}</w:p>`] });
        const typeAfterNext = (typed: string) => page.evaluate((typed) => {
          const next: HTMLElement = (window as any).blocks()[1];
          next.focus();
          const text = document.createTreeWalker(next, NodeFilter.SHOW_TEXT).nextNode() as Text;
          window.getSelection()!.collapse(text, text.data.indexOf('Next') + 4);
          if (typed) document.execCommand('insertText', false, typed);
        }, typed);
        await typeAfterNext('');
        await page.evaluate(() => (window as any).editor.insertFootnote('Second note.'));
        await expect.poll(() => page.evaluate(() => (window as any).blocks()[1].querySelectorAll('a.footnote-ref').length))
          .toBe(1);
        await page.evaluate(() => {
          const block: HTMLElement = (window as any).block();
          block.focus();
          const range = document.createRange();
          range.setStartAfter(block.querySelector('a.footnote-ref')!);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        });
        await page.keyboard.press('Backspace');
        expect(await page.evaluate(() => (window as any).block().querySelectorAll('a.footnote-ref').length)).toBe(1);
        await typeAfterNext('X');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        const cited = () => page.evaluate(() => {
          const citation = (window as any).blocks()[1].querySelector('a.footnote-ref') as HTMLElement;
          const note = document.getElementById(citation.getAttribute('href')!.slice(1));
          return { number: citation.textContent!.trim(), note: note?.textContent?.includes('Second note.') ?? false };
        });
        await expect.poll(cited).toEqual({ number: '2', note: true });
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });

    // A comment marker is hidden: Delete just before one right before a link steps over it and the link's markers, as
    // before the link alone, and takes the first letter of the display text.
    test(`Delete just before a comment marker right before a link${suffix}`, async ({ page }) => {
      await open(page, mergedLink, tracked);
      await selectTexts(page, ['Lead', 0], ['Lead', 5]);
      await page.evaluate(() => (window as any).editor.addComment('Check.'));
      await page.evaluate(() => {
        const block: HTMLElement = (window as any).block();
        block.focus();
        const range = document.createRange();
        range.setStartBefore(block.querySelector('a.comment-marker')!);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      });
      await page.keyboard.press('Delete');
      expect(await saved(page)).toEqual({ text: 'Lead #mergedisit tail', failures: [] });
      expect(await page.evaluate(() => (window as any).editor.listComments().length)).toBe(1);
    });

    // A selection from such a link's display text into the next paragraph joins the two: the session keeps the address,
    // and the join takes out the space put between the two paragraphs' texts as the session holds them.
    test(`a selection from all of the display text of a link with a note citation at its end into the next paragraph, deleted${suffix}`,
      async ({ page }) => {
        await open(page, mergedLink, tracked, 'apart', 0, ['end', 2, 'before'], { tail: '', after: [`<w:p>${run('Next')}</w:p>`] });
        await page.evaluate(() => {
          const [first, second] = (window as any).blocks() as HTMLElement[];
          first.focus();
          const walker = document.createTreeWalker(first.querySelector('a[href]:not(.footnote-ref)')!, NodeFilter.SHOW_TEXT);
          let shown = walker.nextNode() as Text;
          while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
          const range = document.createRange();
          range.setStart(shown, shown.data.indexOf('Visit'));
          range.setEnd(document.createTreeWalker(second, NodeFilter.SHOW_TEXT).nextNode()!, 2);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        });
        await page.keyboard.press('Delete');
        expect(joined(await savedParagraphs(page), tracked).text).toBe(joinOf('Lead #merged', 'xt', tracked));
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });

    // A selection from the paragraph before into the text after such a link, made right after its display text is
    // deleted, is measured with the address the session keeps: the address stays, and the text around it goes.
    test(`a selection from the paragraph before past a link whose display text was just deleted, deleted${suffix}`,
      async ({ page }) => {
        await open(page, mergedLink, tracked, 'apart', 0, ['end', 2, 'before'], { before: [`<w:p>${run('First')}</w:p>`] });
        await inDisplayText(page, 0, 'Visit'.length);
        await page.keyboard.press('Backspace');
        await page.evaluate(() => {
          const [first, second] = (window as any).blocks() as HTMLElement[];
          const walker = document.createTreeWalker(second, NodeFilter.SHOW_TEXT);
          let tail = walker.nextNode() as Text;
          while (!tail.data.includes(' tail')) tail = walker.nextNode() as Text;
          window.getSelection()!.setBaseAndExtent(tail, tail.data.indexOf(' tail') + 2,
            document.createTreeWalker(first, NodeFilter.SHOW_TEXT).nextNode()!, 2);
        });
        await page.keyboard.press('Delete');
        expect(joined(await savedParagraphs(page), tracked).text).toBe(joinOf('Fi', '#mergedail', tracked));
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });

    // In page view a page break in a link's display text puts the rest of it on the next page, where the edit of the
    // first page's paragraph cannot see it: the session keeps the address of a link the edit leaves showing text.
    test(`all of the display text before a page break in a link, deleted in page view${suffix}`, async ({ page }) => {
      const broken = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '),
        run('Vi') + '<w:r><w:br w:type="page"/></w:r>' + run('sit'));
      await openBlocks(page, [paragraph(broken, 'apart')],
        { paginated: true, ...(tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {}) });
      await page.evaluate(() => {
        const block: HTMLElement = (window as any).block();
        block.focus();
        const walker = document.createTreeWalker(block.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
        let shown = walker.nextNode() as Text;
        while (!shown.data.includes('Vi')) shown = walker.nextNode() as Text;
        const range = document.createRange();
        range.setStart(shown, shown.data.indexOf('Vi'));
        range.setEnd(shown, shown.data.indexOf('Vi') + 2);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      });
      await page.keyboard.press('Backspace');
      expect(await saved(page)).toEqual({ text: 'Lead #merged\nsit tail', failures: [] });
      expect(await savedLink(page)).toEqual({ href: '#merged', text: 'sit' });
    });

    // A list item with a page or column break shows in page view as its part before the break, the rest after it, where the
    // session's render of the whole item has the markers of a link to the same address, also right after a column break,
    // which takes no place in the text: they are not taken for the address of a link before the break whose display text
    // is all deleted, which the session leaves out.
    for (const [kind, more] of [['page', 'More '], ['column', '']] as const) {
      test(`text typed in a list item with a ${kind} break after all of the display text of a link is deleted, in page view${suffix}`,
      async ({ page }) => {
        const there = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '), run('there'));
        await openBlocks(page, [paragraph(mergedLink + run(' mid') + `<w:r><w:br w:type="${kind}"/></w:r>` + (more && run(more))
          + there, 'apart')], { paginated: true, ...(tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {}) });
        await page.evaluate(() => (window as any).block().focus());
        await page.evaluate(() => (window as any).editor.toggleList('decimal'));
        await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
          .toBe(true);
        await selectTexts(page, ['Visit', 0], ['Visit', 5]);
        await page.keyboard.press('Backspace');
        await typeAtEnd(page, 'X');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        expect(await savedItem(page)).toEqual({ text: `1. Lead  midX\n${more}#mergedthere tail`, failures: [] });
      });
    }

    // So it is for a note paragraph the page view splits across pages, which shows here only the text before the next
    // page: a link to the same address there is not taken for the link deleted here, and one to another address that
    // starts the next page is the rest's, the item keeping its markup with tracked changes off (with them shown, every
    // commit draws a list item again: #1916). The page view's split is made to fall right before
    // that link by cutting the session's render of the paragraph there.
    for (const [how, address, atBreak] of [
      ['a link to the same address later', 'Url', false], ['another link starting the next page', 'Other', true],
    ] as const) {
      test(`text typed in a numbered note paragraph the page splits after all of the display text of a link is deleted, ${how}${suffix}`,
      async ({ page }) => {
        const there = field(code(' HYPERLINK "') + field(code(` MERGEFIELD ${address} `), run(atBreak ? '#other' : '#merged'))
          + code('" '), run('there'));
        await openSplitNote(page, (words) => run(' ') + mergedLink + run(` ${words} `) + there + run(' tail'), tracked);
        const head = () => page.evaluate(() => ((window as any).block()?.textContent ?? '').replace(/[\u200e\u200f]/g, '')
          .replace(/\u00a0/g, ' ') as string);
        await page.evaluate(() => (window as any).block().focus());
        await page.evaluate(() => (window as any).editor.toggleList('decimal'));
        await expect.poll(() => page.evaluate(() => !!(window as any).block()?.querySelector(':scope > [data-list-marker]')))
          .toBe(true);
        // The page shows the deleted link here and the other on the next page.
        expect(await head()).toContain('Visit');
        expect(await head()).not.toContain('there');
        if (atBreak) {
          await page.evaluate(() => {
            const w = window as any, editor = w.editor, renderInto = editor.renderInto;
            const last = (w.block().textContent as string).replace(/[\u200e\u200f]/g, '').match(/w\d+\s*$/)![0];
            editor.renderInto = (id: string) => {
              editor.renderInto = renderInto;
              const rendered = renderInto.call(editor, id) as HTMLElement;
              const walker = document.createTreeWalker(rendered, NodeFilter.SHOW_TEXT);
              for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) {
                const at = n.data.search(new RegExp(`${last.trim()}\\b`));
                if (at < 0) continue;
                n.data = n.data.slice(0, at + last.length);
                w.cut = true;
              }
              return rendered;
            };
          });
        }
        await page.evaluate(() => { (window as any).head = (window as any).block(); });
        await selectTexts(page, ['Visit', 0], ['Visit', 5]);
        await page.keyboard.press('Backspace');
        expect(await page.evaluate(() => (window as any).cut ?? false)).toBe(atBreak);
        expect(await page.evaluate(() => (window as any).block().querySelectorAll('[data-field="code"]').length)).toBe(0);
        // (with tracked changes shown, the commit draws the item again: #1916)
        if (!tracked) expect(await page.evaluate(() => (window as any).block() === (window as any).head)).toBe(true);
        const before = await savedNote(page);
        const last = (await head()).slice(-6);
        await typeAtEnd(page, 'X');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        const after = await savedNote(page);
        expect(after.replace('X', '')).toBe(before);
        expect(after).toContain(`${last}X`);
        expect(await shownInNotes(page, 'there')).toBe(1);
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });
    }

    // The page's part of such a paragraph has no mark of the split, but is laid out again with the rest of the note when it
    // is committed, or shown again from the session, which a render of it alone would show whole, the rest a second time
    // on the next page. It is shown again here where the session gives no render of it as all of a link's display text
    // goes, the link holding no citation, so left out whole.
    for (const how of ['typed in', 'shown again after all of the display text of a link is deleted in'] as const) {
      const again = how !== 'typed in';
      test(`text ${how} a note paragraph the page splits is shown once, in page view${suffix}`, async ({ page }) => {
        await openSplitNote(page, (words) => run(' ') + mergedLink + run(` ${words} tail`), tracked);
        expect(await page.evaluate(() => (window as any).block().textContent)).not.toContain(' tail');
        expect(await shownInNotes(page, ' tail')).toBe(1);
        const before = await savedNote(page);
        if (again) {
          await page.evaluate(() => {
            const w = window as any, editor = w.editor, renderInto = editor.renderInto;
            editor.renderInto = () => {
              editor.renderInto = renderInto;
              w.stubbed = true;
              return null;
            };
          });
          await selectTexts(page, ['Visit', 0], ['Visit', 5]);
          await page.keyboard.press('Backspace');
          expect(await page.evaluate(() => (window as any).stubbed)).toBe(true);
          expect(await shownInNotes(page, ' tail')).toBe(1);
        }
        await typeAtEnd(page, 'X');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        expect(await shownInNotes(page, ' tail')).toBe(1);
        expect((await savedNote(page)).replace('X', '')).toBe(again ? before.replace('#mergedVisit', '') : before);
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });
    }

    if (tracked) {
      // Under tracking, display text deleted in two edits leaves the field after the first, which marks the text it took
      // deleted in it; the second takes the rest, and the field keeps its address as one holding a note citation does.
      test('Enter at the paragraph\'s end after a link\'s display text is deleted in two edits (tracked)', async ({ page }) => {
        await open(page, mergedLink, true);
        await inDisplayText(page, 0, 2);
        await page.keyboard.press('Backspace');
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        await page.evaluate(() => {
          const block: HTMLElement = (window as any).block();
          block.focus();
          const walker = document.createTreeWalker(block.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
          let shown: Text | null = null;
          for (let n = walker.nextNode(); n; n = walker.nextNode()) if (!n.parentElement!.closest('del')) shown = n as Text;
          if (shown?.data !== 'sit') throw new Error(`display text left: ${shown?.data}`);
          const range = document.createRange();
          range.selectNodeContents(shown);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        });
        await page.keyboard.press('Backspace');
        await page.keyboard.press('End');
        await page.keyboard.press('Enter');
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
        expect((await savedParagraphs(page)).map(({ text }) => text.trim())).toEqual(['Lead #merged tail', '']);
      });
    }

    // Control: a link to the same target right after it is another field, not a piece of this one, also with a note
    // citation between the two, so deleting all of this one's display text still takes its field whole, its address too.
    for (const citation of [false, true]) {
      test(`a link to the same target right after it${citation ? ', past a citation,' : ''} does not keep the address of a link whose text is deleted${suffix}`,
        async ({ page }) => {
          // The citation goes in at the start of the paragraph, then moves to just after the first link's end.
          await open(page, mergedLink + field(code(' HYPERLINK "#merged" '), run('Next')), tracked, 'apart',
            citation ? 0 : undefined, citation ? ['end', 2, 'after'] : undefined);
          expect(await page.evaluate(() => {
            const block: HTMLElement = (window as any).block();
            const [first, second] = Array.from(block.querySelectorAll('a[href]:not(.footnote-ref)'));
            const note = block.querySelector('a.footnote-ref');
            return { pieces: block.querySelectorAll('[data-link-piece]').length,
              between: !!note && !!(first.compareDocumentPosition(note) & Node.DOCUMENT_POSITION_FOLLOWING)
                && !!(note.compareDocumentPosition(second) & Node.DOCUMENT_POSITION_FOLLOWING) };
          })).toEqual({ pieces: 0, between: citation });
          await inDisplayText(page, 0, 'Visit'.length);
          await page.keyboard.press('Backspace');
          expect(await saved(page)).toEqual({ text: 'Lead Next tail', failures: [] });
          expect(await fieldCount(page)).toBe(tracked ? 3 : 1);
        });
    }

    // Chromium can put an equal copy in an element's place as it edits around it (issue #1887): the copy is the marker
    // then, and the address is counted once.
    test(`a code marker the browser replaced with a copy counts the address once${suffix}`, async ({ page }) => {
      await open(page, mergedLink, tracked);
      await inDisplayText(page, 2);
      await page.evaluate(() => {
        const marker: HTMLElement = (window as any).block().querySelector('[data-field="code"]');
        marker.replaceWith(marker.cloneNode(true));
      });
      await page.keyboard.type('X');
      expect(await saved(page)).toEqual({ text: 'Lead #mergedViXsit tail', failures: [] });
      expect(await savedLink(page)).toEqual({ href: '#merged', text: 'ViXsit' });
    });

    test(`a link that shows nothing, with text deleted beside it${suffix}`, async ({ page }) => {
      const empty = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('#merged')) + code('" '), '');
      await open(page, empty, tracked);
      await caret(page, 'after');
      await page.keyboard.press('Delete');
      await caret(page, 'before');
      await page.keyboard.press('Backspace');
      expect(await saved(page)).toEqual({ text: 'Lead#mergedtail', failures: [] });
      expect(await fieldCount(page)).toBe(2);
    });

    // A key beside the markers acts past them: twice, it takes a second character, past what the first deleted (shown
    // struck through when tracked, beside the link or at the start of its display text).
    for (const [key, place, text, linkText] of [
      ['Backspace', (page: Page) => inDisplayText(page, 0), 'Lea#mergedVisit tail', 'Visit'],
      ['Delete', (page: Page) => caret(page, 'before'), 'Lead #mergedsit tail', 'sit'],
    ] as const) {
      test(`${key} twice beside the link's code markers takes two characters${suffix}`, async ({ page }) => {
        await open(page, mergedLink, tracked);
        for (let i = 0; i < 2; i++) {
          await place(page);
          await page.keyboard.press(key);
        }
        expect(await saved(page)).toEqual({ text, failures: [] });
        expect(await savedLink(page)).toEqual({ href: '#merged', text: linkText });
      });
    }

    // At the start of a paragraph the link opens, Backspace joins the paragraph to the one before, as at any start.
    test(`Backspace at the display text's start of a link that opens its paragraph${suffix}`, async ({ page }) => {
      await openBlocks(page, [run('First'), `<w:p>${mergedLink}${run(' tail')}</w:p>`],
        tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {});
      await page.evaluate(() => {
        const second = ((window as any).blocks() as HTMLElement[])[1];
        second.focus();
        const walker = document.createTreeWalker(second.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
        let shown = walker.nextNode() as Text;
        while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
        window.getSelection()!.collapse(shown, shown.data.indexOf('Visit'));
      });
      await page.keyboard.press('Backspace');
      const { text, links } = joined(await savedParagraphs(page), tracked);
      // (Backspace joins two paragraphs with a space between them, as Word does, tracked or not.)
      expect(text).toBe('First #mergedVisit tail');
      expect(links).toEqual([{ href: '#merged', text: 'Visit' }]);
      expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
    });

    // Enter at the start of the display text splits the paragraph before the link, as at any link's start: the split
    // goes past the markers, never between the address and the display text, which would cut the field.
    test(`Enter at the display text's start splits the paragraph before the link${suffix}`, async ({ page }) => {
      await open(page, mergedLink, tracked);
      await inDisplayText(page, 0);
      await page.keyboard.press('Enter');
      expect((await savedParagraphs(page)).map(({ text, links }) => ({ text: text.trim(), links })))
        .toEqual([{ text: 'Lead', links: [] }, { text: '#mergedVisit tail', links: [{ href: '#merged', text: 'Visit' }] }]);
      expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
    });

    // Enter over the display text's first letters deletes them, then splits there too (issue #2004).
    test(`Enter over the display text's start deletes it and splits the paragraph before the link${suffix}`, async ({ page }) => {
      await open(page, mergedLink, tracked);
      await inDisplayText(page, 0);
      for (let i = 0; i < 2; i++) await page.keyboard.press('Shift+ArrowRight');
      await page.keyboard.press('Enter');
      expect((await savedParagraphs(page)).map(({ text, links }) => ({ text: text.trim(), links })))
        .toEqual([{ text: 'Lead', links: [] }, { text: '#mergedsit tail', links: [{ href: '#merged', text: 'sit' }] }]);
      expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
    });

    // A selection from the start of the display text, or from between two markers, to the next paragraph holds all the
    // link shows: the field goes whole, its address too, as when the same selection is in one paragraph.
    for (const [from, linkXml] of [['the display text\'s start', mergedLink], ['between the code markers', twoPartLink]] as const) {
      test(`a selection from ${from} into the next paragraph, deleted, takes the field whole${suffix}`, async ({ page }) => {
        await openBlocks(page, [run('Lead ') + linkXml, `<w:p>${run('Next')}</w:p>`],
          tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {});
        await page.evaluate((between) => {
          const [first, second] = (window as any).blocks() as HTMLElement[];
          first.focus();
          const link = first.querySelector('a[href]')!;
          const range = document.createRange();
          if (between) range.setStartAfter(link.querySelector('[data-field="code"]')!);
          else {
            const walker = document.createTreeWalker(link, NodeFilter.SHOW_TEXT);
            let shown = walker.nextNode() as Text;
            while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
            range.setStart(shown, shown.data.indexOf('Visit'));
          }
          range.setEnd(document.createTreeWalker(second, NodeFilter.SHOW_TEXT).nextNode()!, 2);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        }, linkXml === twoPartLink);
        await page.keyboard.press('Delete');
        const { text, links } = joined(await savedParagraphs(page), tracked);
        // (The text kept before the selection ends in a space, so a tracked join adds none.)
        expect(text).toBe('Lead xt');
        expect(links.filter((link) => link.text)).toEqual([]);
        // Untracked, no field is left: neither the link's nor the merged one in its code. (Tracked, they are marked deleted.)
        if (!tracked) expect(await fieldCount(page)).toBe(0);
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });
    }

    // A selection from the paragraph before into a link the page shows in pieces, split around a note citation, ends
    // within the first piece: the field keeps its other piece and the citation, so it keeps its address.
    test(`a selection from the paragraph before into a link split around a note citation, deleted, leaves its address${suffix}`,
      async ({ page }) => {
        await openBlocks(page, [run('First'), `<w:p>${run('Lead ') + mergedLink + run(' tail')}</w:p>`],
          tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {}, { in: 'Visit', at: 'Lead #mergedVi'.length });
        await page.evaluate(() => {
          const [first, second] = (window as any).blocks() as HTMLElement[];
          const pieces = second.querySelectorAll('a[data-link-piece]').length;
          if (pieces !== 2) throw new Error(`the link is in ${pieces} pieces`);
          first.focus();
          const walker = document.createTreeWalker(second.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
          let shown = walker.nextNode() as Text;
          while (!shown.data.includes('Vi')) shown = walker.nextNode() as Text;
          const range = document.createRange();
          range.setStart(document.createTreeWalker(first, NodeFilter.SHOW_TEXT).nextNode()!, 2);
          range.setEnd(shown, shown.data.indexOf('Vi') + 2);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        });
        await page.keyboard.press('Delete');
        const { text, links } = joined(await savedParagraphs(page), tracked);
        expect(text).toBe(joinOf('Fi', '#mergedsit tail', tracked));
        expect(links).toEqual([{ href: '#merged', text: 'sit' }]);
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });

    // A word deletion that takes the link's markers with the text before them, leaving display text, puts them back as
    // its input is read. Extending the selection into the paragraph before, as a Shift+click does, saves nothing, and a
    // deletion of that selection measures them in their place: it takes the display text selected, and the address stays.
    test(`a selection extended into the paragraph before after a word deletion took the markers, deleted, takes the text selected${suffix}`,
      async ({ page }) => {
        await openBlocks(page, [run('First'), `<w:p>${run('Lead') + mergedLink + run(' tail')}</w:p>`],
          tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {});
        await page.evaluate(() => {
          const second: HTMLElement = (window as any).blocks()[1];
          second.focus();
          const walker = document.createTreeWalker(second.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
          let shown = walker.nextNode() as Text;
          while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
          window.getSelection()!.collapse(shown, shown.data.indexOf('Visit') + 3);
        });
        await page.keyboard.press('Control+Backspace');
        // The deletion took the markers with the text before them; the selection then runs from just after the "i" of the
        // display text left back into the paragraph before, its focus still in this paragraph.
        expect(await page.evaluate(() => {
          const w = window as any;
          const [first, second] = w.blocks() as HTMLElement[];
          const walker = document.createTreeWalker(second, NodeFilter.SHOW_TEXT);
          let shown = walker.nextNode() as Text;
          while (!shown.data.startsWith('it')) shown = walker.nextNode() as Text;
          window.getSelection()!.setBaseAndExtent(shown, 1, document.createTreeWalker(first, NodeFilter.SHOW_TEXT).nextNode()!, 2);
          return { markers: second.querySelectorAll('[data-field="code"]').length, focused: document.activeElement === second };
        })).toEqual({ markers: 1, focused: true });
        await page.keyboard.press('Delete');
        const { text, links } = joined(await savedParagraphs(page), tracked);
        expect(text).toBe(joinOf('Fi', '#mergedt tail', tracked));
        expect(links).toEqual([{ href: '#merged', text: 't' }]);
        expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      });

    // Text typed between two markers shows in the link, so it goes into the display text, at its start. Before the only
    // marker, the caret is at the link's start, where the browser types outside the link: the text goes before it, where
    // the page shows it (the control).
    for (const [where, linkXml, address, text, linkText] of [
      ['between two code markers', twoPartLink, '#host-path', 'Lead #host-pathXVisit tail', 'XVisit'],
      ['before the only code marker', mergedLink, '#merged', 'Lead X#mergedVisit tail', 'Visit'],
    ] as const) {
      test(`text typed ${where} goes where the page shows it${suffix}`, async ({ page }) => {
        await open(page, linkXml, tracked);
        await page.evaluate((between) => {
          const block: HTMLElement = (window as any).block();
          block.focus();
          const marker = block.querySelector('a[href] [data-field="code"]')!;
          const range = document.createRange();
          if (between) range.setStartAfter(marker);
          else range.setStartBefore(marker);
          range.collapse(true);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        }, linkXml === twoPartLink);
        await page.keyboard.type('X');
        const onPage = await page.evaluate(() => {
          const link = (window as any).block().querySelector('a[href]') as HTMLElement;
          return (link.textContent ?? '').replace(/[\u200e\u200f]/g, '');
        });
        expect(onPage).toBe(linkText);
        expect(await saved(page)).toEqual({ text, failures: [] });
        expect(await savedLink(page)).toEqual({ href: address, text: linkText });
      });
    }

    // An IME composition at the start of the display text is composed once, as anywhere else in it.
    test(`an IME composition at the display text's start${suffix}`, async ({ page }) => {
      await open(page, mergedLink, tracked);
      await inDisplayText(page, 0);
      const cdp = await page.context().newCDPSession(page);
      await cdp.send('Input.imeSetComposition', { text: 'か', selectionStart: 1, selectionEnd: 1 });
      await cdp.send('Input.imeSetComposition', { text: 'かな', selectionStart: 2, selectionEnd: 2 });
      await cdp.send('Input.insertText', { text: '仮名' });
      expect(await saved(page)).toEqual({ text: 'Lead #merged仮名Visit tail', failures: [] });
      expect(await savedLink(page)).toEqual({ href: '#merged', text: '仮名Visit' });
    });

    // A composition over a selection from before the link into its display text takes the code marker with the text, and
    // the link still shows text: the marker comes back as the composition ends, so a command right after it measures the
    // text as the session holds it, the address counted.
    test(`Control+B right after an IME composition over a selection taking the code marker${suffix}`, async ({ page }) => {
      await open(page, mergedLink, tracked);
      await selectTexts(page, ['Lead', 2], ['Visit', 2]);
      const cdp = await page.context().newCDPSession(page);
      await cdp.send('Input.imeSetComposition', { text: 'k', selectionStart: 1, selectionEnd: 1 });
      await cdp.send('Input.insertText', { text: 'か' });
      await selectTexts(page, ['sit', 0], ['sit', 1]);
      await page.keyboard.press('Control+b');
      expect(await saved(page)).toEqual({ text: 'Leか#mergedsit tail', failures: [] });
      expect(await savedLink(page)).toEqual({ href: '#merged', text: 'sit' });
      expect((await savedLinkParagraph(page)).bold).toBe('s');
    });

    // Cancelled, it leaves the links as they were: the display text the selection took goes back into its link. A
    // selection from the start of a link's display text empties that link, and Chromium drops it: its text stays a link
    // of its own, not part of a link beside it.
    for (const [from, before] of [['a run', ''], ['the start of a link right after another', [['aa', 'AA'], ['other', 'Other']]
      .map(([anchor, text]) => `<w:hyperlink w:anchor="${anchor}">${run(text)}</w:hyperlink>`).join('')]] as const) {
      test(`an IME composition from ${from} over a selection taking the code marker, cancelled, leaves the link${suffix}`,
        async ({ page }) => {
          await open(page, before + mergedLink, tracked);
          await selectTexts(page, before ? ['Other', 0] : ['Lead', 2], ['Visit', 2]);
          const cdp = await page.context().newCDPSession(page);
          await cdp.send('Input.imeSetComposition', { text: 'k', selectionStart: 1, selectionEnd: 1 });
          await cdp.send('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 });
          const links = [...before ? [['#aa', 'AA'], ['#other', 'Other']] : [], ['#merged', 'Visit']];
          expect(await page.evaluate(() => Array.from((window as any).block().querySelectorAll('a[href]'),
            (a: Element) => [a.getAttribute('href'), a.textContent]))).toEqual(links);
          expect(await saved(page)).toEqual({ text: `Lead ${before ? 'AAOther' : ''}#mergedVisit tail`, failures: [] });
          expect(await page.evaluate(() => (window as any).edits.length)).toBe(0);
          expect(await savedLink(page, links.length - 1)).toEqual({ href: '#merged', text: 'Visit' });
        });
    }

    // A selection starting at the end of the element holding the text before the link takes an empty copy of it, and the
    // selection still comes back: typing then replaces it.
    test(`an IME composition from the end of the text before the link over the code marker, cancelled, keeps the selection${suffix}`,
      async ({ page }) => {
        await open(page, mergedLink, tracked);
        await page.evaluate(() => {
          const block: HTMLElement = (window as any).block();
          block.focus();
          const lead = document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode()!.parentNode!;
          const walker = document.createTreeWalker(block.querySelector('a[href]')!, NodeFilter.SHOW_TEXT);
          let shown = walker.nextNode() as Text;
          while (!shown.data.includes('Visit')) shown = walker.nextNode() as Text;
          const range = document.createRange();
          range.setStart(lead, lead.childNodes.length);
          range.setEnd(shown, shown.data.indexOf('Visit') + 2);
          window.getSelection()!.removeAllRanges();
          window.getSelection()!.addRange(range);
        });
        const cdp = await page.context().newCDPSession(page);
        await cdp.send('Input.imeSetComposition', { text: 'k', selectionStart: 1, selectionEnd: 1 });
        await cdp.send('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 });
        expect(await page.evaluate(() => window.getSelection()!.toString())).toBe('Vi');
        await page.keyboard.insertText('X');
        expect(await saved(page)).toEqual({ text: 'Lead X#mergedsit tail', failures: [] });
      });
  }

  // A tracked deletion between the code markers of a link that shows only a note citation can be a deleted part of its
  // address: they stand together all the same, text typed between them going after them, where the session puts it.
  test('text typed in a list item between the code markers of a link with a deleted address part, then deleted (tracked)',
    async ({ page }) => {
      const deleted = '<w:del w:id="93" w:author="O" w:date="2026-01-01T00:00:00Z">' + char('begin')
        + '<w:r><w:delInstrText xml:space="preserve"> MERGEFIELD Old </w:delInstrText></w:r>' + char('separate')
        + '<w:r><w:delText xml:space="preserve">/old</w:delText></w:r>' + char('end') + '</w:del>';
      const link = field(code(' HYPERLINK "') + field(code(' MERGEFIELD Host '), run('#host')) + deleted
        + field(code(' MERGEFIELD Path '), run('-path')) + code('" '), '');
      await open(page, link, true, 'apart', 0, ['end', 4, 'before']);
      await asListItem(page);
      // The deleted part shows as a tracked deletion between the two markers.
      expect(await page.evaluate(() => {
        const [first, second] = (window as any).block().querySelectorAll('[data-field="code"]');
        const between = document.createRange();
        between.setStartAfter(first);
        between.setEndBefore(second);
        return !!between.cloneContents().querySelector('del');
      })).toBe(true);
      expect(await typedAfterFirstMarkerThenDeleted(page)).toEqual([
        { text: '1. Lead #host-pathX tail', failures: [] }, { text: '1. Lead #host-path tail', failures: [] }]);
    });
});

// { IF { MERGEFIELD Title } = "" "" "" }, the merged Dr in its code: the field shows nothing, but counts "Dr".
const showsNothing = field(code(' IF ') + field(code(' MERGEFIELD Title '), run('Dr')) + code(' = "" "" "" '), '');

/** The block's text as the page shows it. */
async function blockText(page: Page) {
  return page.evaluate(() => ((window as any).block().textContent ?? '').replace(/[\u200e\u200f]/g, ''));
}

for (const tracked of [false, true]) {
  for (const select of ['Shift+ArrowRight', 'Shift+ArrowLeft'] as const) {
    test(`typing over an atom whose field shows nothing keeps the text (${select}${tracked ? ', tracked' : ''})`, async ({ page }) => {
      await open(page, showsNothing, tracked);
      await caret(page, select === 'Shift+ArrowRight' ? 'before' : 'after');
      await page.keyboard.press(select);
      await page.keyboard.type('R');
      expect(await saved(page)).toEqual({ text: 'Lead R tail', failures: [] });
      expect(await shownText(page)).toBe('Lead R tail');
      expect(await blockText(page)).toContain('R');
      // One undo step takes back the whole replacement, in the session and on the page.
      await page.evaluate(() => (window as any).block().focus());
      await page.keyboard.press('Control+Z');
      expect(await saved(page)).toEqual({ text: 'Lead Dr tail', failures: [] });
      expect(await blockText(page)).toBe('Lead  tail');
    });
  }
}

test('a paste holding a field marker inserts the clipboard\'s text, never its HTML', async ({ page }) => {
  await open(page, fields[0].xml);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    window.getSelection()!.selectAllChildren(block);
    window.getSelection()!.collapseToEnd();
    const data = new DataTransfer();
    data.setData('text/html', '<span data-field="x">a</span><img src="x:" onerror="window.__xss=\'fired\'">');
    data.setData('text/plain', 'a');
    block.dispatchEvent(new InputEvent('beforeinput', {
      inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true,
    }));
  });
  await page.waitForTimeout(200);
  expect(await page.evaluate(() => (window as any).__xss)).toBeUndefined();
  expect(await page.evaluate(() => document.querySelectorAll('[onerror]').length)).toBe(0);
  expect(await saved(page)).toEqual({ text: 'Lead 1First taila', failures: [] });
});

// Copy and cut of a selection spanning blocks write each field as the text it shows, as a copy within one block does:
// pasted, the hidden code text (the nested PAGE's 1, the merged address) never appears.
test('a selection across blocks copies and cuts each field as the text it shows', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate((paragraphs) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    for (const content of paragraphs.slice(1).reverse())
      if (!s.raw.insertXml(anchor, 'after', `${start}${content}</w:p>`).success) throw new Error('insert');
    if (!s.raw.replaceXml(anchor, `${start}${paragraphs[0]}</w:p>`).success) throw new Error('replace');
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D, { onEditFailed: (e: unknown) => w.failures.push(e) });
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('p[data-anchor][contenteditable="true"]'));
  }, [run('Lead ') + fields[0].xml + run(' tail'), run('Next ') + mergedLink + run(' end'), run('Paste:')]);
  // From just before the IF atom to just after the link built from a merged address.
  const select = () => page.evaluate(() => {
    const [first, second] = (window as any).blocks() as HTMLElement[];
    const text = (block: HTMLElement, wanted: string) => {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      for (let n = walker.nextNode(); n; n = walker.nextNode()) if ((n.textContent ?? '').includes(wanted)) return n as Text;
      throw new Error(wanted);
    };
    first.focus();
    const lead = text(first, 'Lead '), end = text(second, ' end');
    const range = document.createRange();
    range.setStart(lead, lead.data.indexOf('Lead ') + 5);
    range.setEnd(end, end.data.indexOf(' end'));
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  const hidden = /1First|#merged/;
  const shownOf = (html: string) => page.evaluate((html) =>
    new DOMParser().parseFromString(html, 'text/html').body.textContent ?? '', html);

  await select();
  await page.keyboard.press('Control+C');
  const copied = await page.evaluate(async () => {
    const [item] = await navigator.clipboard.read();
    return { text: await navigator.clipboard.readText(), html: await (await item.getType('text/html')).text() };
  });
  expect(copied.text).toContain('First');
  expect(copied.text).not.toMatch(hidden);
  expect(await shownOf(copied.html)).not.toMatch(hidden);

  await select();
  const cut = await page.evaluate(() => {
    const data = new DataTransfer();
    document.activeElement!.dispatchEvent(new ClipboardEvent('cut', { clipboardData: data, bubbles: true, cancelable: true }));
    return { text: data.getData('text/plain'), html: data.getData('text/html') };
  });
  expect(cut.text).toBe('First tail\nNext Visit');
  expect(await shownOf(cut.html)).not.toMatch(hidden);

  // Pasted into the last paragraph, the cut is only what the fields showed.
  await page.evaluate(async (cut) => {
    await navigator.clipboard.write([new ClipboardItem({
      'text/plain': new Blob([cut.text], { type: 'text/plain' }), 'text/html': new Blob([cut.html], { type: 'text/html' }),
    })]);
    const block = ((window as any).blocks() as HTMLElement[]).find((b) => (b.textContent ?? '').includes('Paste:'))!;
    block.focus();
    window.getSelection()!.selectAllChildren(block);
    window.getSelection()!.collapseToEnd();
  }, cut);
  await page.keyboard.press('Control+V');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  const texts = await page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      return Object.keys(s.project().anchorIndex).filter((a) => a.startsWith('p:'))
        .map((id) => s.getAnchorInfo(id).visibleText as string);
    } finally { s.close(); }
  });
  const pasted = texts.find((t) => t.startsWith('Paste:'))!;
  expect(pasted).toContain('First tail');
  expect(pasted).toContain('Next Visit');
  expect(pasted).not.toMatch(hidden);
  expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
});

// Issue #1886: a copy or cut puts no text the page hides on the clipboard, in the HTML's attributes either, and a copy
// across paragraphs is the text a cut of it gives: a line for each paragraph, an empty paragraph an empty line.
async function clipboardAfter(page: Page, key: 'Control+C' | 'Control+X') {
  await page.keyboard.press(key);
  return page.evaluate(async () => {
    const [item] = await navigator.clipboard.read();
    return { text: await navigator.clipboard.readText(), html: await (await item.getType('text/html')).text() };
  });
}

/** Select from the start of block `from` to the end of block `to`. */
const selectAcross = (page: Page, from: number, to: number) => page.evaluate(([from, to]) => {
  const blocks: HTMLElement[] = (window as any).blocks();
  blocks[from].focus();
  const range = document.createRange();
  range.setStart(blocks[from], 0);
  range.setEnd(blocks[to], blocks[to].childNodes.length);
  window.getSelection()!.removeAllRanges();
  window.getSelection()!.addRange(range);
}, [from, to]);

for (const key of ['Control+C', 'Control+X'] as const) {
  for (const [name, to] of [['in one paragraph', 0], ['across paragraphs', 1]] as const) {
    test(`${key} of fields ${name} writes no hidden text into the clipboard HTML`, async ({ page, context }) => {
      await context.grantPermissions(['clipboard-read', 'clipboard-write']);
      await openBlocks(page, [run('Lead ') + fields[0].xml + mergedLink, `<w:p>${run('Next')}</w:p>`]);
      await selectAcross(page, 0, to);
      const { text, html } = await clipboardAfter(page, key);
      expect(text).toBe(to === 0 ? 'Lead FirstVisit' : 'Lead FirstVisit\nNext');
      expect(html).not.toMatch(/data-committed-text|data-field-cached|1First/);
    });
  }
}

test('a copy across paragraphs is the text a cut of them gives, an empty paragraph an empty line', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await openBlocks(page, [run('First ') + fields[0].xml, '<w:p/>', `<w:p>${run('Third')}</w:p>`]);
  await selectAcross(page, 0, 2);
  const copied = await clipboardAfter(page, 'Control+C');
  await selectAcross(page, 0, 2);
  const cut = await clipboardAfter(page, 'Control+X');
  expect(copied.text).toBe('First First\n\nThird');
  expect(cut.text).toBe(copied.text);
});

// Issue #1886: a paragraph wholly in the code of a field begun in an earlier paragraph takes no typed text: typed there,
// text replaced the field's code. The paragraph stays editable, so the keys and selections beside it act as beside any.
const codeParagraphs = [run('Mesa ') + char('begin') + code(' IF 1 = 1 '), `<w:p>${code('"Shown" "Other" ')}</w:p>`,
  `<w:p>${char('separate')}${run('Shown')}${char('end')}${run(' canyon')}</w:p>`];

/** The saved document's paragraphs' XML, joined. */
async function savedDocumentXml(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      return Object.keys(s.project().anchorIndex).filter((a) => a.startsWith('p:')).map((id) => s.raw.getXml(id)).join('');
    } finally { s.close(); }
  });
}

const caretInBlock = (page: Page, index: number, end: boolean) => page.evaluate(([index, end]) => {
  const block: HTMLElement = (window as any).blocks()[index];
  block.focus();
  window.getSelection()!.selectAllChildren(block);
  if (end) window.getSelection()!.collapseToEnd(); else window.getSelection()!.collapseToStart();
}, [index, end] as const);

test('text typed in a paragraph wholly in a field\'s code is refused, and the code stays', async ({ page }) => {
  await openBlocks(page, codeParagraphs);
  await expect(page.locator('p[data-docx-field-code]')).toHaveAttribute('contenteditable', 'true');
  await caretInBlock(page, 1, true);
  await page.keyboard.type('Q');
  const { texts, failures } = await paragraphTexts(page);
  expect(texts).toEqual(['Mesa ', '', 'Shown canyon']);
  expect(failures).toEqual([expect.objectContaining({ code: 'unsupported_inline_boundary' })]);
  expect(await savedDocumentXml(page)).toContain('"Shown" "Other" ');
});

for (const [name, act] of [
  ['Tab', async (page: Page) => {
    await caretInBlock(page, 1, true);
    await page.keyboard.press('Tab');
  }],
  ['Enter', async (page: Page) => {
    await caretInBlock(page, 1, true);
    await page.keyboard.press('Enter');
  }],
  ['Typing over a selection from it into the next paragraph', async (page: Page) => {
    await page.evaluate(() => {
      const blocks: HTMLElement[] = (window as any).blocks();
      blocks[1].focus();
      const range = document.createRange();
      range.setStart(blocks[1], 0);
      range.setEnd(blocks[2].querySelector('span')!.firstChild!, 2);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.type('Z');
  }],
] as const) {
  test(`${name} in a paragraph wholly in a field's code is refused, and the code stays`, async ({ page }) => {
    await openBlocks(page, codeParagraphs);
    await act(page);
    const { texts, failures } = await paragraphTexts(page);
    expect(texts).toEqual(['Mesa ', '', 'Shown canyon']);
    expect(failures).toEqual([expect.objectContaining({ code: 'unsupported_inline_boundary' })]);
    const xml = await savedDocumentXml(page);
    expect(xml).toMatch(/<w:instrText[^>]*>"Shown" "Other" <\/w:instrText>/);
    expect(xml).not.toMatch(/<w:tab\b|>Z</);
  });
}

for (const [name, act] of [
  ['Backspace at the start of the paragraph after it', async (page: Page) => {
    await caretInBlock(page, 2, false);
    await page.keyboard.press('Backspace');
  }],
  ['Delete at the end of the paragraph before it', async (page: Page) => {
    await caretInBlock(page, 0, true);
    await page.keyboard.press('Delete');
  }],
] as const) {
  test(`${name} joins it as beside any paragraph, keeping the field's code`, async ({ page }) => {
    await openBlocks(page, codeParagraphs);
    await act(page);
    expect(await paragraphTexts(page)).toEqual({ texts: ['Mesa ', 'Shown canyon'], failures: [] });
    expect(await savedDocumentXml(page)).toContain('"Shown" "Other" ');
  });
}

test('typing over a selection across a paragraph wholly in a field\'s code replaces it as across any', async ({ page }) => {
  await openBlocks(page, codeParagraphs);
  await page.evaluate(() => {
    const blocks: HTMLElement[] = (window as any).blocks();
    blocks[0].focus();
    const range = document.createRange();
    range.setStart(blocks[0].querySelector('span')!.firstChild!, 2);
    range.setEnd(blocks[2].querySelector('span')!.firstChild!, 2);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.type('x');
  expect(await paragraphTexts(page)).toEqual({ texts: ['Mexown canyon'], failures: [] });
});

// Issue #1886: a copy across paragraphs keeps each list item's number, carries its formatting in each element's style
// also where the editor styles by class, and is the editor's also when the selection starts in the editor outside
// every paragraph (such a copy is fired at the document).
test('a copy across list items keeps each item\'s number, a line for each', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await openBlocks(page, [run('One'), `<w:p>${run('Two')}</w:p>`, `<w:p>${run('Three')}</w:p>`]);
  for (let i = 0; i < 3; i++) {
    await caretInBlock(page, i, false);
    await page.evaluate(() => (window as any).editor.toggleList('decimal'));
    await page.waitForTimeout(300);
  }
  await expect.poll(() => page.evaluate(() =>
    (window as any).blocks().every((block: HTMLElement) => block.querySelector(':scope > [data-list-marker]')))).toBe(true);
  await selectAcross(page, 0, 2);
  expect((await clipboardAfter(page, 'Control+C')).text).toBe('1.\tOne\n2.\tTwo\n3.\tThree');
});

// Issue #1886, review on main: a selection that ends where the next list item starts holds none of that item, so its
// number is not copied.
test('a copy that ends where a list item starts leaves that item\'s number out', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await openBlocks(page, [run('One'), `<w:p>${run('Two')}</w:p>`]);
  for (let i = 0; i < 2; i++) {
    await caretInBlock(page, i, false);
    await page.evaluate(() => (window as any).editor.toggleList('decimal'));
    await page.waitForTimeout(300);
  }
  await expect.poll(() => page.evaluate(() =>
    (window as any).blocks().every((block: HTMLElement) => block.querySelector(':scope > [data-list-marker]')))).toBe(true);
  await page.evaluate(() => {
    const blocks: HTMLElement[] = (window as any).blocks();
    blocks[0].focus();
    const range = document.createRange();
    range.setStart(blocks[0], 0);
    range.setEnd(blocks[1], 0);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  expect((await clipboardAfter(page, 'Control+C')).text).toBe('1.\tOne\n');
});

test('a copy across paragraphs styled by class carries their formatting', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await openBlocks(page, ['<w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>Bold</w:t></w:r>', `<w:p>${run('Next')}</w:p>`],
    { fabricateClasses: true });
  await selectAcross(page, 0, 1);
  const { text, html } = await clipboardAfter(page, 'Control+C');
  expect(text).toBe('Bold\nNext');
  expect(html).toMatch(/font-weight: (bold|700)/);
  expect(html).toMatch(/color: rgb\(255, 0, 0\)/);
});

test('a copy that starts outside every paragraph writes no hidden text, a line for each paragraph', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await openBlocks(page, [run('Lead ') + fields[0].xml + run(' tail'), `<w:p>${run('Next')}</w:p>`]);
  await page.evaluate(() => {
    const blocks: HTMLElement[] = (window as any).blocks();
    blocks[0].focus();
    const host = blocks[0].parentNode!;
    const range = document.createRange();
    range.setStart(host, Array.prototype.indexOf.call(host.childNodes, blocks[0]));
    range.setEnd(blocks[1], blocks[1].childNodes.length);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  const { text, html } = await clipboardAfter(page, 'Control+C');
  expect(text).toBe('Lead First tail\nNext');
  expect(html).not.toMatch(/data-committed-text|data-field-cached|1First/);
});

// Issue #1898: a copy whose selection starts in the host page is the browser's own, and its HTML carries the page's
// attributes. The editor keeps a paragraph's committed text and a field's counted text, which hold hidden code text, off
// the page, so neither the page nor that copy holds it.
for (const paginated of [false, true]) {
  test(`a copy that starts in the host page carries no hidden text${paginated ? ' (page view)' : ''}`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await openBlocks(page, [run('Lead ') + fields[0].xml + run(' tail'), `<w:p>${run('Next')}</w:p>`], { paginated });
    expect(await page.evaluate(() => document.body.innerHTML)).not.toMatch(/data-committed-text|data-field-cached|1First/);
    await page.evaluate(() => {
      const blocks: HTMLElement[] = (window as any).blocks();
      const host = document.body.insertBefore(document.createElement('p'), document.body.firstChild);
      host.textContent = 'Host text';
      blocks[0].focus();
      const range = document.createRange();
      range.setStart(host.firstChild!, 0);
      range.setEnd(blocks[1], blocks[1].childNodes.length);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    const { text, html } = await clipboardAfter(page, 'Control+C');
    // The harness's own heading and status lie between the host text and the editor.
    expect(text).toMatch(/^Host text\s[\s\S]*\bLead First tail\s+Next\s*$/);
    expect(html).not.toMatch(/data-committed-text|data-field-cached|1First/);
  });
}

/** A package holding the IF field, or `fieldXml`, in a paragraph and in the header, written from scratch because a
 *  header is another part. */
function fieldInHeaderDocx(fieldXml: string = fields[0].xml): Uint8Array {
  const fieldRuns = run('Lead ') + fieldXml + run(' tail');
  return storedZip([
    { name: '[Content_Types].xml', data: xml(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
      </Types>`) },
    { name: '_rels/.rels', data: xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="office" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`) },
    { name: 'word/_rels/document.xml.rels', data: xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="header" Type="${R_NS}/header" Target="header1.xml"/></Relationships>`) },
    { name: 'word/header1.xml', data: xml(`<w:hdr xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:p>${fieldRuns}</w:p></w:hdr>`) },
    { name: 'word/document.xml', data: xml(`<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>
      <w:p>${fieldRuns}</w:p>
      <w:sectPr><w:headerReference w:type="default" r:id="header"/><w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>
      </w:body></w:document>`) },
  ]);
}

// Issue #1898: the editor keeps a field's counted text off the page in every block it shows, not only the ones it wires
// for editing: a read-only editor's, and a header's as a page or a header band shows it.
for (const [name, options] of [
  ['a read-only editor', { editable: false, paginated: true }],
  ['page view', { paginated: true }],
  ['header bands', { headerFooter: true }],
] as const) {
  test(`no field's hidden text stays on the page in ${name}`, async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
    await page.evaluate(({ bytes, options }) => {
      const w = window as any;
      const container = document.createElement('div');
      document.body.appendChild(container);
      w.container = container;
      w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus, options);
    }, { bytes: Array.from(fieldInHeaderDocx()), options });
    const out = await page.evaluate(() => {
      const container: HTMLElement = (window as any).container;
      // The field's marker in the paragraph and in the header.
      return { html: container.innerHTML, markers: container.querySelectorAll('[data-field]').length };
    });
    expect(out.markers).toBeGreaterThanOrEqual(2);
    expect(out.html).not.toMatch(/data-committed-text|data-field-cached|1First/);
  });
}

// The keeper runs after the task in which a field lands, so what the editor shows when it opens is kept off the page at
// once: a host can read the page in that same task. (Header bands render later; they are the control.)
for (const [name, options] of [
  ['a read-only editor', { editable: false, paginated: true }],
  ['a read-only editor in one flow', { editable: false }],
  ['header bands', { headerFooter: true }],
] as const) {
  test(`no field's hidden text is on the page in the task ${name} opens in`, async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
    const html = await page.evaluate(({ bytes, options }) => {
      const w = window as any;
      const container = document.body.appendChild(document.createElement('div'));
      w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus, options);
      return container.innerHTML;
    }, { bytes: Array.from(fieldInHeaderDocx()), options });
    expect(html).toMatch(/data-field=/);
    expect(html).not.toMatch(/data-committed-text|data-field-cached|1First/);
  });
}

// A header band outside page view is committed only when it loses focus: the repaint after an undo does not reach it. A
// deletion there of all of a merged link's display text waits for the blur too (issue #1899), so Ctrl+Z leaves the band
// showing what the document holds.
test("Ctrl+Z after all of a merged link's display text is deleted in a header band leaves the band showing what the document holds",
  async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
    await page.evaluate((bytes) => {
      const w = window as any;
      const container = document.body.appendChild(document.createElement('div'));
      container.id = 'band-host';
      w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus, { headerFooter: true });
    }, Array.from(fieldInHeaderDocx(mergedLink)));
    const body = page.locator('#band-host .docx-body-flow [data-anchor][contenteditable="true"]').first();
    const header = page.locator('#band-host [data-hf-band="header"] [data-anchor][contenteditable="true"]').first();
    await body.click();
    await page.keyboard.press('End');
    await page.keyboard.type('Body');
    await header.click();
    await header.evaluate((block) => {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      let n = walker.nextNode() as Text;
      while (!n.data.includes('Visit')) n = walker.nextNode() as Text;
      const range = document.createRange();
      range.setStart(n, n.data.indexOf('Visit'));
      range.setEnd(n, n.data.indexOf('Visit') + 'Visit'.length);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.press('Backspace');
    await page.keyboard.press('Control+z');
    // The undo took back the body's typing, the last edit saved; the band's deletion is still only on the page.
    await expect.poll(() => body.evaluate((block) => block.textContent ?? '')).not.toContain('Body');
    expect(await header.evaluate((block) => block.textContent ?? '')).not.toContain('Visit');
    await body.click();
    const shown = () => header.evaluate((block) => (block.textContent ?? '').trim());
    const onScreen = await shown();
    await page.evaluate(() => (window as any).editor['remount']()); // every story shown again from the session
    expect(await shown()).toBe(onScreen);
  });

// A header's paragraph that cannot be given back the address the session kept, with no render of it alone, is shown again
// with its band: the caret, and the edit the host hears of, stay in the header, not the body's paragraph at its place.
// The render is withheld for the reading and the swap only; a paragraph the session can never render is left out of
// its band by any repaint.
test("a command after all of a merged link's display text is deleted in a header band the session cannot render alone keeps to the header",
  async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
    await page.evaluate((bytes) => {
      const w = window as any;
      const container = document.body.appendChild(document.createElement('div'));
      container.id = 'band-host';
      w.edits = [];
      w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
        { headerFooter: true, onEdit: (e: unknown) => w.edits.push(e) });
    }, Array.from(fieldInHeaderDocx(mergedLink)));
    const header = page.locator('#band-host [data-hf-band="header"] [data-anchor][contenteditable="true"]').first();
    await header.click();
    await header.evaluate((block) => {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      let n = walker.nextNode() as Text;
      while (!n.data.includes('Visit')) n = walker.nextNode() as Text;
      const range = document.createRange();
      range.setStart(n, n.data.indexOf('Visit'));
      range.setEnd(n, n.data.indexOf('Visit') + 'Visit'.length);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.press('Backspace');
    // Neither the reading of the paragraph nor its showing again alone gets a render; the band's repaint does.
    await page.evaluate(() => {
      const w = window as any, editor = w.editor, renderInto = editor.renderInto;
      w.unrendered = 0;
      editor.renderInto = (id: string) => {
        if (++w.unrendered === 2) editor.renderInto = renderInto;
        return null;
      };
      editor.format('bold');
    });
    expect(await page.evaluate(() => (window as any).unrendered)).toBe(2);
    const where = await page.evaluate(() => {
      const w = window as any, node = window.getSelection()!.anchorNode;
      const block = (node instanceof Element ? node : node?.parentElement)?.closest('[data-anchor]');
      return {
        inHeader: !!block?.closest('[data-hf-band="header"]'),
        edited: w.edits[w.edits.length - 1]?.anchorId,
        header: document.querySelector('#band-host [data-hf-band="header"] [data-anchor][contenteditable="true"]')!
          .getAttribute('data-hf-anchor'),
      };
    });
    expect(where.inHeader).toBe(true);
    expect(where.edited).toBe(where.header);
    expect(await header.evaluate((block) => block.textContent ?? '')).not.toContain('Visit');
  });

// A field that lands in the task the editor closes in is kept off the page too: the keeper runs no more after that.
test('a field that lands as the editor closes keeps no hidden text on the page', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const html = await page.evaluate(async (bytes) => {
    const w = window as any;
    const container = document.body.appendChild(document.createElement('div'));
    const editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus, {});
    await new Promise((resolve) => setTimeout(resolve, 0));
    const field = container.querySelector('[data-anchor]')!.appendChild(document.createElement('span'));
    field.dataset.field = 'atom';
    field.dataset.fieldCached = 'Hidden';
    field.textContent = 'Shown';
    editor.close();
    await new Promise((resolve) => setTimeout(resolve, 0));
    return container.innerHTML;
  }, Array.from(fieldInHeaderDocx()));
  expect(html).toMatch(/>Shown</);
  expect(html).not.toMatch(/data-field-cached|Hidden/);
});

// Closing with the caret in a header runs the host's story callback; whatever it throws, the editor still lets go of the
// fields' texts and its session.
test('an editor closed from a header whose story callback throws still closes its session', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const out = await page.evaluate((bytes) => {
    const w = window as any;
    const bridge = w.Docxodus.DocxSessionBridge;
    const closeSession = bridge.CloseSession;
    const closed: unknown[] = [];
    bridge.CloseSession = (handle: unknown) => { closed.push(handle); return closeSession.call(bridge, handle); };
    const stories: unknown[] = [];
    const container = document.body.appendChild(document.createElement('div'));
    const editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus, {
      paginated: true,
      headerFooter: true,
      onStoryChange: (which: unknown) => {
        stories.push(which);
        if (which === null) throw new Error('host');
      },
    });
    const area = container.querySelector('.page-header') as HTMLElement;
    const rect = area.getBoundingClientRect();
    area.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, clientX: rect.left + 30, clientY: rect.top + 8 }));
    let thrown = '';
    try { editor.close(); } catch (error) { thrown = (error as Error).message; }
    return { stories, thrown, closed: closed.length };
  }, Array.from(fieldInHeaderDocx()));
  expect(out.stories).toEqual(['header', null]);
  expect(out.thrown).toBe('host');
  expect(out.closed).toBe(1);
});

// The ribbon renders a document it opens in a stand-in surface and moves it into its own in the same task, so a field the
// editor does not wire (a read-only paragraph's, a header's on a page) is kept off the page in that move too.
for (const [name, options] of [
  ['a read-only ribbon', { editable: false }],
  ['a ribbon in page view', { paginated: true }],
] as const) {
  test(`no field's hidden text stays on the page in ${name}`, async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
    const out = await page.evaluate(({ bytes, options }) => {
      const w = window as any;
      const host = document.body.appendChild(document.createElement('div'));
      const ribbon = w.DocxodusEditor.mountRibbon(host, { exports: w.Docxodus, ...options });
      ribbon.open(new Uint8Array(bytes), 'fields.docx');
      return { html: ribbon.surface.innerHTML, markers: ribbon.surface.querySelectorAll('[data-field]').length };
    }, { bytes: Array.from(fieldInHeaderDocx()), options });
    expect(out.markers).toBeGreaterThanOrEqual(options.editable === false ? 1 : 2);
    expect(out.html).not.toMatch(/data-committed-text|data-field-cached|1First/);
  });
}

// An editor keeps its fields' texts until it closes, and only its own: equal texts in another editor have their own key, so
// letting go of one editor's leaves the other's, and the markers the browser copies from it, counting the hidden text.
test("a closed editor lets go of its fields' texts and leaves another editor's", async ({ page }) => {
  const { outputFiles } = await build({ entryPoints: ['src/field-text.ts'], bundle: true, format: 'esm', write: false });
  await page.route('**/field-text-module.js', (route) => route.fulfill({ contentType: 'text/javascript', body: outputFiles[0].text }));
  await page.goto('/test-harness.html');
  const out = await page.evaluate(async () => {
    const moduleUrl = '/field-text-module.js';
    const { FieldTexts, countedText } = await import(moduleUrl);
    const marker = () => Object.assign(document.createElement('span'), { textContent: 'Shown' });
    const [closing, open] = [new FieldTexts(), new FieldTexts()];
    const [closed, kept] = [marker(), marker()];
    closed.dataset.fieldCached = kept.dataset.fieldCached = 'Hidden';
    closing.keep(closed);
    open.keep(kept);
    const copy = kept.cloneNode(true) as HTMLElement;
    const keys = { distinct: closed.dataset.fieldText !== kept.dataset.fieldText, onPage: closed.outerHTML + kept.outerHTML };
    closing.release();
    return { keys, counted: [countedText(closed), countedText(kept), countedText(copy)] };
  });
  expect(out.keys.distinct).toBe(true);
  expect(out.keys.onPage).not.toContain('Hidden');
  expect(out.counted).toEqual(['Shown', 'Hidden', 'Hidden']);
});

// Typing over a selected atom keeps the text whichever runs hold the field's begin and end characters: the engine may
// put text typed at the field's start after the field, and the deletion follows it there.
for (const shape of ['lead', 'tail', 'apart'] as const) {
  for (const [name, xml, original] of [['IF', fields[0].xml, 'Lead 1First tail'], ['empty IF', showsNothing, 'Lead Dr tail']] as const) {
    for (const tracked of [false, true]) {
      test(`typing over a ${name} atom keeps the text (${shape} runs${tracked ? ', tracked' : ''})`, async ({ page }) => {
        await open(page, xml, tracked, shape);
        await caret(page, 'before');
        await page.keyboard.press('Shift+ArrowRight');
        await page.keyboard.type('R');
        expect(await saved(page)).toEqual({ text: 'Lead R tail', failures: [] });
        expect(await shownText(page)).toBe('Lead R tail');
        await page.evaluate(() => (window as any).block().focus());
        await page.keyboard.press('Control+Z');
        expect(await saved(page)).toEqual({ text: original, failures: [] });
      });
    }
  }
}

/** The target of the block's link as the saved session renders it. */
async function href(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
      return new DOMParser().parseFromString(s.renderBlock(id), 'text/html').querySelector('a[href]')?.getAttribute('href') ?? null;
    } finally { s.close(); }
  });
}

// Text typed beside an atom whose counted text begins (or ends) with the typed character stays beside it, not in the
// field's hidden code; Backspace and Delete beside an atom take the character beside it.
for (const { name, hidden, shown, link, xml } of fields) {
  const first = hidden[0], last = shown[shown.length - 1];
  test(`typing an atom's first character before it, and deleting it, leave ${name} as it was`, async ({ page }) => {
    await open(page, xml);
    await caret(page, 'before');
    await page.keyboard.type(first);
    expect(await saved(page)).toEqual({ text: `Lead ${first}${hidden}${shown} tail`, failures: [] });
    expect(await shownText(page)).toBe(`Lead ${first}${shown} tail`);
    expect(await href(page)).toBe(link);
    await caret(page, 'before', `Lead ${first}`);
    await page.keyboard.press('Backspace');
    expect(await saved(page)).toEqual({ text: `Lead ${hidden}${shown} tail`, failures: [] });
    expect(await href(page)).toBe(link);
  });

  test(`typing an atom's last character after it, and Backspace and Delete beside it (${name})`, async ({ page }) => {
    await open(page, xml);
    await caret(page, 'after');
    await page.keyboard.type(last);
    expect(await saved(page)).toEqual({ text: `Lead ${hidden}${shown}${last} tail`, failures: [] });
    expect(await shownText(page)).toBe(`Lead ${shown}${last} tail`);
    expect(await href(page)).toBe(link);
    await caret(page, 'before');
    await page.keyboard.press('Backspace');
    expect(await saved(page)).toEqual({ text: `Lead${hidden}${shown}${last} tail`, failures: [] });
    await caret(page, 'after');
    await page.keyboard.press('Delete');
    expect(await saved(page)).toEqual({ text: `Lead${hidden}${shown}${last}tail`, failures: [] });
    expect(await href(page)).toBe(link);
  });
}

// A paste whose HTML holds a field marker inserts only the clipboard's plain text, so with none it inserts nothing:
// clipboard HTML is never read.
test('a paste of field HTML with no plain text inserts nothing', async ({ page }) => {
  await open(page, fields[0].xml);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    window.getSelection()!.selectAllChildren(block);
    window.getSelection()!.collapseToEnd();
    const data = new DataTransfer();
    data.setData('text/html', '<span data-field="atom" data-field-cached="Hidden">Shown</span>');
    block.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true }));
  });
  expect(await saved(page)).toEqual({ text: 'Lead 1First tail', failures: [] });
});

// Typing over a selected atom the first or last character of its counted text, or deleting an atom whose first
// character is the text after it: the edit takes the whole field, never a character of its hidden code or its result,
// and the typed text shows outside the field (the diff of the two texts would put the edit partly inside the field).

/** The saved paragraph's live text outside every field, and whether it holds a tracked insertion. */
async function outsideFields(page: Page, kind = 'p:') {
  return page.evaluate((kind) => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith(kind))!;
      let depth = 0, text = '';
      for (const [, kind, t] of (s.raw.getXml(id) as string).matchAll(
        /<w:fldChar\b[^>]*w:fldCharType="(begin|end)"|<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)) {
        if (kind) depth += kind === 'begin' ? 1 : -1;
        else if (depth === 0) text += t;
      }
      return { text, inserted: (s.raw.getXml(id) as string).includes('<w:ins ') };
    } finally { s.close(); }
  }, kind);
}

const counted = [
  { name: 'IF', xml: fields[0].xml, text: '1First' },
  { name: 'empty IF', xml: showsNothing, text: 'Dr' },
  { name: 'linked IF', xml: linkedIf, text: '1Linked' },
] as const;
for (const { name, xml, text } of counted) {
  for (const tracked of [false, true]) {
    for (const typed of [text[0], text[text.length - 1]]) {
      test(`typing ${typed} over a selected ${name} atom shows it${tracked ? ' (tracked)' : ''}`, async ({ page }) => {
        await open(page, xml, tracked);
        await caret(page, 'before');
        await page.keyboard.press('Shift+ArrowRight');
        await page.keyboard.type(typed);
        expect(await saved(page)).toEqual({ text: `Lead ${typed} tail`, failures: [] });
        expect(await shownText(page)).toBe(`Lead ${typed} tail`);
        expect(await outsideFields(page)).toEqual({ text: `Lead ${typed} tail`, inserted: tracked });
        await page.evaluate(() => (window as any).block().focus());
        await page.keyboard.press('Control+Z');
        expect(await saved(page)).toEqual({ text: `Lead ${text} tail`, failures: [] });
      });
    }
    for (const key of ['Delete', 'Backspace'] as const) {
      test(`${key} takes a ${name} atom whole when the text after it begins with its first character${tracked ? ' (tracked)' : ''}`,
        async ({ page }) => {
          await open(page, xml + run(text[0]), tracked);
          await caret(page, 'before');
          if (key === 'Backspace') await page.keyboard.press('ArrowRight');
          await page.keyboard.press(key);
          expect(await saved(page)).toEqual({ text: `Lead ${text[0]} tail`, failures: [] });
          expect(await shownText(page)).toBe(`Lead ${text[0]} tail`);
          // Only the field goes: the text after it is neither deleted nor typed again.
          expect(await outsideFields(page)).toEqual({ text: `Lead ${text[0]} tail`, inserted: false });
        });
    }
  }
}

// Typing over a selected atom, after text that ends with the atom's first character, the rest of the atom's counted
// text: the atom is gone, so the edit is the field, not that character beside it.
for (const { name, xml, text } of counted) {
  for (const tracked of [false, true]) {
    test(`typing over a ${name} atom after its first character keeps that character${tracked ? ' (tracked)' : ''}`,
      async ({ page }) => {
        await open(page, run(text[0]) + xml, tracked);
        await caret(page, 'before', text[0]);
        await page.keyboard.press('Shift+ArrowRight');
        await page.keyboard.type(text.slice(1));
        expect(await saved(page)).toEqual({ text: `Lead ${text} tail`, failures: [] });
        expect(await shownText(page)).toBe(`Lead ${text} tail`);
        expect(await outsideFields(page)).toEqual({ text: `Lead ${text} tail`, inserted: tracked });
      });
  }
}

// Typing over a selected atom its own counted text leaves the block's text as it was, but the field goes: the typed
// text shows, hidden code text and all.
for (const tracked of [false, true]) {
  test(`typing over an IF atom its own counted text replaces the field${tracked ? ' (tracked)' : ''}`, async ({ page }) => {
    await open(page, fields[0].xml, tracked);
    await caret(page, 'before');
    await page.keyboard.press('Shift+ArrowRight');
    await page.keyboard.type('1First');
    expect(await saved(page)).toEqual({ text: 'Lead 1First tail', failures: [] });
    expect(await shownText(page)).toBe('Lead 1First tail');
    expect(await outsideFields(page)).toEqual({ text: 'Lead 1First tail', inserted: tracked });
  });
}

// Deleting an atom and text after it, where the atom before it ends as they begin: only the deleted atom and text go,
// and the atom before keeps its text.
const ending = (counted: string, shown: string) =>
  field(code(' IF ') + field(code(' PAGE '), run(counted[0])) + code(` = "${counted[0]}" "${shown}" "no" `), run(shown));
for (const tracked of [false, true]) {
  test(`deleting an atom and text after it leaves the atom before it whole${tracked ? ' (tracked)' : ''}`, async ({ page }) => {
    await open(page, ending('xbbbbbb', 'bbbbbb') + ending('bbbb', 'bbb') + run('bbb'), tracked);
    await page.evaluate(() => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      const atoms = block.querySelectorAll('[data-field="atom"]');
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      let literal = walker.nextNode();
      while (literal && (literal.parentElement!.closest('[data-field]') || !literal.textContent!.startsWith('bbb'))) literal = walker.nextNode();
      const range = document.createRange();
      range.setStartAfter(atoms[0]);
      range.setEnd(literal!, 2);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.press('Delete');
    expect(await saved(page)).toEqual({ text: 'Lead xbbbbbbb tail', failures: [] });
    expect(await shownText(page)).toBe('Lead bbbbbbb tail');
    expect((await outsideFields(page)).text).toBe('Lead b tail');
  });
}

// A selection from an atom into the text after it, typed over with text beginning as the field's counted text does:
// the edit still takes the whole field and the selected text, and the typed text shows outside the field.
for (const { name, xml, text } of [counted[0], counted[2]]) {
  for (const tracked of [false, true]) {
    test(`typing over a selection from a ${name} atom into the text after it${tracked ? ' (tracked)' : ''}`, async ({ page }) => {
      await open(page, xml, tracked);
      await caret(page, 'before');
      for (let i = 0; i < 3; i++) await page.keyboard.press('Shift+ArrowRight');
      await page.keyboard.type(`${text[0]}Q`);
      expect(await saved(page)).toEqual({ text: `Lead ${text[0]}Qail`, failures: [] });
      expect(await shownText(page)).toBe(`Lead ${text[0]}Qail`);
      expect((await outsideFields(page)).text).toBe(`Lead ${text[0]}Qail`);
    });
  }
}

// A cut across paragraphs leaves out the break that only holds the caret after a paragraph's last tab.
test('a cut across paragraphs leaves out the caret\'s placeholder break', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate((paragraphs) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    if (!s.raw.insertXml(anchor, 'after', `${start}${paragraphs[1]}</w:p>`).success) throw new Error('insert');
    if (!s.raw.replaceXml(anchor, `${start}${paragraphs[0]}</w:p>`).success) throw new Error('replace');
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.editor = D.DocxEditor.open(container, bytes, D, {});
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('p[data-anchor][contenteditable="true"]'));
  }, ['<w:r><w:t xml:space="preserve">Lead</w:t><w:tab/></w:r><w:r><w:br/></w:r><w:r><w:t>Line</w:t><w:tab/></w:r>', run('Next end')]);
  // The caret steps over the last tab, where the editor gives it a placeholder break to stand before.
  await page.evaluate(() => {
    const [first] = (window as any).blocks() as HTMLElement[];
    first.focus();
    const walker = document.createTreeWalker(first, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode())
      if (n.textContent === 'Line') return window.getSelection()!.collapse(n, 4);
  });
  await page.keyboard.press('ArrowRight');
  const placeholder = await page.evaluate(() => {
    const [first] = (window as any).blocks() as HTMLElement[];
    return first.lastChild?.nodeName === 'BR' && !(first.lastChild as HTMLElement).hasAttribute('data-docx-break');
  });
  expect(placeholder).toBe(true);
  const cut = await page.evaluate(() => {
    const [first, second] = (window as any).blocks() as HTMLElement[];
    const range = document.createRange();
    range.setStart(first, 0);
    const end = document.createTreeWalker(second, NodeFilter.SHOW_TEXT).nextNode() as Text;
    range.setEnd(end, end.data.indexOf(' end'));
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    const data = new DataTransfer();
    first.dispatchEvent(new ClipboardEvent('cut', { clipboardData: data, bubbles: true, cancelable: true }));
    const html = new DOMParser().parseFromString(data.getData('text/html'), 'text/html').body;
    return { text: data.getData('text/plain'), breaks: html.querySelectorAll('br').length };
  });
  expect(cut).toEqual({ text: 'Lead\t\nLine\t\nNext', breaks: 1 });
});

// A field's cached text can hold the converter's direction marks (a page-number field in a right-to-left paragraph of
// the page view); the editor measures it without them, as it does the rest of the text, so typing after the field at
// the paragraph's end is not taken for an edit inside it.
test('typing after a page-number field that ends a right-to-left paragraph', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const rtl = (inner: string) => `<w:r><w:rPr><w:rtl/></w:rPr>${inner}</w:r>`;
  await page.evaluate((content) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    if (!s.raw.replaceXml(anchor, `${start}${content}</w:p>`).success) throw new Error('replace');
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D, { paginated: true, onEditFailed: (e: unknown) => w.failures.push(e) });
    w.block = () => container.querySelector('p[data-anchor][contenteditable="true"]');
  }, '<w:pPr><w:bidi/></w:pPr>' + rtl('<w:t xml:space="preserve">שלום </w:t>') + rtl('<w:fldChar w:fldCharType="begin"/>')
    + rtl('<w:instrText xml:space="preserve"> PAGE </w:instrText>') + rtl('<w:fldChar w:fldCharType="separate"/>')
    + rtl('<w:t>1</w:t>') + rtl('<w:fldChar w:fldCharType="end"/>'));
  expect(await page.evaluate(() => /[‎‏]/.test((window as any).editor.hiddenTextOf((window as any).block().querySelector('[data-field]')))))
    .toBe(true);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    window.getSelection()!.collapse(block, block.childNodes.length);
  });
  await page.keyboard.type('x');
  expect(await saved(page)).toEqual({ text: 'שלום 1x', failures: [] });
});

// A field inside a rendered tracked deletion is chrome: the committed text leaves it out, so its counted text must
// not be recorded as a field span either, or typing in the live text beside it reads as an edit inside the field.
test('typing beside a field inside a rendered tracked deletion', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const del = (inner: string) => `<w:r>${inner}</w:r>`;
  await page.evaluate((content) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    if (!s.raw.replaceXml(anchor, `${start}${content}</w:p>`).success) throw new Error('replace');
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D, {
      paginated: true, trackedChanges: 1 /* TrackedChangeMode.RenderInline */, revisionAuthor: 'Reviewer',
      onEditFailed: (e: unknown) => w.failures.push(e),
    });
    w.block = () => container.querySelector('p[data-anchor][contenteditable="true"]');
  }, '<w:del w:id="9" w:author="Author" w:date="2026-01-01T00:00:00Z">'
    + del('<w:fldChar w:fldCharType="begin"/>') + del('<w:delInstrText xml:space="preserve"> PAGE </w:delInstrText>')
    + del('<w:fldChar w:fldCharType="separate"/>') + del('<w:delText>123456789</w:delText>')
    + del('<w:fldChar w:fldCharType="end"/>') + '</w:del>' + run('Hi'));
  // The shape under test: a field marker the editor renders inside a tracked deletion.
  expect(await page.evaluate(() => !!(window as any).block().querySelector('del[class*="-del"] [data-field]'))).toBe(true);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (n.textContent === 'Hi' && !n.parentElement!.closest('del')) return window.getSelection()!.collapse(n, 1);
    }
    throw new Error('no live Hi');
  });
  await page.keyboard.type('X');
  expect(await saved(page)).toEqual({ text: 'HXi', failures: [] });
});

// Issue #1887. Chromium re-creates the element of an atom beside the caret during some key presses that change nothing
// (after a link holding only an atom, as a link built from a merged address was before issue #1899, the atom that follows
// it). The editor must not read a field that survives the edit as one the edit removed, or it rewrites that field as
// plain text, hidden code text and all.

/** { IF { PAGE } > 1 "a" "b" }: counts 1b, shows b. */
const ifB = field(code(' IF ') + field(code(' PAGE '), run('1')) + code(' &gt; 1 "a" "b" '), run('b'));

/** How many field begin characters (a nested field's too) the saved paragraph's XML holds. The engine leaves an emptied
 *  field's characters when its text is deleted, so this cannot tell a removed field from a kept one; it only shows that
 *  fields nobody removed are all still there. */
async function fieldCount(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
      return ((s.raw.getXml(id) as string).match(/w:fldCharType="begin"/g) ?? []).length;
    } finally { s.close(); }
  });
}

// Beside a link around an atom directly followed by another atom, Delete just before an atom and Backspace just after
// the link take only the adjacent one (issue #1886).
for (const [keys, text, taken, kept, shown] of [
  [['ArrowRight', 'Delete'], 'ArrowRight, Delete', 'the next atom', 'Lead 1Linked tail', 'Lead Linked tail'],
  [['ArrowRight', 'ArrowRight', 'Backspace'], 'ArrowRight twice, Backspace', 'the link', 'Lead 1b tail', 'Lead b tail'],
] as const) {
  test(`${text} beside a link around an atom takes only ${taken}`, async ({ page }) => {
    await open(page, linkedIf + ifB);
    await caret(page, 'before');
    for (const key of keys) await page.keyboard.press(key);
    expect(await saved(page)).toEqual({ text: kept, failures: [] });
    expect(await shownText(page)).toBe(shown);
    expect((await outsideFields(page)).text).toBe('Lead  tail');
    expect(await fieldCount(page)).toBe(2);
  });
}

// The typed character may be lost, as the caret ends inside the next atom, which takes no text: only the atom is the
// subject here.
test('ArrowRight, Shift+ArrowRight and a typed character beside a link around an atom leave the next atom as it was',
  async ({ page }) => {
    await open(page, linkedIf + ifB);
    await caret(page, 'before');
    await page.keyboard.press('ArrowRight');
    await page.keyboard.press('Shift+ArrowRight');
    await page.keyboard.type('x');
    const { text, failures } = await saved(page);
    expect(failures).toEqual([]);
    expect(text).toMatch(/^Lead 1Linkedx?1b tail$/);
    expect(await shownText(page)).toMatch(/^Lead Linkedx?b tail$/);
    expect((await outsideFields(page)).text).toMatch(/^Lead x? tail$/);
    expect(await fieldCount(page)).toBe(4);
  });

test('typing beside a link around an atom, an atom that shows nothing and another such link keeps all three fields',
  async ({ page }) => {
    await open(page, linkedIf + showsNothing + linkedIf);
    await caret(page, 'before');
    await page.keyboard.press('ArrowRight');
    await page.keyboard.press('Shift+ArrowRight');
    await page.keyboard.type('x');
    expect(await saved(page)).toEqual({ text: 'Lead 1LinkedxDr1Linked tail', failures: [] });
    expect(await shownText(page)).toBe('Lead LinkedxLinked tail');
    expect((await outsideFields(page)).text).toBe('Lead x tail');
    expect(await fieldCount(page)).toBe(6);
  });

// The same, with the element replacements made by the test, as Chromium makes them: an atom's element swapped for a
// copy of itself, and an atom the user removed.
type Edit = { replace?: readonly number[]; remove?: readonly number[] };
async function editAtoms(page: Page, { replace = [], remove = [] }: Edit) {
  await page.evaluate(({ replace, remove }) => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const atoms = Array.from(block.querySelectorAll<HTMLElement>('[data-field="atom"]'));
    for (const i of replace) atoms[i].replaceWith(atoms[i].cloneNode(true));
    for (const i of remove) atoms[i].remove();
  }, { replace, remove });
}

const ifC = field(code(' IF ') + field(code(' PAGE '), run('2')) + code(' &gt; 1 "c" "d" '), run('d'));
for (const [name, content, edit, expected, shown] of [
  ['every atom re-created', linkedIf + ifB + ifC, { replace: [0, 1, 2] }, 'Lead 1Linked1b2d tail', 'Lead Linkedbd tail'],
  ['one atom removed and the next re-created', linkedIf + ifB + ifC, { remove: [0], replace: [1] }, 'Lead 1b2d tail', 'Lead bd tail'],
  ['one atom re-created and the next removed', linkedIf + ifB + ifC, { replace: [0], remove: [1] }, 'Lead 1Linked2d tail', 'Lead Linkedd tail'],
  ['the middle atom removed, its neighbours re-created', linkedIf + ifB + ifC, { replace: [0, 2], remove: [1] }, 'Lead 1Linked2d tail', 'Lead Linkedd tail'],
] as const) {
  test(`atoms matched by what they are: ${name}`, async ({ page }) => {
    await open(page, content);
    await editAtoms(page, edit);
    expect(await saved(page)).toEqual({ text: expected, failures: [] });
    expect(await shownText(page)).toBe(shown);
    expect((await outsideFields(page)).text).toBe('Lead  tail');
  });
}

// Two atoms alike with text between them, one removed and the other re-created: the one that is gone is the one the edit
// removed, not the first in the block, or the survivor's text would be rewritten.
for (const [name, edit, expected, shown, outside] of [
  ['the first removed, the second re-created', { remove: [0], replace: [1] }, 'Lead x1b tail', 'Lead xb tail', 'Lead x tail'],
  ['the second removed, the first re-created', { remove: [1], replace: [0] }, 'Lead 1bx tail', 'Lead bx tail', 'Lead x tail'],
] as const) {
  test(`two atoms alike with text between them, ${name}`, async ({ page }) => {
    await open(page, ifB + run('x') + ifB);
    await editAtoms(page, edit);
    expect(await saved(page)).toEqual({ text: expected, failures: [] });
    expect(await shownText(page)).toBe(shown);
    expect((await outsideFields(page)).text).toBe(outside);
  });
}

// Text typed before an atom that counts as it begins, and the atom re-created: the text stays outside the field.
test('typing before an atom whose counted text begins with the typed character, the atom re-created', async ({ page }) => {
  await open(page, ifB);
  await caret(page, 'before');
  await page.keyboard.type('1');
  await editAtoms(page, { replace: [0] });
  expect(await saved(page)).toEqual({ text: 'Lead 11b tail', failures: [] });
  expect(await shownText(page)).toBe('Lead 1b tail');
  expect((await outsideFields(page)).text).toBe('Lead 1 tail');
});

// Two atoms alike, one removed: whichever the engine takes out, the other stays a field with its text untouched.
for (const [name, edit] of [
  ['the first removed', { remove: [0] }],
  ['the second removed', { remove: [1] }],
  ['the first removed, the second re-created', { remove: [0], replace: [1] }],
  ['the second removed, the first re-created', { remove: [1], replace: [0] }],
] as const) {
  test(`two atoms alike, ${name}`, async ({ page }) => {
    await open(page, ifB + ifB);
    await editAtoms(page, edit);
    expect(await saved(page)).toEqual({ text: 'Lead 1b tail', failures: [] });
    expect(await shownText(page)).toBe('Lead b tail');
    expect((await outsideFields(page)).text).toBe('Lead  tail');
  });
}

// Issue #1887, second part: a paragraph that shows nothing but fields renders one placeholder space the session does not
// hold, and a field inside a rendered tracked deletion is not part of what the paragraph holds. Typing there was refused
// as an edit past the end of the paragraph's text.
async function openParagraph(page: Page, content: string, options: Record<string, unknown>) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ content, options }) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    if (!s.raw.replaceXml(anchor, `${start}${content}</w:p>`).success) throw new Error('replace');
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D, { onEditFailed: (e: unknown) => w.failures.push(e), ...options });
    w.block = () => container.querySelector('p[data-anchor][contenteditable="true"]');
  }, { content, options });
}

/** Click-equivalent: the caret at the end of the paragraph, then type. */
async function typeAtEnd(page: Page, typed: string) {
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    window.getSelection()!.selectAllChildren(block);
    window.getSelection()!.collapseToEnd();
  });
  await page.keyboard.type(typed);
}

/** The saved paragraph's XML. */
async function savedXml(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      return s.raw.getXml(Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!) as string;
    } finally { s.close(); }
  });
}

test('typing in a paragraph whose only content is a tracked-deleted page field (page view)', async ({ page }) => {
  const del = (inner: string) => `<w:r>${inner}</w:r>`;
  await openParagraph(page, '<w:del w:id="9" w:author="Author" w:date="2026-01-01T00:00:00Z">'
    + del('<w:fldChar w:fldCharType="begin"/>') + del('<w:delInstrText xml:space="preserve"> PAGE </w:delInstrText>')
    + del('<w:fldChar w:fldCharType="separate"/>') + del('<w:delText>123456789</w:delText>')
    + del('<w:fldChar w:fldCharType="end"/>') + '</w:del>',
  { paginated: true, trackedChanges: 1 /* TrackedChangeMode.RenderInline */, revisionAuthor: 'Reviewer' });
  // The shape under test: a field the editor renders inside a tracked deletion, and nothing else in the paragraph.
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('[data-field]').length)).toBe(1);
  expect(await page.evaluate(() => !!(window as any).block().querySelector('del[class*="-del"] [data-field]'))).toBe(true);
  await typeAtEnd(page, 'x');
  expect(await saved(page)).toEqual({ text: 'x', failures: [] });
  // The deleted field is still there, deleted, and the typed text is not part of it.
  expect(await savedXml(page)).toMatch(/<w:delInstrText[^>]*> PAGE <\/w:delInstrText>/);
  expect((await outsideFields(page)).text).toBe('x');
});

for (const [name, content, options, text, shown] of [
  ['an atom whose result is empty', showsNothing, {}, 'Drx', 'x'],
  ['an atom whose result is empty (page view)', showsNothing, { paginated: true }, 'Drx', 'x'],
  ['a page field with an empty result (page view)', field(code(' PAGE '), ''), { paginated: true }, 'x', 'x'],
] as const) {
  test(`typing at the end of a paragraph that shows only ${name}`, async ({ page }) => {
    await openParagraph(page, content, options);
    expect(await page.evaluate(() => (window as any).block().querySelectorAll('[data-field]').length)).toBe(1);
    await typeAtEnd(page, 'x');
    expect(await saved(page)).toEqual({ text, failures: [] });
    expect(await shownText(page)).toBe(shown);
    expect(await fieldCount(page)).toBeGreaterThan(0);
  });
}

test('typing at the start of a paragraph that shows only an atom whose result is empty', async ({ page }) => {
  await openParagraph(page, showsNothing, {});
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    window.getSelection()!.selectAllChildren(block);
    window.getSelection()!.collapseToStart();
  });
  await page.keyboard.type('x');
  expect(await saved(page)).toEqual({ text: 'xDr', failures: [] });
  expect(await shownText(page)).toBe('x');
  expect((await outsideFields(page)).text).toBe('x');
});

test('typing at the end of a paragraph that shows an atom\'s empty result and a letter', async ({ page }) => {
  await openParagraph(page, showsNothing + run('a'), {});
  await typeAtEnd(page, 'x');
  expect(await saved(page)).toEqual({ text: 'Drax', failures: [] });
  expect(await shownText(page)).toBe('ax');
});

for (const tracked of [false, true]) {
  test(`Backspace at the end of a paragraph that shows only an atom whose result is empty takes the field${tracked ? ' (tracked)' : ''}`,
    async ({ page }) => {
      await openParagraph(page, showsNothing, tracked ? { trackedChanges: 1 /* TrackedChangeMode.RenderInline */, revisionAuthor: 'Reviewer' } : {});
      await page.evaluate(() => {
        const block: HTMLElement = (window as any).block();
        block.focus();
        window.getSelection()!.selectAllChildren(block);
        window.getSelection()!.collapseToEnd();
      });
      await page.keyboard.press('Backspace');
      // Nothing stands between the caret and the field (the placeholder is the caret's placeholder break, issue #1886),
      // so Backspace takes it, as beside any field that shows nothing: removed, or under tracking marked deleted.
      expect(await saved(page)).toEqual({ text: '', failures: [] });
      if (tracked) expect(await savedXml(page)).toMatch(/<w:del\b[^>]*>(?:(?!<\/w:del>)[\s\S])*<w:fldChar\b/);
      else expect(await savedXml(page)).not.toMatch(/<w:fldChar\b/);
    });
}

// A space the document holds after an atom that shows nothing is text, not the placeholder: typing after it goes after it.
test('typing after a real space that follows an atom whose result is empty', async ({ page }) => {
  await openParagraph(page, showsNothing + run(' '), {});
  await typeAtEnd(page, 'x');
  expect(await saved(page)).toEqual({ text: 'Dr x', failures: [] });
});

async function pasteText(page: Page, text: string) {
  await page.evaluate((text) => navigator.clipboard.writeText(text), text);
  await page.keyboard.press('Control+V');
}

// Text typed after a field at the paragraph's end is outside the runs, where Chromium writes U+00A0 for a typed space so
// it shows; it is a space (issue #1898). A U+00A0 the user enters there, and one the document holds, stay what they are.
for (const [name, lead, typed, text] of [
  ['a typed space followed by text', 'Lead ', (page: Page) => page.keyboard.type(' x'), 'Lead 1First x'],
  ['typed spaces around text', 'Lead ', (page: Page) => page.keyboard.type('  x  y '), 'Lead 1First  x  y '],
  ['an entered U+00A0', 'Lead ', (page: Page) => page.keyboard.insertText('\u00a0x'), 'Lead 1First\u00a0x'],
  ['a pasted U+00A0', 'Lead ', (page: Page) => pasteText(page, '\u00a0x'), 'Lead 1First\u00a0x'],
  // Chromium builds before the `insertFromPaste` dataTransfer change give an `input` event no paste data; `beforeinput`
  // has it.
  ['a pasted U+00A0 whose input event carries no paste data', 'Lead ', async (page: Page) => {
    await page.evaluate(() => {
      const own = Object.getOwnPropertyDescriptor(InputEvent.prototype, 'dataTransfer')!;
      Object.defineProperty(InputEvent.prototype, 'dataTransfer', {
        configurable: true, get() { return this.type === 'input' ? null : own.get!.call(this); },
      });
    });
    await pasteText(page, '\u00a0x');
  }, 'Lead 1First\u00a0x'],
  ['a typed space after the document\'s U+00A0', 'Sec\u00a05 ', (page: Page) => page.keyboard.type(' x'), 'Sec\u00a05 1First x'],
  // The U+00A0 the user entered stays; the ones Chromium writes for the spaces typed after it are spaces.
  ['typed spaces after an entered U+00A0', 'Lead ', async (page: Page) => {
    await page.keyboard.insertText('\u00a0x');
    await page.keyboard.type('  y  z ');
  }, 'Lead 1First\u00a0x  y  z '],
  ['typed spaces after a pasted U+00A0', 'Lead ', async (page: Page) => {
    await pasteText(page, '\u00a0x');
    await page.keyboard.type('  y  z ');
  }, 'Lead 1First\u00a0x  y  z '],
  // Typing before it moves it along, and it stays. (Typed right beside it, Chromium rewrites it as a space.)
  ['spaces typed before an entered U+00A0', 'Lead ', async (page: Page) => {
    await page.keyboard.type('w');
    await page.keyboard.insertText('x\u00a0y');
    for (let i = 0; i < 3; i++) await page.keyboard.press('ArrowLeft');
    await page.keyboard.type('  v');
  }, 'Lead 1Firstw  vx\u00a0y'],
  // Each edit is read against the text before it, so edits on both its sides before the paragraph is saved move it along,
  // the caret put on each side as a click puts it.
  ['letters typed on both sides of an entered U+00A0', 'Lead ', async (page: Page) => {
    await page.keyboard.type('w');
    await page.keyboard.insertText('x\u00a0y');
    const place = (beforeX: boolean) => page.evaluate((beforeX) => {
      const block: HTMLElement = (window as any).block();
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      let entered: Text | null = null;
      while (walker.nextNode()) if ((walker.currentNode as Text).data.includes('\u00a0')) entered = walker.currentNode as Text;
      window.getSelection()!.collapse(entered!, beforeX ? entered!.data.indexOf('x') : entered!.length);
    }, beforeX);
    await place(true);
    await page.keyboard.type('a');
    await place(false);
    await page.keyboard.type('b');
  }, 'Lead 1Firstwax\u00a0yb'],
] as const) {
  test(`${name} after a field at the end of a paragraph is saved as typed`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await openParagraph(page, run(lead) + fields[0].xml, {});
    await typeAtEnd(page, '');
    await typed(page);
    expect(await saved(page)).toEqual({ text, failures: [] });
  });
}

// A link in an atom's result is a non-editable island the browser would follow on a click; the editor stops that from
// the block, so an atom Chromium replaces with a copy of itself (or one made by the test) is guarded too.
const innerLink = field(code(' IF ') + field(code(' PAGE '), run('1')) + code(' &gt; 1 "Later" "Inner" '),
  field(code(' HYPERLINK "#inner" '), run('Inner')));

test('clicking a link in an atom\'s result, in an atom replaced by a copy, does not follow it', async ({ page }) => {
  await open(page, linkedIf + innerLink);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    (window as any).atoms = Array.from(block.querySelectorAll('[data-field="atom"]'));
  });
  await editAtoms(page, { replace: [1] });
  // The shape under test: the atom with the link is now another element.
  expect(await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    const [, inner] = Array.from(block.querySelectorAll('[data-field="atom"]'));
    return inner.isConnected && !(window as any).atoms.includes(inner);
  })).toBe(true);
  const before = await page.evaluate(() => location.href);
  await page.locator('p[data-anchor][contenteditable="true"] [data-field="atom"] a[href="#inner"]').click();
  await page.waitForTimeout(200);
  expect(await page.evaluate(() => location.href)).toBe(before);
  expect(await page.evaluate(() => location.hash)).toBe('');
});

test('a click or a middle click on a link in an atom\'s result, in an atom replaced by a copy, is cancelled', async ({ page }) => {
  await open(page, innerLink);
  await editAtoms(page, { replace: [0] });
  const cancelled = await page.evaluate(() => {
    const link = (window as any).block().querySelector('[data-field="atom"] a[href="#inner"]') as HTMLElement;
    const fire = (type: string, button: number) =>
      !link.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, button }));
    return { click: fire('click', 0), auxclick: fire('auxclick', 1) };
  });
  expect(cancelled).toEqual({ click: true, auxclick: true });
});

test('a click on a link outside any field is left alone by the field link guard', async ({ page }) => {
  await open(page, field(code(' HYPERLINK "#plain" '), run('Plain')));
  const cancelled = await page.evaluate(() => {
    const link = (window as any).block().querySelector('a[href="#plain"]') as HTMLElement;
    return !link.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, button: 0 }));
  });
  expect(cancelled).toBe(false);
});

// A page handler that stops the event at the link must not defeat the guard: the editor listens as the event goes down.
test('a page handler that stops a click at a link in an atom does not defeat the field link guard', async ({ page }) => {
  await open(page, innerLink);
  const cancelled = await page.evaluate(() => {
    const link = (window as any).block().querySelector('[data-field="atom"] a[href="#inner"]') as HTMLElement;
    for (const type of ['click', 'auxclick']) link.addEventListener(type, (ev) => ev.stopPropagation());
    const fire = (type: string, button: number) =>
      !link.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, button }));
    return { click: fire('click', 0), auxclick: fire('auxclick', 1) };
  });
  expect(cancelled).toEqual({ click: true, auxclick: true });
  // And a real click on it goes nowhere.
  await page.evaluate(() => {
    const link = (window as any).block().querySelector('[data-field="atom"] a[href="#inner"]') as HTMLElement;
    link.addEventListener('click', (ev) => ev.stopPropagation());
  });
  await page.locator('p[data-anchor][contenteditable="true"] [data-field="atom"] a[href="#inner"]').click();
  await page.waitForTimeout(200);
  expect(await page.evaluate(() => location.hash)).toBe('');
});

// Typing over the atom of a paragraph that shows nothing but fields: the placeholder space such a paragraph renders is not
// text the session holds, so the two edits that replace the atom (the text beside the field, then the field's text) must
// check the session against the text it holds, or the text goes in as one replacement over the field's code, where it does
// not show. The atom alone, or the atom and the placeholder, selected.
for (const tracked of [false, true]) {
  for (const how of ['Shift+ArrowRight', 'Shift+ArrowLeft', 'selectNode', 'select all'] as const) {
    test(`typing over the atom of a paragraph that shows only an atom whose result is empty (${how}${tracked ? ', tracked' : ''})`,
      async ({ page }) => {
        await openParagraph(page, showsNothing, tracked ? { trackedChanges: 1 /* TrackedChangeMode.RenderInline */, revisionAuthor: 'Reviewer' } : {});
        await page.evaluate((how) => {
          const block: HTMLElement = (window as any).block();
          block.focus();
          const atom = block.querySelector('[data-field="atom"]')!;
          const at = Array.prototype.indexOf.call(block.childNodes, atom) as number;
          const selection = window.getSelection()!;
          if (how === 'Shift+ArrowRight') selection.collapse(block, at);
          else if (how === 'Shift+ArrowLeft') selection.collapse(block, at + 1);
          else if (how === 'selectNode') {
            const range = document.createRange();
            range.selectNode(atom);
            selection.removeAllRanges();
            selection.addRange(range);
          } else selection.selectAllChildren(block);
        }, how);
        if (how.startsWith('Shift+')) await page.keyboard.press(how);
        await page.keyboard.type('Z');
        expect(await saved(page)).toEqual({ text: 'Z', failures: [] });
        expect(await shownText(page)).toBe('Z');
        // The typed text is outside the field, not in its hidden result.
        expect(await outsideFields(page)).toEqual({ text: 'Z', inserted: tracked });
        await page.evaluate(() => (window as any).block().focus());
        await page.keyboard.press('Control+Z');
        expect(await saved(page)).toEqual({ text: 'Dr', failures: [] });
      });
  }
}

// Enter in a paragraph that shows only fields, after typing past the placeholder space: the commit leaves the space out of
// the session's text, so the caret offset the split uses must be the session's, or the split is refused and Enter does nothing.
/** The text of each paragraph of the saved document, and any edit the editor reported failed. */
async function paragraphTexts(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      return {
        texts: Object.keys(s.project().anchorIndex).filter((a) => a.startsWith('p:')).map((id) => s.getAnchorInfo(id).visibleText as string),
        failures: w.failures as unknown[],
      };
    } finally { s.close(); }
  });
}

for (const tracked of [false, true]) {
  const options = tracked ? { trackedChanges: 1 /* TrackedChangeMode.RenderInline */, revisionAuthor: 'Reviewer' } : {};
  const suffix = tracked ? ' (tracked)' : '';
  test(`Enter after typing at the end of a paragraph that shows only an atom whose result is empty${suffix}`, async ({ page }) => {
    await openParagraph(page, showsNothing, options);
    await typeAtEnd(page, 'x');
    await page.keyboard.press('Enter');
    expect(await page.evaluate(() => document.querySelectorAll('p[data-anchor][contenteditable="true"]').length)).toBe(2);
    expect(await paragraphTexts(page)).toEqual({ texts: ['Drx', ''], failures: [] });
  });

  test(`Enter inside text typed after the placeholder of a paragraph that shows only an atom whose result is empty${suffix}`,
    async ({ page }) => {
      await openParagraph(page, showsNothing, options);
      await typeAtEnd(page, 'xy');
      await page.keyboard.press('ArrowLeft');
      await page.keyboard.press('Enter');
      expect(await paragraphTexts(page)).toEqual({ texts: ['Drx', 'y'], failures: [] });
    });

  test(`Enter after typing at the end of a paragraph that shows only a page field with an empty result${suffix}`, async ({ page }) => {
    await openParagraph(page, field(code(' PAGE '), ''), { paginated: true, ...options });
    await typeAtEnd(page, 'x');
    await page.keyboard.press('Enter');
    expect(await paragraphTexts(page)).toEqual({ texts: ['x', ''], failures: [] });
  });
}

// The first paragraph the split leaves is the session's text, with no placeholder in it: typing at its end goes after it.
test('typing in the first paragraph after Enter, in a paragraph that shows only an atom whose result is empty',
  async ({ page }) => {
    await openParagraph(page, showsNothing, {});
    await typeAtEnd(page, 'x');
    await page.keyboard.press('Enter');
    await page.evaluate(() => {
      const first: HTMLElement = (window as any).block();
      first.focus();
      window.getSelection()!.selectAllChildren(first);
      window.getSelection()!.collapseToEnd();
    });
    await page.keyboard.type('y');
    expect(await paragraphTexts(page)).toEqual({ texts: ['Drxy', ''], failures: [] });
  });

// Issue #1886: a paragraph's edit, committed when the caret leaves it, is one span of text per part between the atoms
// it left. As one span from the first changed character to the last, edits on both sides of an atom covered it and
// rewrote the field as plain text, its hidden code with it; and deleting literal text alike the next atom's counted text
// could take the atom's characters in its place.
for (const { name, hidden, shown, xml } of fields) {
  for (const tracked of [false, true]) {
    const suffix = tracked ? ', tracked' : '';
    test(`typing on both sides of ${name} before leaving the paragraph keeps the field${suffix}`, async ({ page }) => {
      await open(page, xml, tracked);
      await caret(page, 'before');
      await page.keyboard.type('see ');
      await caret(page, 'after');
      await page.keyboard.type('.');
      expect(await saved(page)).toEqual({ text: `Lead see ${hidden}${shown}. tail`, failures: [] });
      expect(await shownText(page)).toBe(`Lead see ${shown}. tail`);
      expect(await fieldCount(page)).toBe(2);
    });

    test(`Backspace before and Delete after ${name} in one visit keep the field${suffix}`, async ({ page }) => {
      await open(page, xml, tracked);
      await caret(page, 'before');
      await page.keyboard.press('Backspace');
      await caret(page, 'after', 'Lead');
      await page.keyboard.press('Delete');
      expect(await saved(page)).toEqual({ text: `Lead${hidden}${shown}tail`, failures: [] });
      expect(await shownText(page)).toBe(`Lead${shown}tail`);
      expect(await fieldCount(page)).toBe(2);
    });
  }
}

test('Backspace of the text before an atom and typing at the paragraph\'s end in one visit keep the field', async ({ page }) => {
  await open(page, fields[0].xml);
  await caret(page, 'before');
  await page.keyboard.press('Backspace');
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    window.getSelection()!.selectAllChildren(block);
    window.getSelection()!.collapseToEnd();
  });
  await page.keyboard.type('Y');
  expect(await saved(page)).toEqual({ text: 'Lead1First tailY', failures: [] });
  expect(await shownText(page)).toBe('LeadFirst tailY');
  expect(await fieldCount(page)).toBe(2);
});

// Issue #1886: a paragraph that shows nothing but fields renders its placeholder as the caret's placeholder break, which
// no offset counts, so the block's text is the session's from the start. A command right after typing there acts on the
// typed text before the paragraph is committed; it was refused, or Tab landed one character late.
async function typedAfterFields(page: Page) {
  await openParagraph(page, showsNothing, {});
  await typeAtEnd(page, 'ZY');
  await page.keyboard.press('Shift+ArrowLeft');
}

for (const [name, apply, pattern] of [
  ['bold', (p: Page) => p.keyboard.press('Control+b'), /<w:b\b[^>]*\/>\s*<\/w:rPr>\s*<w:t\b[^>]*>Y<\/w:t>/],
  ['a font size', (p: Page) => p.evaluate(() => (window as any).editor.setFontSize(14)), /<w:sz w:val="28"[^>]*\/>(?:(?!<\/w:r>)[\s\S])*>Y<\/w:t>/],
  ['a comment', (p: Page) => p.evaluate(() => { (window as any).editor.addComment('Check.'); }), /<w:commentRangeStart\b[^>]*\/>\s*<w:r\b[^>]*>\s*<w:t\b[^>]*>Y<\/w:t>/],
] as const) {
  test(`${name} right after typing in a paragraph that shows only fields goes on the selected text`, async ({ page }) => {
    await typedAfterFields(page);
    await apply(page);
    expect(await saved(page)).toEqual({ text: 'DrZY', failures: [] });
    expect(await savedXml(page)).toMatch(pattern);
  });
}

test('Tab right after typing in a paragraph that shows only fields goes at the caret', async ({ page }) => {
  await openParagraph(page, showsNothing, {});
  await typeAtEnd(page, 'ZY');
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('Tab');
  expect(await saved(page)).toEqual({ text: 'DrZ\tY', failures: [] });
});

test('find and replaceMatch right after typing in a paragraph that shows only fields replace the match', async ({ page }) => {
  await openParagraph(page, showsNothing, {});
  await typeAtEnd(page, 'ZY');
  await page.evaluate(() => {
    const editor = (window as any).editor;
    const [match] = editor.find('Y');
    editor.replaceMatch(match, 'Q');
  });
  expect(await saved(page)).toEqual({ text: 'DrZQ', failures: [] });
});

// A selection from text typed in a paragraph that shows only fields into the next paragraph.
const selectIntoNext = (page: Page) => page.evaluate(() => {
  const [first, second]: HTMLElement[] = (window as any).blocks();
  const walker = document.createTreeWalker(first, NodeFilter.SHOW_TEXT);
  let typed: Text | null = null;
  for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.textContent!.includes('ZY')) typed = node as Text;
  const range = document.createRange();
  range.setStart(typed!, typed!.data.indexOf('Z') + 1);
  range.setEnd(second.querySelector('span')!.firstChild!, 2);
  window.getSelection()!.removeAllRanges();
  window.getSelection()!.addRange(range);
});
for (const [name, key, texts] of [['Delete', 'Delete', ['DrZxt']], ['bold', 'Control+b', ['DrZY', 'next']]] as const) {
  test(`${name} over a selection from text typed in a paragraph that shows only fields into the next paragraph`, async ({ page }) => {
    await openBlocks(page, [showsNothing, `<w:p>${run('next')}</w:p>`]);
    await typeAtEnd(page, 'ZY');
    await selectIntoNext(page);
    await page.keyboard.press(key);
    expect(await paragraphTexts(page)).toEqual({ texts, failures: [] });
    if (key === 'Control+b') expect(await savedXml(page)).toMatch(/<w:b\b[^>]*\/>\s*<\/w:rPr>\s*<w:t\b[^>]*>Y<\/w:t>/);
  });
}

// The browser's own undo and redo after typing and a command in a paragraph that shows only fields do what they do in
// an ordinary paragraph: the editor takes nothing out of such a paragraph by script, which put the browser's undo
// history out of step with the page and garbled the text.
test('native undo and redo after typing and bold in a paragraph that shows only fields match an ordinary paragraph', async ({ page }) => {
  const outcome = async (content: string) => {
    await openParagraph(page, content, {});
    await typeAtEnd(page, 'ZY');
    await page.keyboard.press('Shift+ArrowLeft');
    await page.keyboard.press('Control+b');
    await page.evaluate(() => document.execCommand('undo'));
    await page.evaluate(() => document.execCommand('redo'));
    return saved(page);
  };
  expect(await outcome(showsNothing)).toEqual(await outcome(run('Dr')));
});

// Backspace taking the only character shown beside a field that shows nothing leaves Chromium's caret placeholder before
// the field; it is no line break, also once text is typed there.
for (const [name, xml, options, counted] of [
  ['an atom whose result is empty', showsNothing, {}, 'Dr'],
  ['a page field with an empty result (page view)', field(code(' PAGE '), ''), { paginated: true }, ''],
] as const) for (const typed of ['', 'z']) {
  test(`Backspacing the only character shown beside ${name}${typed ? ', then typing,' : ''} writes no line break`, async ({ page }) => {
    await openParagraph(page, run('x') + xml, options);
    await page.evaluate(() => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (node.textContent === 'x') return window.getSelection()!.collapse(node, 1);
      }
    });
    await page.keyboard.press('Backspace');
    await page.keyboard.type(typed);
    expect(await saved(page)).toEqual({ text: typed + counted, failures: [] });
    expect(await savedXml(page)).not.toMatch(/<w:br\b/);
  });
}


// A page field whose result is empty counts no text, so the offset of text typed just after it is also the offset just
// before it, and the session put the text before it (issue #1898). The editor now says which side the text was typed on.
for (const side of ['before', 'after'] as const) {
  test(`text typed just ${side} a page field with an empty result is saved ${side} it (page view)`, async ({ page }) => {
    await openParagraph(page, run('Pg ') + field(code(' PAGE '), ''), { paginated: true });
    if (side === 'after') await typeAtEnd(page, 'x');
    else {
      await caret(page, 'before', 'Pg ');
      await page.keyboard.type('x');
    }
    expect(await saved(page)).toEqual({ text: 'Pg x', failures: [] });
    const order = Array.from((await savedXml(page)).matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>|w:fldCharType="(\w+)"/g))
      .map((m) => m[1] ?? `{${m[2]}}`).join('');
    expect(order).toBe(side === 'after' ? 'Pg {begin}{separate}{end}x' : 'Pg x{begin}{separate}{end}');
  });
}

// Shift+Enter just before a field that shows nothing is one line break (issue #1898). Chromium also puts a break before
// the field, to hold the caret on the line the field now starts, and the editor counted both.
for (const lead of ['', 'Lead '] as const) for (const typed of ['', 'z']) {
  test(`Shift+Enter before a field that shows nothing${lead ? ', after text' : ''}${typed ? ', then typing,' : ''} is one line break`, async ({ page }) => {
    await openParagraph(page, (lead ? run(lead) : '') + showsNothing, {});
    await page.evaluate((lead) => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      if (!lead) return window.getSelection()!.collapse(block, 0);
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (node.textContent === lead) return window.getSelection()!.collapse(node, lead.length);
      }
      throw new Error('no text before the field');
    }, lead);
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type(typed);
    // The field shows nothing, so before it and after it are one place on the new line; Chromium types after it.
    expect(await saved(page)).toEqual({ text: `${lead}\nDr${typed}`, failures: [] });
    expect((await savedXml(page)).match(/<w:br\b/g)).toHaveLength(1);
  });
}

// Text typed at the end of a paragraph that shows only fields goes after them, however the caret got there, a typed
// space included, and in a tracked, a right-to-left and a table-cell paragraph alike.
for (const typed of [' ', ' x'] as const) {
  for (const reach of ['End', 'click'] as const) {
    test(`${JSON.stringify(typed)} typed at the end of a paragraph that shows only fields, reached by ${reach}`, async ({ page }) => {
      await openParagraph(page, showsNothing, {});
      if (reach === 'End') {
        await typeAtEnd(page, '');
        await page.keyboard.press('Home');
        await page.keyboard.press('End');
      } else {
        const at = await page.evaluate(() => {
          const box = (window as any).block().getBoundingClientRect();
          return { x: box.right - 3, y: box.top + box.height / 2 };
        });
        await page.mouse.click(at.x, at.y);
      }
      await page.keyboard.type(typed);
      // A space typed just after a field is a non-breaking one, as after any field: it is text either way.
      const { text, failures } = await saved(page);
      expect({ text: text.replace(/\u00a0/g, ' '), failures }).toEqual({ text: `Dr${typed}`, failures: [] });
    });
  }
}

for (const [name, content, options] of [
  ['tracked', showsNothing, { trackedChanges: 1 /* TrackedChangeMode.RenderInline */, revisionAuthor: 'Reviewer' }],
  ['right-to-left', '<w:pPr><w:bidi/></w:pPr>' + showsNothing, {}],
] as const) {
  test(`typing at the end of a ${name} paragraph that shows only fields`, async ({ page }) => {
    await openParagraph(page, content, options);
    await typeAtEnd(page, 'x');
    expect(await saved(page)).toEqual({ text: 'Drx', failures: [] });
    expect(await fieldCount(page)).toBe(2);
  });
}

test('typing at the end of a table-cell paragraph that shows only fields', async ({ page }) => {
  await openBlocks(page, [run('Before'), cellOf(showsNothing)]);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).blocks()[1];
    block.focus();
    window.getSelection()!.selectAllChildren(block);
    window.getSelection()!.collapseToEnd();
  });
  await page.keyboard.type('x');
  expect(await paragraphTexts(page)).toEqual({ texts: ['Before', 'Drx'], failures: [] });
});

for (const [name, literal, xml, shown] of [['empty IF', 'Dr', showsNothing, ''], ['IF', '1First', fields[0].xml, 'First']] as const) {
  test(`deleting literal text alike the next ${name} atom's counted text deletes the literal`, async ({ page }) => {
    await openParagraph(page, run(literal) + xml + run(' tail'), {});
    await page.evaluate((literal) => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      const text = document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode() as Text;
      const range = document.createRange();
      range.setStart(text, 0);
      range.setEnd(text, literal.length);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    }, literal);
    await page.keyboard.press('Delete');
    expect(await saved(page)).toEqual({ text: `${literal} tail`, failures: [] });
    expect(await shownText(page)).toBe(`${shown} tail`);
    expect(await fieldCount(page)).toBe(2);
  });
}

// A field atom is not dragged: dropped, it would be the text it shows, which is no field.
test('dragging a selected atom within its paragraph changes nothing', async ({ page }) => {
  await openParagraph(page, run('Lead ') + fields[0].xml + run(' tail end'), {});
  const atom = page.locator('[data-field]').first();
  const box = (await atom.boundingBox())!;
  await page.mouse.dblclick(box.x + box.width / 2, box.y + box.height / 2);
  const target = await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const at = (n.textContent ?? '').indexOf('end');
      if (at < 0) continue;
      const range = document.createRange();
      range.setStart(n, at);
      range.setEnd(n, at + 1);
      const rect = range.getBoundingClientRect();
      return { x: rect.left + 1, y: rect.top + rect.height / 2 };
    }
    throw new Error('no end');
  });
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(target.x, target.y, { steps: 12 });
  await page.mouse.up();
  expect(await saved(page)).toEqual({ text: 'Lead 1First tail end', failures: [] });
  expect(await fieldCount(page)).toBe(2);
});

test('a drag starting on an atom in a link is not started', async ({ page }) => {
  await open(page, linkedIf);
  const prevented = await page.evaluate(() => {
    const link = (window as any).block().querySelector('a[href]') as HTMLElement;
    const event = new DragEvent('dragstart', { bubbles: true, cancelable: true, dataTransfer: new DataTransfer() });
    link.querySelector('[data-field="atom"]')!.dispatchEvent(event);
    return event.defaultPrevented;
  });
  expect(prevented).toBe(true);
});

test('a drag of text beside an atom is left to the browser', async ({ page }) => {
  await open(page, fields[0].xml);
  const prevented = await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    const text = document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode() as Text;
    const range = document.createRange();
    range.setStart(text, 0);
    range.setEnd(text, 4);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    const event = new DragEvent('dragstart', { bubbles: true, cancelable: true, dataTransfer: new DataTransfer() });
    text.parentElement!.dispatchEvent(event);
    return event.defaultPrevented;
  });
  expect(prevented).toBe(false);
});

// Issue #1886: Backspace just after, or Delete just before, a field atom takes that atom and nothing else, beside other
// atoms and links around atoms, and in a right-to-left paragraph, where the converter writes an invisible direction mark
// beside a field.
test('Delete after ArrowRight over the first of three atoms takes only the second', async ({ page }) => {
  await open(page, fields[0].xml + ifB + linkedIf);
  await caret(page, 'before');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('Delete');
  expect(await saved(page)).toEqual({ text: 'Lead 1First1Linked tail', failures: [] });
  expect(await shownText(page)).toBe('Lead FirstLinked tail');
  expect(await fieldCount(page)).toBe(4);
});

test('Backspace after a link around an atom that follows two atoms takes only the link', async ({ page }) => {
  await open(page, fields[0].xml + ifB + linkedIf);
  await caret(page, 'after');
  await page.keyboard.press('Backspace');
  expect(await saved(page)).toEqual({ text: 'Lead 1First1b tail', failures: [] });
  expect(await shownText(page)).toBe('Lead Firstb tail');
  expect(await fieldCount(page)).toBe(4);
});

test('Backspace after an atom in a right-to-left paragraph takes the atom', async ({ page }) => {
  await openParagraph(page, '<w:pPr><w:bidi/></w:pPr>' + run('שלום ') + fields[0].xml + run(' עולם'), {});
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const at = (n.textContent ?? '').indexOf(' עולם');
      if (at >= 0) return window.getSelection()!.collapse(n, at);
    }
  });
  await page.keyboard.press('Backspace');
  expect(await saved(page)).toEqual({ text: 'שלום  עולם', failures: [] });
  expect(await fieldCount(page)).toBe(0);
});

// Issue #1886: a click inside an atom puts the caret beside it, on the side clicked, and a double click selects it, so
// typing goes beside the field or replaces it; inside the non-editable atom, typing went nowhere.
for (const side of ['left', 'right'] as const) {
  test(`typing after a click on the ${side} of an atom goes beside it`, async ({ page }) => {
    await open(page, fields[0].xml);
    const box = (await page.locator('[data-field]').first().boundingBox())!;
    await page.mouse.click(box.x + box.width * (side === 'left' ? 0.35 : 0.65), box.y + box.height / 2);
    await page.keyboard.type('Z');
    expect(await saved(page)).toEqual({ text: side === 'left' ? 'Lead Z1First tail' : 'Lead 1FirstZ tail', failures: [] });
    expect(await fieldCount(page)).toBe(2);
  });
}

test('typing after a double click on an atom replaces the field', async ({ page }) => {
  await open(page, fields[0].xml);
  const box = (await page.locator('[data-field]').first().boundingBox())!;
  await page.mouse.dblclick(box.x + box.width / 2, box.y + box.height / 2);
  await page.keyboard.type('Z');
  expect(await saved(page)).toEqual({ text: 'Lead Z tail', failures: [] });
  expect(await fieldCount(page)).toBe(0);
});

// Issue #1886: an edit of a selected atom between two links built around atoms takes that atom only. Chromium's own
// edit took everything after the atom in the paragraph and inserted nothing.
for (const [gesture, added] of [['type', 'x'], ['Backspace', ''], ['Delete', ''], ['paste', 'pp'], ['cut', '']] as const) {
  test(`${gesture} over an atom selected between two links around atoms takes only that atom`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, linkedIf + ifB + linkedIf);
    await caret(page, 'before');
    for (const key of ['ArrowRight', 'ArrowRight', 'Shift+ArrowRight']) await page.keyboard.press(key);
    // The shape under test: the selection holds the middle atom and nothing else.
    expect(await page.evaluate(() => window.getSelection()!.toString())).toBe('b');
    if (gesture === 'type') await page.keyboard.type(added);
    else if (gesture === 'paste') {
      await page.evaluate((text) => navigator.clipboard.writeText(text), added);
      await page.keyboard.press('Control+V');
    } else if (gesture === 'cut') await page.keyboard.press('Control+X');
    else await page.keyboard.press(gesture);
    expect(await saved(page)).toEqual({ text: `Lead 1Linked${added}1Linked tail`, failures: [] });
    expect(await fieldCount(page)).toBe(4);
  });
}

// A document of several blocks: the blank document's paragraph holding the first, the others after it. With `note`, a
// footnote is cited at `at` in the paragraph whose text holds `in`, its paragraph ending in `runs` and followed by one
// holding `next`.
async function openBlocks(page: Page, blocks: string[], options: Record<string, unknown> = {},
  note?: { in: string, at: number, runs?: string, next?: string }) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ blocks, options, note }) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    for (const xml of blocks.slice(1).reverse()) {
      const edit = s.raw.insertXml(anchor, 'after', xml.replace(/^<w:(\w+)/, `<w:$1 ${ns}`));
      if (!edit.success) throw new Error(JSON.stringify(edit));
    }
    if (!s.raw.replaceXml(anchor, `${start}${blocks[0]}</w:p>`).success) throw new Error('replace');
    if (note) {
      const id = Object.keys(s.project().anchorIndex)
        .find((a) => a.startsWith('p:') && (s.getAnchorInfo(a).visibleText as string).includes(note.in))!;
      if (!s.insertFootnote(id, note.at, 'A note.').success) throw new Error('insertFootnote');
      const fn = () => Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:fn:'))!;
      if (note.runs) {
        if (!s.raw.replaceXml(fn(), (s.raw.getXml(fn()) as string).replace(/<\/w:p>$/, `${note.runs}</w:p>`)).success) {
          throw new Error('note runs');
        }
      }
      if (note.next && !s.raw.insertXml(fn(), 'after', `<w:p ${ns}>${note.next}</w:p>`).success) throw new Error('note next');
    }
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D, { onEditFailed: (e: unknown) => w.failures.push(e), ...options });
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
    w.block = () => w.blocks()[0];
  }, { blocks, options, note });
}

/** The saved footnote's text. */
async function savedNote(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => /^(li|p):fn:/.test(a))!;
      return s.getAnchorInfo(id).visibleText as string;
    } finally { s.close(); }
  });
}

/** Whether the start of the paragraph holding `Next` shows bold on the page, and whether its `Ne`, the part a selection
 *  into it held, is a bold run in the saved document. */
async function boldInNext(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const shown = w.blocks().find((b: HTMLElement) => b.textContent!.includes('Next'))!;
    const text = document.createTreeWalker(shown, NodeFilter.SHOW_TEXT).nextNode()!;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex)
        .find((a) => a.startsWith('p:') && (s.getAnchorInfo(a).visibleText as string).includes('Next'))!;
      // (tracked, the run's properties also hold the ones it had, in a property change)
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const xml = new DOMParser().parseFromString(s.raw.getXml(id), 'application/xml');
      const bold = Array.from(xml.getElementsByTagNameNS(W, 'r')).filter((r) => Array.from(r.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).join('') === 'Ne'
        && Array.from(r.children).some((rPr) => rPr.localName === 'rPr' && Array.from(rPr.children).some((b) => b.localName === 'b')));
      return { page: Number(getComputedStyle(text.parentElement!).fontWeight) >= 600, saved: bold.length === 1 };
    } finally { s.close(); }
  });
}

/** Open, in page view, a footnote cited at the end of a body that fills the first page, its paragraph ending in the runs
 *  `runs` makes around 400 words, which the page splits across pages: `block()` is the part on the first page, the one
 *  that keeps the paragraph's anchor. */
async function openSplitNote(page: Page, runs: (words: string) => string, tracked: boolean, after: string[] = [],
  next?: string) {
  const words = Array.from({ length: 400 }, (_, n) => `w${n}`).join(' ');
  await openBlocks(page, [run('Body 0'), ...Array.from({ length: 33 }, (_, n) => `<w:p>${run(`Body ${n + 1}`)}</w:p>`),
    `<w:p>${run('Lead here')}</w:p>`, ...after.map((text) => `<w:p>${run(text)}</w:p>`)],
  { paginated: true, ...(tracked ? { trackedChanges: 1, revisionAuthor: 'Reviewer' } : {}) },
  { in: 'Lead', at: 4, runs: runs(words), next });
  await page.evaluate(() => {
    const w = window as any;
    w.block = () => w.blocks().find((b: HTMLElement) => b.closest('.page-footnotes'));
  });
}

/** How many times the page's note areas show `text`. */
async function shownInNotes(page: Page, text: string) {
  return page.evaluate((text) => Array.from(document.querySelectorAll('.page-footnotes'))
    .reduce((count, area) => count + (area.textContent ?? '').split(text).length - 1, 0), text);
}

/** The text each paragraph shows on the page, once committed, and the text each shows when the saved document is
 *  opened again: the page and the document must agree. */
async function pageAndDocument(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const shown = (blocks: HTMLElement[]) => blocks.map((b) => (b.textContent ?? '').replace(/[‎‏ ]/g, '').trim());
    const onPage = shown(w.blocks());
    const again = document.createElement('div');
    document.body.appendChild(again);
    const reopened = w.Docxodus.DocxEditor.open(again, w.editor.save(), w.Docxodus, {});
    const saved = shown(Array.from(again.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]')));
    reopened.close?.();
    again.remove();
    return { onPage, saved, failures: w.failures as unknown[] };
  });
}

const cellOf = (...paragraphs: string[]) => '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>'
  + '<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>' + paragraphs.map((p) => `<w:p>${p}</w:p>`).join('')
  + '</w:tc></w:tr></w:tbl>';

// Issue #1886, review: a selection holding an atom that reaches other paragraphs is not taken by the editor, which
// commits only the paragraph it is in. Taken, the other paragraphs' text left the page and stayed in the document.
test('typing over a selection from an atom\'s paragraph into the next ones in a table cell keeps the page and the document alike', async ({ page }) => {
  await openBlocks(page, [run('Before'), cellOf(run('Lead ') + fields[0].xml + run(' tail'), run('Second para'), run('Third para'))]);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).blocks()[1];
    block.focus();
    const lead = block.querySelector('span')!.firstChild!;
    window.getSelection()!.collapse(lead, 2);
  });
  for (const key of ['Shift+ArrowDown', 'Shift+ArrowDown']) await page.keyboard.press(key);
  await page.keyboard.type('x');
  const { onPage, saved: inDocument, failures } = await pageAndDocument(page);
  expect(failures).toEqual([]);
  expect(onPage).toEqual(inDocument);
});

test('an IME composition over a selection from an atom\'s paragraph into the next keeps the page and the document alike', async ({ page }) => {
  await openBlocks(page, [run('Lead ') + fields[0].xml + run(' tail'), `<w:p>${run('Second para')}</w:p>`]);
  await page.evaluate(() => {
    const [first, second]: HTMLElement[] = (window as any).blocks();
    first.focus();
    const range = document.createRange();
    range.setStart(first.querySelector('span')!.firstChild!, 2);
    range.setEnd(second.querySelector('span')!.firstChild!, 3);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('Input.imeSetComposition', { text: 'k', selectionStart: 1, selectionEnd: 1 });
  await cdp.send('Input.insertText', { text: 'か' });
  const { onPage, saved: inDocument, failures } = await pageAndDocument(page);
  expect(failures).toEqual([]);
  expect(onPage).toEqual(inDocument);
});

// Issue #1886, review: an image beside an atom takes no offset, so Backspace just after the image, or Delete just before
// it, is beside the image, not the atom: the field stays.
const PICTURE = fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), '..', '..', 'TestFiles', 'img.png'))
  .toString('base64');
/** A document of one paragraph, `Lead `, `before`, a picture, `after` and ` tail`, built as a package: the session puts
 *  no picture in a paragraph holding a complex field, and its XML edits take no picture markup. */
async function openWithPicture(page: Page, before: string, after: string) {
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const picture = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
    + '<wp:extent cx="254000" cy="254000"/><wp:docPr id="1" name="Picture 1"/>'
    + `<a:graphic xmlns:a="${A}"><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}">`
    + '<pic:nvPicPr><pic:cNvPr id="1" name="img.png"/><pic:cNvPicPr/></pic:nvPicPr>'
    + `<pic:blipFill><a:blip r:embed="rIdPicture" xmlns:r="${R_NS}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
    + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const relationship = (id: string, kind: string, target: string) =>
    `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const bytes = storedZip([
    { name: '[Content_Types].xml', data: xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>') },
    { name: '_rels/.rels', data: xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + relationship('rId1', 'officeDocument', 'word/document.xml') + '</Relationships>') },
    { name: 'word/_rels/document.xml.rels', data: xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + relationship('rId1', 'styles', 'styles.xml') + relationship('rIdPicture', 'image', 'media/img.png') + '</Relationships>') },
    { name: 'word/styles.xml', data: xml(`<w:styles xmlns:w="${W_NS}"/>`) },
    { name: 'word/media/img.png', data: Buffer.from(PICTURE, 'base64') },
    { name: 'word/document.xml', data: xml(`<w:document xmlns:w="${W_NS}"><w:body><w:p>${run('Lead ')}${before}${picture}${after}`
      + `${run(' tail')}</w:p><w:sectPr/></w:body></w:document>`) },
  ]);
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate((docx) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(docx), w.Docxodus,
      { onEditFailed: (e: unknown) => w.failures.push(e) });
    w.block = () => container.querySelector('p[data-anchor][contenteditable="true"]');
  }, Array.from(bytes));
}

/** The failure the editor reports when an edit takes a picture from a paragraph that holds a complex field. */
const PICTURE_IN_FIELD_PARAGRAPH = expect.objectContaining({ code: 'unsupported_image_markup' });

for (const [key, side] of [['Backspace', 'after'], ['Delete', 'before']] as const) {
  test(`${key} beside an image ${side} an atom keeps the field`, async ({ page }) => {
    await openWithPicture(page, side === 'after' ? fields[0].xml : '', side === 'after' ? '' : fields[0].xml);
    // The caret on the image's far side from the atom.
    await page.evaluate((side) => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      const img = block.querySelector('img')!;
      const parent = img.parentNode!;
      window.getSelection()!.collapse(parent, Array.prototype.indexOf.call(parent.childNodes, img) + (side === 'after' ? 1 : 0));
    }, side);
    await page.keyboard.press(key);
    // The session does not remove a picture from a paragraph that holds a complex field, so the editor refuses the
    // deletion and the page shows the picture again (issue #1906).
    expect(await saved(page)).toEqual({ text: 'Lead 1First tail', failures: [PICTURE_IN_FIELD_PARAGRAPH] });
    expect(await fieldCount(page)).toBe(2);
    expect(await page.evaluate(() => (window as any).block().querySelectorAll('img').length)).toBe(1);
  });
}

// Issue #1886, review: committed in two parts, text typed after a shown deletion stays after it when the part before
// the atom changed length too.
test('text typed after a shown deletion, with text typed before an atom too, is inserted after the deletion', async ({ page }) => {
  const del = '<w:del w:id="7" w:author="Author" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>XY</w:delText></w:r></w:del>';
  await openParagraph(page, run('Lead ') + fields[0].xml + run(' ab') + del + run('cd tail'),
    { trackedChanges: 1 /* TrackedChangeMode.RenderInline */, revisionAuthor: 'Reviewer' });
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const deletion = block.querySelector('del')!;
    window.getSelection()!.collapse(deletion.parentNode!, Array.prototype.indexOf.call(deletion.parentNode!.childNodes, deletion) + 1);
  });
  await page.keyboard.type('Q');
  await caret(page, 'before');
  await page.keyboard.type('ZZZ');
  expect(await saved(page)).toEqual({ text: 'Lead ZZZ1First abQcd tail', failures: [] });
  expect(await savedXml(page)).toMatch(/>XY<\/w:delText>[\s\S]*<w:ins\b[\s\S]*>Q<\/w:t>/);
});

// Issue #1886, review: edits on both sides of an atom that Chromium then replaces with a copy keep the field.
test('edits on both sides of an atom replaced by a copy keep the field', async ({ page }) => {
  await open(page, linkedIf + ifB);
  await caret(page, 'before');
  await page.keyboard.type('X');
  await caret(page, 'after');
  await page.keyboard.type('.');
  await editAtoms(page, { replace: [1] });
  expect(await saved(page)).toEqual({ text: 'Lead X1Linked1b. tail', failures: [] });
  expect(await fieldCount(page)).toBe(4);
});

// Issue #1886: after ArrowRight over a link around an atom, Shift+ArrowRight selects only the link's edge, and the
// character typed over that selection was lost. It goes after the link.
test('a character typed after ArrowRight and Shift+ArrowRight over a link around an atom goes after the link', async ({ page }) => {
  await open(page, linkedIf + ifB);
  await caret(page, 'before');
  for (const key of ['ArrowRight', 'Shift+ArrowRight']) await page.keyboard.press(key);
  // The shape under test: a selection that holds nothing.
  expect(await page.evaluate(() => { const s = window.getSelection()!; return [s.isCollapsed, s.toString()]; })).toEqual([false, '']);
  await page.keyboard.type('x');
  expect(await saved(page)).toEqual({ text: 'Lead 1Linkedx1b tail', failures: [] });
  expect(await fieldCount(page)).toBe(4);
});

// Issue #1886: an IME composition over a selected atom composed nothing; the browser does not compose over a
// non-editable box.
test('an IME composition over a selected atom replaces the field with the composed text', async ({ page }) => {
  await open(page, fields[0].xml);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const range = document.createRange();
    range.selectNode(block.querySelector('[data-field]')!);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('Input.imeSetComposition', { text: 'k', selectionStart: 1, selectionEnd: 1 });
  await cdp.send('Input.imeSetComposition', { text: 'ka', selectionStart: 2, selectionEnd: 2 });
  await cdp.send('Input.insertText', { text: 'か' });
  expect(await saved(page)).toEqual({ text: 'Lead か tail', failures: [] });
  expect(await fieldCount(page)).toBe(0);
});

test('Backspace after a page-number field in a right-to-left paragraph (page view) takes the field', async ({ page }) => {
  const rtl = (inner: string) => `<w:r><w:rPr><w:rtl/></w:rPr>${inner}</w:r>`;
  await openParagraph(page, '<w:pPr><w:bidi/></w:pPr>' + rtl('<w:t xml:space="preserve">שלום </w:t>')
    + rtl('<w:fldChar w:fldCharType="begin"/>') + rtl('<w:instrText xml:space="preserve"> PAGE </w:instrText>')
    + rtl('<w:fldChar w:fldCharType="separate"/>') + rtl('<w:t>1</w:t>') + rtl('<w:fldChar w:fldCharType="end"/>')
    + rtl('<w:t xml:space="preserve"> עולם</w:t>'), { paginated: true });
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('[data-field]').length)).toBe(1);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const at = (n.textContent ?? '').indexOf(' עולם');
      if (at >= 0) return window.getSelection()!.collapse(n, at);
    }
  });
  await page.keyboard.press('Backspace');
  expect(await saved(page)).toEqual({ text: 'שלום  עולם', failures: [] });
  expect(await fieldCount(page)).toBe(0);
});

// Issue #1886, review on main: Backspace on an atom just after an image leaves the caret after the image, so the next
// Backspace takes the image from the page, not the text before it. The session does not remove a picture from a paragraph
// that holds a complex field, so the edit is refused whole and the field and picture stay (issue #1906).
test('Backspace on an atom just after an image, then Backspace again, reaches the image, not the text, and the edit is refused', async ({ page }) => {
  await openWithPicture(page, '', fields[0].xml);
  await caret(page, 'after');
  await page.keyboard.press('Backspace');
  await page.keyboard.press('Backspace');
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('img').length)).toBe(0);
  expect(await saved(page)).toEqual({ text: 'Lead 1First tail', failures: [PICTURE_IN_FIELD_PARAGRAPH] });
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('img').length)).toBe(1);
});

// Issue #1886, review on main: an IME composition over a selected atom that is cancelled leaves the field.
test('an IME composition over a selected atom, cancelled, keeps the field', async ({ page }) => {
  await open(page, fields[0].xml);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const range = document.createRange();
    range.selectNode(block.querySelector('[data-field]')!);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('Input.imeSetComposition', { text: 'k', selectionStart: 1, selectionEnd: 1 });
  await cdp.send('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 });
  expect(await saved(page)).toEqual({ text: 'Lead 1First tail', failures: [] });
  expect(await fieldCount(page)).toBe(2);
});

// Issue #1886, review on main: edits on both sides of an atom, one changing an emoji for another, commit whole
// characters: the engine takes no edit that starts inside a character written as two UTF-16 units.
test('text typed before an atom and an emoji after it changed for another commit together', async ({ page }) => {
  await open(page, fields[0].xml + run(' \u{1F600}'));
  await caret(page, 'before');
  await page.keyboard.type('X');
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const at = (n.textContent ?? '').indexOf('\u{1F600}');
      if (at < 0) continue;
      const range = document.createRange();
      range.setStart(n, at);
      range.setEnd(n, at + 2);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      return;
    }
  });
  await page.keyboard.insertText('\u{1F601}');
  expect(await saved(page)).toEqual({ text: 'Lead X1First \u{1F601} tail', failures: [] });
});

// Issue #1886, review on main: a paragraph's edit committed in parts reports a refused part only once the parts made
// before it are rolled back, so the host's handler sees the paragraph as it was.
test('a refused part of an edit on both sides of an atom is reported after the other part is undone', async ({ page }) => {
  await open(page, fields[0].xml);
  await page.evaluate(() => {
    const w = window as any;
    const bridge = w.editor.exports.DocxSessionBridge;
    const real = bridge.ReplaceTextAtSpan;
    let calls = 0;
    bridge.ReplaceTextAtSpan = (...args: unknown[]) => ++calls > 1
      ? JSON.stringify({ success: false, error: { code: 'refused', message: 'refused by the test' } })
      : real.apply(bridge, args);
    w.seen = [];
    w.editor.options.onEditFailed = () => {
      const id = w.editor.unidToFullId.get(w.block().getAttribute('data-anchor'));
      w.seen.push(JSON.parse(bridge.GetAnchorInfo(w.editor.handle, id)).visibleText);
    };
  });
  await caret(page, 'before');
  await page.keyboard.type('X');
  await caret(page, 'after');
  await page.keyboard.type('.');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  expect(await page.evaluate(() => (window as any).seen)).toEqual(['Lead 1First tail']);
});

// In page view a long footnote paragraph is split across pages: the part on the first page holds its anchor, the rest on
// the next page none. Whatever the editor does in that part, the page shows the rest once and the note is what the key
// made it: Enter splits the paragraph in two, Delete at the part's end (not the paragraph's) does nothing, whether the
// next block is a paragraph of the body or the note's own next one, and an edit the session refuses, longer than the
// rest of the paragraph, leaves the note as it was.
for (const [how, next] of [
  ['Enter in', 'After'], ['Delete at the end of', 'After'], ['Delete at the end of', 'Second'], ['a refused edit in', 'After'],
] as const) {
  const second = next === 'Second';
  test(`${how} the part on one page of a note paragraph the page splits${second ? ', before its next paragraph' : ''}, in page view`, async ({ page }) => {
    await openSplitNote(page, (words) => run(` ${words} tail`), false, second ? [] : ['After'], second ? run('Second') : undefined);
    expect(await shownInNotes(page, ' tail')).toBe(1);
    const before = await savedNote(page);
    if (how === 'Enter in') await selectTexts(page, ['w1 ', 2], ['w1 ', 2]);
    else await page.evaluate(() => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      window.getSelection()!.selectAllChildren(block);
      window.getSelection()!.collapseToEnd();
    });
    if (how === 'a refused edit in') {
      await page.evaluate(() => {
        const bridge = (window as any).editor.exports.DocxSessionBridge;
        bridge.ReplaceTextAtSpan = bridge.ReplaceText = () =>
          JSON.stringify({ success: false, error: { code: 'refused', message: 'refused by the test' } });
      });
      await page.keyboard.insertText('x'.repeat(4000));
      await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
    } else await page.keyboard.press(how === 'Enter in' ? 'Enter' : 'Delete');
    expect(await shownInNotes(page, ' tail')).toBe(1);
    const notes = await page.evaluate(() => {
      const w = window as any, s = w.Docxodus.openTypedSession(w.editor.save());
      try {
        return Object.keys(s.project().anchorIndex).filter((a) => a.startsWith('p:fn:'))
          .map((id) => s.getAnchorInfo(id).visibleText as string);
      } finally { s.close(); }
    });
    if (how === 'Enter in') expect([notes.length, notes.join('')]).toEqual([2, before]);
    else expect(notes).toEqual(second ? [before, 'Second'] : [before]);
    expect((await savedParagraphs(page)).map(({ text }) => text.trim()).slice(second ? -1 : -2))
      .toEqual(second ? ['Lead here'] : ['Lead here', 'After']);
    expect((await page.evaluate(() => (window as any).failures)).length).toBe(how === 'a refused edit in' ? 1 : 0);
  });
}

// Backspace or Delete beside a note citation does nothing, as the session keeps the citation, also where the key would
// otherwise act past it: on a tab after it, or joining the next paragraph to the one it ends, or the paragraph it opens
// to the one before. From the citation's other side the key acts as it does anywhere.
for (const [key, side, shape, kept] of [
  ['Delete', 'before', 'a tab after it', ['Alpha\tBeta']],
  ['Delete', 'after', 'a tab after it', ['AlphaBeta']],
  ['Delete', 'before', 'the end of its paragraph', ['Alpha', 'Beta']],
  ['Delete', 'after', 'the end of its paragraph', ['Alpha Beta']],
  ['Backspace', 'after', 'the start of its paragraph', ['Alpha', 'Beta']],
  ['Backspace', 'before', 'the start of its paragraph', ['Alpha Beta']],
] as const) {
  test(`${key} just ${side} a note citation at ${shape}`, async ({ page }) => {
    const tab = shape === 'a tab after it';
    await openBlocks(page, tab ? [run('Alpha') + '<w:r><w:tab/></w:r>' + run('Beta')] : [run('Alpha'), `<w:p>${run('Beta')}</w:p>`],
      {}, shape === 'the start of its paragraph' ? { in: 'Beta', at: 0 } : { in: 'Alpha', at: 5 });
    await page.evaluate((side) => {
      const block: HTMLElement = (window as any).blocks().find((b: HTMLElement) => b.querySelector('a.footnote-ref'));
      block.focus();
      const range = document.createRange();
      const citation = block.querySelector('a.footnote-ref')!;
      if (side === 'before') range.setStartBefore(citation);
      else range.setStartAfter(citation);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    }, side);
    await page.keyboard.press(key);
    expect(await page.evaluate(() => document.querySelectorAll('a.footnote-ref').length)).toBe(1);
    expect((await savedParagraphs(page)).map(({ text }) => text.trim())).toEqual(kept);
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });
}

/** Open the saved document again in place of the editor, its first body paragraph changed as `change` says: the run
 *  holding `xyz` made a tracked deletion, or a comment's end moved to just after the note citation after it, as Word
 *  puts it for a comment on a word and its citation (the editor's own comment ends before the citation). */
async function reopenChanged(page: Page, change: 'delete xyz' | 'comment past citation', options: Record<string, unknown> = {}) {
  await page.evaluate(({ change, options }) => {
    const w = window as any, D = w.Docxodus;
    const s = D.openTypedSession(w.editor.save());
    let bytes: Uint8Array;
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:body:'))!;
      const runOf = (inner: string) => new RegExp(`<w:r\\b[^>]*>(?:(?!<w:r\\b).)*?${inner}(?:(?!<w:r\\b).)*?</w:r>`, 's');
      let xml = s.raw.getXml(id) as string;
      if (change === 'delete xyz') {
        const run = runOf('<w:t\\b[^>]*>xyz</w:t>').exec(xml)![0];
        xml = xml.replace(run, '<w:del w:id="9001" w:author="Author" w:date="2026-01-01T00:00:00Z">'
          + run.replace(/<w:t\b[^>]*>xyz<\/w:t>/, '<w:delText xml:space="preserve">xyz</w:delText>') + '</w:del>');
      } else {
        const end = /<w:commentRangeEnd\b[^>]*\/>/.exec(xml)![0], ref = runOf('<w:commentReference\\b').exec(xml)![0];
        xml = xml.replace(end, '').replace(ref, '');
        const citation = runOf('<w:footnoteReference\\b').exec(xml)![0];
        xml = xml.replace(citation, citation + end + ref);
      }
      if (!s.raw.replaceXml(id, xml).success) throw new Error('reopen');
      bytes = s.save();
    } finally { s.close(); }
    let root: HTMLElement = w.blocks()[0];
    while (root.parentElement !== document.body) root = root.parentElement!;
    w.editor.close();
    root.remove();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.editor = D.DocxEditor.open(container, bytes, D, { onEditFailed: (e: unknown) => w.failures.push(e), ...options });
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
  }, { change, options });
}

// A comment marker is hidden: between the caret and a citation it leaves the citation beside the caret, and the key does
// nothing there as well. A comment on the word before the citation puts its marker between them for Delete; one on the
// word and the citation, as Word puts it, after the citation, between it and the caret for Backspace.
for (const [key, shape] of [
  ['Delete', 'a tab after it'], ['Delete', 'the end of its paragraph'], ['Backspace', 'a tab after it'],
] as const) {
  const backward = key === 'Backspace';
  test(backward ? 'Backspace just after a note citation and a comment marker'
    : `Delete just before a comment marker and a note citation at ${shape}`, async ({ page }) => {
    const tab = shape === 'a tab after it';
    await openBlocks(page, tab ? [run('Alpha') + '<w:r><w:tab/></w:r>' + run('Beta')] : [run('Alpha'), `<w:p>${run('Beta')}</w:p>`],
      {}, { in: 'Alpha', at: 5 });
    await page.evaluate(() => {
      const w = window as any, block: HTMLElement = w.blocks()[0];
      block.focus();
      const alpha = document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode() as Text;
      const range = document.createRange();
      range.setStart(alpha, 0);
      range.setEnd(alpha, 5);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      w.editor.addComment('Check.');
    });
    if (backward) await reopenChanged(page, 'comment past citation');
    expect(await page.evaluate((backward) => {
      const block: HTMLElement = (window as any).blocks()[0];
      const marker = block.querySelector('a.comment-marker')!, citation = block.querySelector('a.footnote-ref')!;
      block.focus();
      const range = document.createRange();
      if (backward) range.setStartAfter(marker);
      else range.setStartBefore(marker);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      return !!(marker.compareDocumentPosition(citation)
        & (backward ? Node.DOCUMENT_POSITION_PRECEDING : Node.DOCUMENT_POSITION_FOLLOWING));
    }, backward)).toBe(true);
    await page.keyboard.press(key);
    expect(await page.evaluate(() => ['a.footnote-ref', 'a.comment-marker'].map((s) => document.querySelectorAll(s).length)))
      .toEqual([1, 1]);
    expect((await savedParagraphs(page)).map(({ text }) => text.trim())).toEqual(tab ? ['Alpha\tBeta'] : ['Alpha', 'Beta']);
    expect(await page.evaluate(() => (window as any).editor.listComments().length)).toBe(1);
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });
}

// With tracked changes shown, Backspace or Delete beside a shown deletion steps over it to the live letter beyond, as in
// Word. A note citation past the deletion stops the key, as one beside the caret does: the citation stays, and so does
// the letter past it.
for (const key of ['Backspace', 'Delete'] as const) {
  test(`${key} over a shown deletion to a note citation does nothing`, async ({ page }) => {
    const backward = key === 'Backspace';
    const tracked = { trackedChanges: 1, revisionAuthor: 'Reviewer' };
    // The citation right after `Alpha` for Backspace, right before `Beta` for Delete, with `xyz` deleted between.
    await openBlocks(page, [run('Alpha') + run('xyz') + run('Beta')], tracked, { in: 'Alpha', at: backward ? 5 : 8 });
    await reopenChanged(page, 'delete xyz', tracked);
    const shown = () => page.evaluate(() => ((window as any).blocks()[0].textContent as string).replace(/[\u200e\u200f]/g, ''));
    const [page0, saved0] = [await shown(), await savedParagraphs(page)];
    expect(await page.evaluate((backward) => {
      const block: HTMLElement = (window as any).blocks()[0];
      const del = block.querySelector('del')!, citation = block.querySelector('a.footnote-ref')!;
      block.focus();
      const range = document.createRange();
      if (backward) range.setStartAfter(del);
      else range.setStartBefore(del);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      return [del.textContent, !!(del.compareDocumentPosition(citation)
        & (backward ? Node.DOCUMENT_POSITION_PRECEDING : Node.DOCUMENT_POSITION_FOLLOWING))];
    }, backward)).toEqual(['xyz', true]);
    await page.keyboard.press(key);
    expect(await page.evaluate(() => document.querySelectorAll('a.footnote-ref').length)).toBe(1);
    expect(await shown()).toBe(page0);
    expect(await savedParagraphs(page)).toEqual(saved0);
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });
}

// Issue #1886, second review on main: a footnote citation between the caret and an atom stands between them as an
// image does, so Backspace after the citation does not take the field on its far side.
test('Backspace after a footnote citation just after an atom keeps the field', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ content, at }) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    if (!s.raw.replaceXml(anchor, `${start}${content}</w:p>`).success) throw new Error('replaceXml');
    let id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
    // The citation goes in before the field, then its run moves to just after the field's end.
    if (!s.insertFootnote(id, at, 'A note.').success) throw new Error('insertFootnote');
    id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
    const doc = new DOMParser().parseFromString(s.raw.getXml(id), 'application/xml');
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const citation = doc.getElementsByTagNameNS(W, 'footnoteReference')[0].parentNode as Element;
    const ends = Array.from(doc.getElementsByTagNameNS(W, 'fldChar')).filter((c) => c.getAttributeNS(W, 'fldCharType') === 'end');
    citation.remove();
    (ends[ends.length - 1].parentNode as Element).after(citation);
    if (!s.raw.replaceXml(id, new XMLSerializer().serializeToString(doc)).success) throw new Error('move citation');
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D, { onEditFailed: (e: unknown) => w.failures.push(e) });
    w.block = () => container.querySelector('p[data-anchor][contenteditable="true"]');
  }, { content: paragraph(fields[0].xml, 'apart'), at: 'Lead'.length });
  // The citation follows the atom, outside it.
  expect(await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    const atom = block.querySelector('[data-field="atom"]'), citation = block.querySelector('a.footnote-ref');
    return !!atom && !!citation && !atom.contains(citation)
      && !!(atom.compareDocumentPosition(citation!) & Node.DOCUMENT_POSITION_FOLLOWING);
  })).toBe(true);
  await caret(page, 'after');
  await page.keyboard.press('Backspace');
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('[data-field="atom"]').length)).toBe(1);
  expect((await saved(page)).failures).toEqual([]);
  expect(await fieldCount(page)).toBe(2);
});

// Issue #1886, second review on main: an edit over a selected atom the browser makes whatever a script does (a spelling
// correction, which cannot be cancelled) is left to the browser, not made by script as well.
test('a replacement that cannot be cancelled over a selected atom is left to the browser', async ({ page }) => {
  await open(page, fields[0].xml);
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const range = document.createRange();
    range.selectNode(block.querySelector('[data-field]')!);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    block.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertReplacementText', data: 'word', cancelable: false, bubbles: true }));
  });
  expect(await page.evaluate(() => (window as any).block().querySelectorAll('[data-field]').length)).toBeGreaterThan(0);
  expect(await page.evaluate(() => (window as any).block().textContent)).not.toContain('word');
});

// Issue #1886, review on main of #1902: a link built around an atom is the atom's box only when it holds nothing else.
// With a picture before the atom in the link (or another field that shows nothing, which text alone cannot tell),
// Backspace after the link takes the atom, not the whole link.
test('Backspace after a link around an atom that also holds a picture takes only the atom', async ({ page }) => {
  await open(page, linkedIf);
  await page.evaluate(() => {
    const link = (window as any).block().querySelector('a[href]')!;
    const img = document.createElement('img');
    img.src = 'data:,';
    link.insertBefore(img, link.firstChild);
  });
  await caret(page, 'after');
  await page.keyboard.press('Backspace');
  expect(await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    return [block.querySelectorAll('img').length, block.querySelectorAll('[data-field="atom"]').length];
  })).toEqual([1, 0]);
});
