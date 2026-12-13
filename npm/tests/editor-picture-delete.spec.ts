import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';
import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, R_NS, W_NS } from './docx-zip.js';

// Issue #1906: a picture takes no offset in the text the editor commits, so a commit that diffed only the text saw no
// change when Backspace or Delete took a picture, and a paragraph whose only content was a picture was rewritten whole
// when text was typed beside it. These tests read the saved document, not the page.

const PICTURE = Array.from(fs.readFileSync(path.join(
  path.dirname(fileURLToPath(import.meta.url)), '..', '..', 'TestFiles', 'img.png')));

/** How the paragraph is built besides its pictures: the first picture as VML (`w:pict`), each picture a link to its own
 *  page, the paragraph a list item, the pictures floating, or only the first, placed on the page; the first picture
 *  inserted before the author's tracking, so it is no part of their insertion; and, for the pictures in the order they
 *  are inserted (the last offset first), their widths in points, text alternative and title; the session bridge
 *  methods the host leaves out; and the one picture in a run with the text on both sides of it. */
interface Shape {
  vmlFirst?: boolean; linked?: boolean; list?: boolean; floating?: boolean; placedFirst?: boolean; untrackedFirst?: boolean;
  splitByDeletedBreak?: { theirs: boolean }; inTextRun?: boolean;
  widths?: readonly number[]; altText?: string; titles?: readonly string[]; bridgeWithout?: readonly string[];
  next?: string;
  /** The paragraph's content as raw XML, written with `pictureDocx`, for a shape the session does not build. */
  body?: string;
}

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

/** A 20pt DrawingML picture of the test image, named `Picture ${id}`, described `Logo`. */
const drawingRun = (id: number) => `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">
  <wp:extent cx="254000" cy="254000"/><wp:docPr id="${id}" name="Picture ${id}" descr="Logo"/><a:graphic><a:graphicData uri="${PIC_NS}">
  <pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="img.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>
  <a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>
  <a:ext cx="254000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>
  </a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

/** A package of one paragraph `body` showing the test image, with an external link relationship `link${k}` to each of
 *  `links`. The session refuses VML in raw XML, and links its own pictures to nothing, so such packages are written here. */
function pictureDocx(body: string, links: string[] = []): Uint8Array {
  return storedZip([
    { name: '[Content_Types].xml', data: xml(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      </Types>`) },
    { name: '_rels/.rels', data: xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="office" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`) },
    { name: 'word/_rels/document.xml.rels', data: xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="picture" Type="${R_NS}/image" Target="media/img.png"/>${links.map((target, k) =>
        `<Relationship Id="link${k}" Type="${R_NS}/hyperlink" Target="${target}" TargetMode="External"/>`).join('')}
      </Relationships>`) },
    { name: 'word/media/img.png', data: Buffer.from(PICTURE) },
    { name: 'word/document.xml', data: xml(`<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}"
      xmlns:pic="${PIC_NS}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
      <w:body><w:p>${body}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`) },
  ]);
}

const textRun = (t: string) => t ? `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>` : '';

/** A paragraph `text` with a DrawingML picture (`Picture 1`) at `at`, in one run with the text on both sides of it, as a
 *  generated document can write one. */
function pictureInTextRunDocx(text: string, at: number): Uint8Array {
  const t = (part: string) => `<w:t xml:space="preserve">${part}</w:t>`;
  const drawing = drawingRun(1).slice('<w:r>'.length, -'</w:r>'.length);
  return pictureDocx(`<w:r>${t(text.slice(0, at))}${drawing}${t(text.slice(at))}</w:r>`);
}

/**
 * A paragraph `text` with a VML picture (`w:pict`, titled `VML`, as Word 2003 wrote one) at the first offset of
 * `pictures` and a DrawingML one (`Picture 2`) at the second, both showing the same image.
 */
function vmlThenDrawingDocx(text: string, [first, second]: number[]): Uint8Array {
  const vml = '<w:r><w:pict><v:shape id="_x0000_i1099" type="#_x0000_t75" style="width:20pt;height:20pt">'
    + '<v:imagedata r:id="picture" o:title="VML"/></v:shape></w:pict></w:r>';
  return pictureDocx(textRun(text.slice(0, first)) + vml + textRun(text.slice(first, second)) + drawingRun(2)
    + textRun(text.slice(second)));
}

/** A paragraph `text` with, at the offsets of `pictures`, a DrawingML picture each, alike, each a link to its own page. */
function linkedPicturesDocx(text: string, pictures: number[]): Uint8Array {
  let body = '';
  let from = 0;
  for (const [k, at] of pictures.entries()) {
    body += textRun(text.slice(from, at)) + `<w:hyperlink r:id="link${k}">${drawingRun(k + 1)}</w:hyperlink>`;
    from = at;
  }
  return pictureDocx(body + textRun(text.slice(from)), pictures.map((_, k) => `https://example.com/page${k + 1}`));
}

/** A paragraph of two pictures alike, `Picture 1` and `Picture 2`, with a page break between them deleted under tracking:
 *  the page view shows them on two pages, the paragraph split between them, and the session holds both at offset 0. The
 *  first is in another author's tracked insertion when it is `theirs`. */
function splitByDeletedBreakDocx(theirs: boolean): Uint8Array {
  const first = theirs ? `<w:ins w:id="1" w:author="A. Counsel" w:date="2026-01-01T00:00:00Z">${drawingRun(1)}</w:ins>` : drawingRun(1);
  const deletedBreak = '<w:del w:id="2" w:author="A. Counsel" w:date="2026-01-01T00:00:00Z"><w:r><w:br w:type="page"/></w:r></w:del>';
  return pictureDocx(first + deletedBreak + drawingRun(2));
}

/**
 * Opens `DocxEditor` over one paragraph `text` with a picture inserted at each offset of `pictures` (named `Picture 1`,
 * `Picture 2`, … in the order they stand), by `author` under tracking when one is given.
 */
async function openWithPictures(page: Page, text: string, pictures: number[],
  options: Record<string, unknown> = {}, author?: string, shape: Shape = {}) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const fixture = shape.body ? Array.from(pictureDocx(shape.body))
    : shape.vmlFirst ? Array.from(vmlThenDrawingDocx(text, pictures))
    : shape.linked ? Array.from(linkedPicturesDocx(text, pictures))
    : shape.inTextRun ? Array.from(pictureInTextRunDocx(text, pictures[0]))
    : shape.splitByDeletedBreak ? Array.from(splitByDeletedBreakDocx(shape.splitByDeletedBreak.theirs)) : null;
  await page.evaluate(({ text, pictures, png, options, author, shape, fixture }) => {
    const w = window as any;
    const D = w.Docxodus;
    const build = () => {
    const blank = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const paragraph = (session: any) => Object.keys(session.project().anchorIndex).find((id) => /^(p|li):/.test(id))!;
    if (!blank.replaceText(paragraph(blank), text).success) throw new Error('replaceText');
    if (shape.list && !blank.applyListFormat(paragraph(blank), 'decimal').success) throw new Error('list');
    // Last offset first, so the earlier offsets still hold.
    const order = [...pictures].sort((a, b) => b - a);
    const insert = (s: any, k: number, at: number) => {
      // Placed on the page, a floating picture is one the page view moves out of its paragraph.
      const placed = shape.placedFirst && k === order.length - 1 ? { placement: 'floating', floatingLayout: {
        horizontalRelativeFrom: 'page', horizontalOffsetEmu: 3657600, verticalRelativeFrom: 'page', verticalOffsetEmu: 2743200,
        wrapMode: 'none' } } : {};
      const placement = shape.floating ? { placement: 'floating' } : placed;
      const width = shape.widths?.[k] ?? 20;
      const about = { ...(shape.altText ? { altText: shape.altText } : {}), ...(shape.titles ? { title: shape.titles[k] } : {}) };
      if (!s.insertImage(paragraph(s), at, new Uint8Array(png), { widthPoints: width, heightPoints: width, ...placement, ...about }).success) {
        throw new Error('insertImage');
      }
    };
    if (shape.untrackedFirst) insert(blank, 0, order[0]);
    const s = author
      ? D.openTypedSession(blank.save(), JSON.stringify({ trackedChanges: 'render_inline', revisionAuthor: author }))
      : blank;
    for (const [k, at] of order.entries()) if (!(shape.untrackedFirst && k === 0)) insert(s, k, at);
    if (shape.next && !s.insertParagraph(paragraph(s), 'after', shape.next).success) throw new Error('insertParagraph');
    const bytes = s.save();
    s.close();
    if (s !== blank) blank.close();
    return bytes;
    };
    const bytes = fixture ? new Uint8Array(fixture) : build();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    // How many pictures the page shows when the editor reports a failure: it has put the paragraph back by then.
    w.shownWhenTold = [];
    const bridge = Object.create(D.DocxSessionBridge);
    for (const name of shape.bridgeWithout ?? []) bridge[name] = undefined;
    const exports = Object.create(D);
    exports.DocxSessionBridge = bridge;
    w.editor = D.DocxEditor.open(container, bytes, exports, {
      onEditFailed: (e: unknown) => {
        w.failures.push(e);
        w.shownWhenTold.push(container.querySelectorAll('[data-anchor] img:not(del img)').length);
      },
      ...options,
    });
    w.container = container;
    w.block = () => container.querySelector('[data-anchor][contenteditable="true"]');
  }, { text, pictures, png: PICTURE, options, author, shape, fixture });
}

/**
 * After the edit commits: the saved paragraph's text with each picture where it stands, as `[name]`, or `[-name]` inside
 * a tracked deletion; its XML; and the edit failures the editor reported.
 */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const s = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(s.project().anchorIndex).find((a) => /^(p|li):/.test(a))!;
      const xml: string = s.raw.getXml(id);
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
      const deleted = (node: Node | null): boolean =>
        node instanceof Element && ((node.namespaceURI === W && node.localName === 'del') || deleted(node.parentNode));
      const content = Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('*'))
        .map((e) => e.namespaceURI === W && e.localName === 't' ? e.textContent
          : e.namespaceURI === WP && e.localName === 'docPr' ? `[${deleted(e) ? '-' : ''}${e.getAttribute('name')}]`
          : e.localName === 'imagedata' ? `[${deleted(e) ? '-' : ''}${e.getAttributeNS('urn:schemas-microsoft-com:office:office', 'title')}]` : '')
        .join('');
      return { content, xml, failures: w.failures as unknown[] };
    } finally { s.close(); }
  });
}

/** Puts the caret just before (`before`) or after (`after`) the `index`th picture of the block still shown live. */
const caretBeside = (page: Page, index: number, side: 'before' | 'after') => page.evaluate(({ index, side }) => {
  const block: HTMLElement = (window as any).block();
  block.focus();
  const picture = Array.from(block.querySelectorAll('img')).filter((img) => !img.closest('del'))[index];
  const at = Array.prototype.indexOf.call(picture.parentNode!.childNodes, picture) + (side === 'after' ? 1 : 0);
  window.getSelection()!.collapse(picture.parentNode, at);
}, { index, side });

const shownPictures = (page: Page) => page.locator('[data-anchor] img:not(del img)');

for (const [key, side] of [['Backspace', 'after'], ['Delete', 'before']] as const) {
  test(`${key} ${side} a picture removes it from the saved document too`, async ({ page }) => {
    await openWithPictures(page, 'Lead  tail', [5]);
    await caretBeside(page, 0, side);
    await page.keyboard.press(key);

    expect(await saved(page)).toMatchObject({ content: 'Lead  tail', failures: [] });
    await expect(shownPictures(page)).toHaveCount(0);
  });
}

test('the picture removed is the one the key took, of two side by side', async ({ page }) => {
  await openWithPictures(page, 'Lead  tail', [5, 5]);
  await caretBeside(page, 1, 'after');
  await page.keyboard.press('Backspace');

  expect(await saved(page)).toMatchObject({ content: 'Lead [Picture 1] tail', failures: [] });
  await expect(shownPictures(page)).toHaveAttribute('alt', 'Picture 1');
});

test('a picture removed and text typed in one edit are both saved, and one undo brings both back', async ({ page }) => {
  await openWithPictures(page, 'Lead  tail', [5]);
  await caretBeside(page, 0, 'after');
  await page.keyboard.press('Backspace');
  await page.keyboard.type('x');

  expect(await saved(page)).toMatchObject({ content: 'Lead x tail', failures: [] });

  await page.evaluate(() => (window as any).editor.undo());
  expect((await saved(page)).content).toBe('Lead [Picture 1] tail');
  await expect(shownPictures(page)).toHaveCount(1);
});

test('under tracking, a removed picture is saved as a tracked deletion, also beside one deleted before', async ({ page }) => {
  await openWithPictures(page, 'Lead  tail', [5, 5], { trackedChanges: 1 /* RenderInline */, revisionAuthor: 'Reviewer' });
  await caretBeside(page, 1, 'after');
  await page.keyboard.press('Backspace');

  const first = await saved(page);
  expect(first).toMatchObject({ content: 'Lead [Picture 1][-Picture 2] tail', failures: [] });
  expect(first.xml).toMatch(/<w:del\b[^>]*w:author="Reviewer"/);

  await caretBeside(page, 0, 'after');
  await page.keyboard.press('Backspace');
  expect(await saved(page)).toMatchObject({ content: 'Lead [-Picture 1][-Picture 2] tail', failures: [] });
});

test('a picture whose element is swapped for a copy of itself during an edit is not removed', async ({ page }) => {
  // Chromium does this to a field atom's element (issue #1887); a picture is told by what it is, as a field is.
  await openWithPictures(page, 'Lead  tail', [5]);
  await caretBeside(page, 0, 'after');
  await page.evaluate(() => { const picture = (window as any).block().querySelector('img'); picture.replaceWith(picture.cloneNode(true)); });

  expect(await saved(page)).toMatchObject({ content: 'Lead [Picture 1] tail', failures: [] });
  await expect(shownPictures(page)).toHaveCount(1);
});

test('a picture the session will not remove stays, on the page and in the document, and the editor says why', async ({ page }) => {
  // Under tracking the session does not remove a picture another author inserted.
  await openWithPictures(page, 'Lead  tail', [5], { trackedChanges: 1 /* RenderInline */, revisionAuthor: 'Reviewer' }, 'A. Counsel');
  await caretBeside(page, 0, 'after');
  await page.keyboard.press('Backspace');

  const doc = await saved(page);
  expect(doc.content).toBe('Lead [Picture 1] tail');
  expect(doc.failures).toEqual([expect.objectContaining({ message: expect.stringContaining("another author's tracked insertion") })]);
  await expect(shownPictures(page)).toHaveCount(1);
  // The host is told once the paragraph shows the picture again.
  expect(await page.evaluate(() => (window as any).shownWhenTold)).toEqual([1]);
});

// Review of issue #1906: of two pictures side by side, one inside another author's tracked insertion, the session refuses
// to remove that one. Alike, the page cannot tell which of them a key took, so neither goes; told apart by their size, the
// other one is removed.
for (const [alike, take] of [[true, 'theirs'], [false, 'theirs'], [false, 'ours']] as const) {
  test(`of two pictures${alike ? ' alike' : ''}, one inserted by another author, Backspace after ${take} ${take === 'theirs' ? 'keeps both' : 'removes ours'}`, async ({ page }) => {
    await openWithPictures(page, 'Lead  tail', [5, 5], { trackedChanges: 1 /* RenderInline */, revisionAuthor: 'Reviewer' },
      'A. Counsel', { untrackedFirst: true, altText: 'Logo', widths: alike ? [20, 20] : [20, 40] });
    const before = (await saved(page)).content;
    const index = await page.evaluate((theirs) => Array.from(((window as any).block() as HTMLElement).querySelectorAll('img'))
      .filter((img) => !img.closest('del')).findIndex((img) => !!img.closest('ins') === theirs), take === 'theirs');
    await caretBeside(page, index, 'after');
    await page.keyboard.press('Backspace');

    const doc = await saved(page);
    if (take === 'theirs') {
      expect(doc.content).toBe(before);
      expect(doc.failures).toEqual([expect.objectContaining(alike ? { code: 'image_not_found' }
        : { message: expect.stringContaining("another author's tracked insertion") })]);
    } else {
      // Ours is Picture 1, inserted first; tracked, its removal is a deletion.
      expect(doc.content).toBe(before.replace('[Picture 1]', '[-Picture 1]'));
      expect(doc.failures).toEqual([]);
    }
  });
}

for (const side of ['before', 'after'] as const) {
  test(`text typed ${side} the only picture of a paragraph is saved ${side} it, not over it`, async ({ page }) => {
    await openWithPictures(page, '', [0]);
    await caretBeside(page, 0, side);
    await page.keyboard.type('Caption');

    expect(await saved(page)).toMatchObject({ content: side === 'after' ? '[Picture 1]Caption' : 'Caption[Picture 1]', failures: [] });
    await expect(shownPictures(page)).toHaveCount(1);
  });
}

// Review of issue #1906: the session lists a paragraph's DrawingML pictures before its VML ones, which is not their
// order in the paragraph, so a picture is told by what the paragraph shows once it is removed, not by its place.
for (const index of [0, 1]) {
  test(`of a VML picture and a DrawingML one side by side, the one the key took is removed (${index ? 'DrawingML' : 'VML'})`, async ({ page }) => {
    await openWithPictures(page, 'Lead  tail', [5, 5], {}, undefined, { vmlFirst: true });
    expect((await saved(page)).content).toBe('Lead [VML][Picture 2] tail');
    await caretBeside(page, index, 'after');
    await page.keyboard.press('Backspace');

    expect(await saved(page)).toMatchObject({ content: index ? 'Lead [VML] tail' : 'Lead [Picture 2] tail', failures: [] });
  });
}

// Control for the review of issue #1906: pictures alike with text between them are each told by where they stand.
for (const index of [0, 1]) {
  test(`of two pictures alike with text between them, Backspace removes the ${index ? 'second' : 'first'}`, async ({ page }) => {
    await openWithPictures(page, 'Lead  mid  tail', [5, 10], {}, undefined, { altText: 'Logo' });
    await caretBeside(page, index, 'after');
    await page.keyboard.press('Backspace');

    // Picture 1, at the last offset, is inserted first.
    expect(await saved(page)).toMatchObject({ content: index ? 'Lead [Picture 2] mid  tail' : 'Lead  mid [Picture 1] tail', failures: [] });
  });
}

// A list item is re-baselined after a commit, not rendered again, so where its pictures sit on the page can differ from
// the session after an edit that moved text past one. A picture removed then is not one the session puts elsewhere, even
// when the two look alike (review of issue #1906): the page shows `a[2]b[1]c` and the session holds `ab[2]c[1]`, so the
// session's picture at the page's second picture's offset is Picture 2. (Picture 1, at the last offset, is inserted first.)
for (const altText of [undefined, 'Logo']) {
  test(`a picture the session holds elsewhere than the page shows it is not taken for another${altText ? ' alike' : ''}`, async ({ page }) => {
  await openWithPictures(page, 'ac', [1, 2], {}, undefined, { list: true, altText });
  await caretBeside(page, 0, 'after');
  await page.keyboard.type('b');
  await page.keyboard.press('Delete');
  await caretBeside(page, 1, 'after');
  await page.keyboard.type('c');
  const drifted = (await saved(page)).content;
  await caretBeside(page, 1, 'after');
  await page.keyboard.press('Backspace');

  const doc = await saved(page);
  // Either the picture the key took, Picture 1, is the one gone, or the edit is refused: never the other picture.
  expect(doc.content).not.toBe(drifted.replace('[Picture 2]', ''));
  if (doc.failures.length) expect(doc.content).toBe(drifted);
  else expect(doc.content).toBe(drifted.replace('[Picture 1]', ''));
  });
}

// A paragraph showing only a floating picture renders a placeholder space the session does not hold.
test('text typed after the placeholder of a paragraph showing only a floating picture is saved, with the picture', async ({ page }) => {
  await openWithPictures(page, '', [0], {}, undefined, { floating: true });
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    window.getSelection()!.selectAllChildren(block);
    window.getSelection()!.collapseToEnd();
  });
  await page.keyboard.type('Cap');

  const doc = await saved(page);
  expect(doc.failures).toEqual([]);
  expect(doc.content).toMatch(/^(Cap\[Picture 1\]|\[Picture 1\]Cap)$/);
});

// A refused removal is reported once the edit is rolled back, so the host never sees the pictures removed before it.
test('when one of two pictures removed in one edit is refused, the host is told once neither is removed', async ({ page }) => {
  await openWithPictures(page, 'Lead  tail', [5], { trackedChanges: 1 /* RenderInline */, revisionAuthor: 'Reviewer' });
  // A second picture beside the first, inserted under tracking by another author, which the session will not remove.
  await page.evaluate(({ png }) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(w.editor.save(), JSON.stringify({ trackedChanges: 'render_inline', revisionAuthor: 'A. Counsel' }));
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    if (!s.insertImage(anchor, 5, new Uint8Array(png), { widthPoints: 20, heightPoints: 20 }).success) throw new Error('insertImage');
    const bytes = s.save();
    s.close();
    w.editor.close();
    w.container.remove();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.seen = [];
    w.editor = D.DocxEditor.open(container, bytes, D, {
      trackedChanges: 1, revisionAuthor: 'Reviewer',
      onEditFailed: (e: unknown) => {
        const check = D.openTypedSession(w.editor.save());
        try { w.seen.push({ failure: e, revisions: check.listRevisions().length }); } finally { check.close(); }
      },
    });
    w.block = () => container.querySelector('[data-anchor][contenteditable="true"]');
  }, { png: PICTURE });
  const before = await page.evaluate(() => { const w = window as any; const s = w.Docxodus.openTypedSession(w.editor.save()); try { return s.listRevisions().length; } finally { s.close(); } });
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const pictures = Array.from(block.querySelectorAll('img'));
    const range = document.createRange();
    range.setStartBefore(pictures[0]);
    range.setEndAfter(pictures[pictures.length - 1]);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.press('Delete');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());

  const seen = await page.evaluate(() => (window as any).seen);
  expect(seen).toEqual([{ failure: expect.objectContaining({ message: expect.stringContaining("another author's tracked insertion") }), revisions: before }]);
  await expect(shownPictures(page)).toHaveCount(2);
});

/** Each picture of the saved paragraph, in order, as `name width`: its width in points, from its extent. */
async function savedPictures(page: Page) {
  const { xml } = await saved(page);
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  return page.evaluate(({ xml, WP }) => Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS(WP, 'docPr'))
    .map((docPr) => `${docPr.getAttribute('name')} ${Number(docPr.parentElement!.getElementsByTagNameNS(WP, 'extent')[0].getAttribute('cx')) / 12700}`),
  { xml, WP });
}

// Review of issue #1906: pictures of one image and one text alternative are told apart by their size, and two the page
// cannot tell apart are told by what the session says of them, or not at all.
for (const index of [0, 1]) {
  test(`of two pictures of one image and text alternative side by side, the one the key took is removed, told by its size (${index ? 'second' : 'first'})`, async ({ page }) => {
    await openWithPictures(page, 'Lead  tail', [5, 5], {}, undefined, { altText: 'Logo', widths: [20, 40] });
    const before = await savedPictures(page);
    expect(before.map((picture) => picture.split(' ').pop()).sort()).toEqual(['20', '40']);
    await caretBeside(page, index, 'after');
    await page.keyboard.press('Backspace');

    expect(await savedPictures(page)).toEqual([before[1 - index]]);
    expect((await saved(page)).failures).toEqual([]);
  });
}

// Pictures the page shows alike can differ in the document, in ways the session need not describe (a link around one, a
// crop): of two such, which one an edit took is not guessed. An edit that takes both guesses nothing.
for (const [differ, shape] of [
  ['their titles', { altText: 'Logo', titles: ['First', 'Second'] }],
  ['the pages they link to', { linked: true }],
  ['nothing', { altText: 'Logo' }],
] as const) {
  test(`of two pictures the page shows alike, differing in ${differ}, the one Backspace took is refused, and both stay`, async ({ page }) => {
    await openWithPictures(page, 'Lead  tail', [5, 5], {}, undefined, shape);
    const before = await saved(page);
    expect(before.content).toBe('Lead [Picture 1][Picture 2] tail');
    await caretBeside(page, 1, 'after');
    await page.keyboard.press('Backspace');

    const doc = await saved(page);
    expect(doc.failures).toEqual([expect.objectContaining({ code: 'image_not_found' })]);
    expect(doc.xml).toBe(before.xml);
    await expect(shownPictures(page)).toHaveCount(2);
  });
}

test('of two pictures the page shows alike, both removed in one edit go', async ({ page }) => {
  await openWithPictures(page, 'Lead  tail', [5, 5], {}, undefined, { linked: true });
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const pictures = block.querySelectorAll('img');
    const range = document.createRange();
    range.setStartBefore(pictures[0]);
    range.setEndAfter(pictures[1]);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.press('Delete');

  expect(await saved(page)).toMatchObject({ content: 'Lead  tail', failures: [] });
});

// Review of issue #1906: a paragraph showing only pictures aligns the last of them, so the one an edit leaves is styled
// otherwise than it was on the page, and is still the same picture.
for (const index of [0, 1]) {
  test(`of two pictures in a paragraph with no text, Backspace removes the one it took (${index ? 'second' : 'first'})`, async ({ page }) => {
    await openWithPictures(page, '', [0, 0], {}, undefined, { widths: [20, 40] });
    const before = await savedPictures(page);
    await caretBeside(page, index, 'after');
    await page.keyboard.press('Backspace');

    expect(await savedPictures(page)).toEqual([before[1 - index]]);
    expect((await saved(page)).failures).toEqual([]);
  });
}

// Review of issue #1906: a picture dropped elsewhere is a copy the session never receives, while its removal from where
// it was is saved, so a picture is not dragged, alone or in a selection. Text is.
test('a drag of a picture, or of a selection holding one, is not started; one of text beside it is', async ({ page }) => {
  await openWithPictures(page, 'Lead  tail', [5]);
  const prevented = await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    const drag = (target: Element) => {
      const event = new DragEvent('dragstart', { bubbles: true, cancelable: true, dataTransfer: new DataTransfer() });
      target.dispatchEvent(event);
      return event.defaultPrevented;
    };
    const select = (from: Text, start: number, to: Text, end: number) => {
      const range = document.createRange();
      range.setStart(from, start);
      range.setEnd(to, end);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    };
    const text = (holding: string) => document.createTreeWalker(block, NodeFilter.SHOW_TEXT,
      { acceptNode: (node) => node.textContent!.includes(holding) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP }).nextNode() as Text;
    const [lead, tail] = [text('Lead'), text('tail')];
    window.getSelection()!.removeAllRanges();
    const alone = drag(block.querySelector('img')!);
    select(lead, 0, tail, 3);
    const across = drag(lead.parentElement!);
    select(lead, 0, lead, 4);
    const beside = drag(lead.parentElement!);
    return { alone, across, beside };
  });
  expect(prevented).toEqual({ alone: true, across: true, beside: false });
});

// A link is dragged by itself, as the HTML of all it holds: one holding a picture is not dragged either.
test('a drag of a link holding a picture is not started; one of text beside it is', async ({ page }) => {
  await openWithPictures(page, 'Lead  tail', [5], {}, undefined, { linked: true });
  const prevented = await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    const drag = (target: Element) => {
      const event = new DragEvent('dragstart', { bubbles: true, cancelable: true, dataTransfer: new DataTransfer() });
      target.dispatchEvent(event);
      return event.defaultPrevented;
    };
    window.getSelection()!.collapse(block, 0);
    const lead = document.createTreeWalker(block, NodeFilter.SHOW_TEXT,
      { acceptNode: (node) => node.textContent!.includes('Lead') ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP }).nextNode()!;
    return { link: drag(block.querySelector('a[href]')!), beside: drag(lead.parentElement!) };
  });
  expect(prevented).toEqual({ link: true, beside: false });
});

// Review of issue #1906: telling which picture the key took tries each in an undo step of its own and undoes it, so a host
// bridge that cannot undo a step (no rollback or commit) would keep every picture tried. Such an edit is refused.
for (const missing of ['RollbackTransaction', 'CommitTransaction']) {
  test(`with no ${missing} in the host's bridge, Backspace after one of two pictures alike keeps both and is reported`, async ({ page }) => {
    await openWithPictures(page, 'Lead  tail', [5, 5], {}, undefined, { bridgeWithout: [missing] });
    await caretBeside(page, 0, 'after');
    await page.keyboard.press('Backspace');

    expect(await saved(page)).toMatchObject({ content: 'Lead [Picture 1][Picture 2] tail',
      failures: [expect.objectContaining({ code: 'image_not_found' })] });
  });
}

// Review of issue #1906: the page view moves a floating picture placed on the page out of its paragraph, into the page.
// A paragraph drawn again alone after an edit would also draw the picture in it, so the page shows it once.
const drawnPictures = (page: Page) => page.evaluate(() => (window as any).container.querySelectorAll('img').length);

for (const text of ['', 'ab']) {
  test(`in page view, text typed in a paragraph ${text ? 'holding text and' : 'showing only'} a picture placed on the page is saved with the picture, drawn once`, async ({ page }) => {
    await openWithPictures(page, text, [0], { paginated: true }, undefined, { placedFirst: true });
    await page.locator('[data-anchor][contenteditable="true"]').first().click();
    await page.keyboard.press('End');
    await page.keyboard.type('Cap');

    const doc = await saved(page);
    expect(doc.failures).toEqual([]);
    expect(doc.content).toMatch(text ? /^\[Picture 1\]abCap$/ : /^(Cap\[Picture 1\]|\[Picture 1\]Cap)$/);
    expect(await drawnPictures(page)).toBe(1);
  });
}

test('in page view, Enter and Backspace in a paragraph with a picture placed on the page draw the picture once', async ({ page }) => {
  await openWithPictures(page, 'abcd', [0], { paginated: true }, undefined, { placedFirst: true });
  await page.locator('[data-anchor][contenteditable="true"]').first().click();
  await page.keyboard.press('End');
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('Enter');
  expect(await drawnPictures(page)).toBe(1);
  await page.keyboard.press('Backspace');
  expect(await drawnPictures(page)).toBe(1);

  // The join puts a space between `ab` and `cd`, as it does with no picture (`MergeParagraphs`).
  expect(await saved(page)).toMatchObject({ content: '[Picture 1]ab cd', failures: [] });
});

// Replacements made from a find bar (`focus: false`) leave the keyboard there, also when the page is redrawn with the
// paragraph, and each goes on in the paragraph redrawn.
test('in page view, replacing all from the find bar in a paragraph with a picture placed on the page keeps the find bar focused', async ({ page }) => {
  await openWithPictures(page, 'ab cd cd', [0], { paginated: true }, undefined, { placedFirst: true });
  const done = await page.evaluate(() => {
    const w = window as any;
    const bar = document.body.appendChild(document.createElement('input'));
    bar.focus();
    const replaced = w.editor.replaceAll('cd', 'XY', { focus: false });
    return { replaced, focused: document.activeElement === bar };
  });
  expect(done).toEqual({ replaced: 2, focused: true });
  expect(await drawnPictures(page)).toBe(1);
  expect(await saved(page)).toMatchObject({ content: '[Picture 1]ab XY XY', failures: [] });
});

/** The text of each saved paragraph, in order, joined by `|`. */
const savedParagraphs = (page: Page) => page.evaluate(() => {
  const w = window as any;
  const s = w.Docxodus.openTypedSession(w.editor.save());
  try {
    return Object.keys(s.project().anchorIndex).filter((id) => /^(p|li):/.test(id)).map((id) =>
      Array.from(new DOMParser().parseFromString(s.raw.getXml(id), 'application/xml').getElementsByTagNameNS(
        'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 't')).map((t) => t.textContent).join('')).join('|');
  } finally { s.close(); }
});

// Review of issue #1906: in page view, a replacement in a paragraph whose picture the page placed outside it redraws
// the page, as one in a paragraph split over pages does, which rebuilds every paragraph shown.
test('in page view, replacing all from the find bar reaches a paragraph after one with a picture placed on the page', async ({ page }) => {
  await openWithPictures(page, 'ab cd', [0], { paginated: true }, undefined, { placedFirst: true, next: 'cd ef' });
  const replaced = await page.evaluate(() => {
    const bar = document.body.appendChild(document.createElement('input'));
    bar.focus();
    return (window as any).editor.replaceAll('cd', 'XY', { focus: false });
  });
  expect(replaced).toBe(2);
  expect(await savedParagraphs(page)).toBe('ab XY|XY ef');
});

test('in page view, a replacement in a paragraph with a picture placed on the page keeps text still being typed in the next', async ({ page }) => {
  await openWithPictures(page, 'ab cd', [0], { paginated: true }, undefined, { placedFirst: true, next: 'cd ef' });
  await page.evaluate(() => {
    const next: HTMLElement = Array.from((window as any).container.querySelectorAll('[data-anchor][contenteditable="true"]') as NodeListOf<HTMLElement>)
      .find((block) => block.textContent === 'cd ef')!;
    next.focus();
    const walker = document.createTreeWalker(next, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    while (walker.nextNode()) last = walker.currentNode as Text;
    window.getSelection()!.collapse(last!, last!.length);
  });
  await page.keyboard.type('Z');
  const replaced = await page.evaluate(() => {
    const w = window as any;
    const first = w.editor.find('cd').find((m: any) => m.block.textContent.startsWith('ab'));
    return w.editor.replaceMatch(first, 'XY', { focus: false });
  });
  expect(replaced).toBe(true);
  expect(await savedParagraphs(page)).toBe('ab XY|cd efZ');
});

test('in page view, Backspace takes an inline picture beside one placed on the page, which stays', async ({ page }) => {
  // The picture at the second offset is inserted first, so it is Picture 1.
  await openWithPictures(page, 'ab', [0, 1], { paginated: true }, undefined, { placedFirst: true });
  expect((await saved(page)).content).toBe('[Picture 2]a[Picture 1]b');
  await caretBeside(page, 0, 'after');
  await page.keyboard.press('Backspace');

  expect(await saved(page)).toMatchObject({ content: '[Picture 2]ab', failures: [] });
});

// Review of issue #1906: in page view a paragraph split over pages shows its head on one page and the rest on the next,
// where the session renders it whole. A picture taken from the head is the one whose removal leaves the head as the page
// shows it and the rest of the paragraph as it was: one on the next page, alike and at the same offset, is not it. A page
// break deleted under tracking still splits the paragraph, and counts no offset, so the pictures beside it share one.
for (const theirs of [true, false]) {
  test(`in page view, Backspace after ${theirs ? 'another author\'s' : 'a'} picture in a split paragraph's head takes only that picture`, async ({ page }) => {
    await openWithPictures(page, '', [0, 0], { paginated: true, trackedChanges: 1 /* RenderInline */, revisionAuthor: 'Reviewer' },
      undefined, { splitByDeletedBreak: { theirs } });
    expect(await page.evaluate(() => {
      const head: HTMLElement = (window as any).block();
      return [head.dataset.docxSplitParagraph, head.querySelectorAll('img').length];
    })).toEqual(['true', 1]);
    await caretBeside(page, 0, 'after');
    await page.keyboard.press('Backspace');

    const doc = await saved(page);
    if (theirs) {
      expect(doc.content).toBe('[Picture 1][Picture 2]');
      expect(doc.failures).toEqual([expect.objectContaining({ message: expect.stringContaining("another author's tracked insertion") })]);
    } else {
      expect(doc).toMatchObject({ content: '[-Picture 1][Picture 2]', failures: [] });
    }
  });
}

// Review of issue #1906: a refusal of the text of an edit that also took a picture is reported once both are undone and
// the paragraph shows the picture again, also when the text is several spans, as either side of a field is. In page view
// a page-number field is a field marker; the session takes no picture from a paragraph holding a complex field, so this
// one is simple.
for (const spans of [1, 2]) {
  test(`a refused edit of ${spans} span${spans > 1 ? 's' : ''} that took a picture is reported once the picture is back`, async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
    await page.evaluate(({ png, spans }) => {
      const w = window as any;
      const D = w.Docxodus;
      const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
      const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
      const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
      const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
      const field = `<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>`;
      if (!s.raw.replaceXml(anchor, `${start}${run('Lead ')}${field}${run(' tail')}</w:p>`).success) throw new Error('replaceXml');
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
      const inserted = s.insertImage(id, 0, new Uint8Array(png), { widthPoints: 20, heightPoints: 20 });
      if (!inserted.success) throw new Error(JSON.stringify(inserted));
      const bytes = s.save();
      s.close();
      // The session refuses the last span of the text, as it would text it cannot place; an earlier one it takes.
      const bridge = Object.create(D.DocxSessionBridge);
      let spansTold = 0;
      bridge.ReplaceTextAtSpan = (...args: unknown[]) => ++spansTold < spans ? D.DocxSessionBridge.ReplaceTextAtSpan(...args)
        : JSON.stringify({ success: false, error: { code: 'refused_for_test', message: 'Refused for the test' } });
      const exports = Object.create(D);
      exports.DocxSessionBridge = bridge;
      const container = document.createElement('div');
      document.body.appendChild(container);
      w.seen = [];
      w.editor = D.DocxEditor.open(container, bytes, exports, {
        paginated: true,
        onEditFailed: (e: { code?: string }) => {
          const check = D.openTypedSession(w.editor.save());
          try {
            const xml: string = check.raw.getXml(Object.keys(check.project().anchorIndex).find((a) => a.startsWith('p:'))!);
            const text = Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS(
              'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 't')).map((t) => t.textContent).join('');
            w.seen.push({ code: e.code, pictures: check.listImages().length, text,
              shown: container.querySelectorAll('[data-anchor] img').length });
          } finally { check.close(); }
        },
      });
      w.block = () => container.querySelector('[data-anchor][contenteditable="true"]');
    }, { png: PICTURE, spans });
    await caretBeside(page, 0, 'after');
    await page.keyboard.press('Backspace');
    await page.keyboard.type('x');
    if (spans > 1) {
      await page.evaluate(() => {
        const block: HTMLElement = (window as any).block();
        const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
        for (let n = walker.nextNode(); n; n = walker.nextNode()) {
          const i = (n.textContent ?? '').indexOf(' tail');
          if (i >= 0) return window.getSelection()!.collapse(n, i);
        }
      });
      await page.keyboard.type('y');
    }
    await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());

    expect(await page.evaluate(() => (window as any).seen)).toEqual([{ code: 'refused_for_test', pictures: 1, text: 'Lead 1 tail', shown: 1 }]);
  });
}

// Issue #1907: a picture takes no offset, so the offset of text typed just after it is also the offset just before it,
// and the session put the text before it. The editor now says which side the text was typed on.
for (const tracked of [false, true]) {
  for (const side of ['before', 'after'] as const) {
    test(`text typed just ${side} a picture is saved ${side} it${tracked ? ', tracked' : ''}`, async ({ page }) => {
      await openWithPictures(page, 'Lead  tail', [5], tracked ? { trackedChanges: 1 /* RenderInline */, revisionAuthor: 'Reviewer' } : {});
      await caretBeside(page, 0, side);
      await page.keyboard.type('x');

      expect(await saved(page)).toMatchObject({
        content: side === 'after' ? 'Lead [Picture 1]x tail' : 'Lead x[Picture 1] tail', failures: [],
      });
    });
  }
}

// Review of #1913: a generated document can write a picture between two texts of one run, where the offset beside it is
// inside the run. The session cuts the run there, so the side still holds.
for (const tracked of [false, true]) {
  for (const side of ['before', 'after'] as const) {
    test(`text typed just ${side} a picture inside a run of text is saved ${side} it${tracked ? ', tracked' : ''}`, async ({ page }) => {
      await openWithPictures(page, 'Lead  tail', [5], tracked ? { trackedChanges: 1 /* RenderInline */, revisionAuthor: 'Reviewer' } : {},
        undefined, { inTextRun: true });
      await caretBeside(page, 0, side);
      await page.keyboard.type('x');

      expect(await saved(page)).toMatchObject({
        content: side === 'after' ? 'Lead [Picture 1]x tail' : 'Lead x[Picture 1] tail', failures: [],
      });
    });
  }
}

// Review of #1913: of two pictures a space apart, the one the typed text touches decides its side, not the one across
// the document's space.
for (const [index, side] of [[0, 'after'], [0, 'before'], [1, 'before'], [1, 'after']] as const) {
  test(`text typed just ${side} the ${index ? 'second' : 'first'} of two pictures a space apart is saved ${side} it`, async ({ page }) => {
    await openWithPictures(page, 'Lead   tail', [5, 6]);
    const [first, second] = (await saved(page)).content.match(/\[[^\]]+\]/g)!;
    await caretBeside(page, index, side);
    await page.keyboard.type('x');

    const shown = [`${side === 'before' && index === 0 ? 'x' : ''}${first}${side === 'after' && index === 0 ? 'x' : ''}`,
      `${side === 'before' && index === 1 ? 'x' : ''}${second}${side === 'after' && index === 1 ? 'x' : ''}`];
    expect(await saved(page)).toMatchObject({ content: `Lead ${shown[0]} ${shown[1]} tail`, failures: [] });
  });
}

// Review of issue #1906: a selection across paragraphs commits each paragraph's pending edit, a picture the key took
// among them, inside the replacement's one undo step. A step of it the session refuses is reported once the step is
// rolled back and the paragraphs shown again, so a host saving then sees the picture back.
test('a refused edit across paragraphs, one of which had a picture taken out, is reported once the picture is back', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ png }) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const first = () => Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    if (!s.replaceText(first(), 'Lead  tail').success) throw new Error('replaceText');
    if (!s.insertParagraph(first(), 'after', 'Second').success) throw new Error('insertParagraph');
    if (!s.insertImage(first(), 5, new Uint8Array(png), { widthPoints: 20, heightPoints: 20 }).success) throw new Error('insertImage');
    const bytes = s.save();
    s.close();
    // The session refuses to join the paragraphs, as it would two it cannot join.
    const bridge = Object.create(D.DocxSessionBridge);
    bridge.MergeParagraphs = () => JSON.stringify({ success: false, error: { code: 'refused_for_test', message: 'Refused for the test' } });
    const exports = Object.create(D);
    exports.DocxSessionBridge = bridge;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.seen = [];
    w.editor = D.DocxEditor.open(container, bytes, exports, {
      onEditFailed: (e: { code?: string }) => {
        const check = D.openTypedSession(w.editor.save());
        try {
          w.seen.push({ code: e.code, pictures: check.listImages().length, shown: container.querySelectorAll('[data-anchor] img').length });
        } finally { check.close(); }
      },
    });
    w.block = () => container.querySelector('[data-anchor][contenteditable="true"]');
  }, { png: PICTURE });
  await caretBeside(page, 0, 'after');
  await page.keyboard.press('Backspace');
  // From "Le|ad" into "Sec|ond".
  await page.evaluate(() => {
    const [one, two] = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
    const text = (block: HTMLElement) => document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange();
    range.setStart(text(one), 2);
    range.setEnd(text(two), 3);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.press('Delete');

  expect(await page.evaluate(() => (window as any).seen)).toEqual([{ code: 'refused_for_test', pictures: 1, shown: 1 }]);
});

// Issue #1928, a review of the fix: a paragraph whose picture the page view placed on the page is not split across pages,
// so ArrowDown at its end moves on into the next paragraph, as from any other.
test('in page view, ArrowDown at the end of a paragraph with a picture placed on the page moves into the next paragraph', async ({ page }) => {
  await openWithPictures(page, 'ab cd', [0], { paginated: true }, undefined, { placedFirst: true, next: 'cd ef' });
  await page.evaluate(() => {
    const block: HTMLElement = Array.from((window as any).container.querySelectorAll('[data-anchor][contenteditable="true"]') as NodeListOf<HTMLElement>)
      .find((candidate) => candidate.textContent === 'ab cd')!;
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('z');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  const [first, second] = (await savedParagraphs(page)).split('|');
  expect(first).toBe('ab cd');
  expect(second.replace('z', '')).toBe('cd ef');
  expect(second).toContain('z');
});

// Issue #1927, a review of the follow-up: after a format, a caret before a tracked deletion that a picture follows stays
// where it was, before the deletion, so text typed next is saved before the deleted text. Only a caret that came back on
// the wrong side of the pictures at its offset moves.
test('Ctrl+B with the caret before a tracked deletion a picture follows keeps the text typed next before the deletion', async ({ page }) => {
  await openWithPictures(page, '', [], { trackedChanges: 1 }, undefined, { body: textRun('ab')
    + '<w:del w:id="9" w:author="Counsel A" w:date="2026-05-01T09:00:00Z"><w:r><w:delText>xy</w:delText></w:r></w:del>'
    + drawingRun(1) + textRun('cd') });
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    window.getSelection()!.collapse(document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode(), 2);
  });
  await page.keyboard.press('Control+b');
  // The caret is still before the shown deletion, where the text typed next is drawn and saved.
  expect(await page.evaluate(() => window.getSelection()!.getRangeAt(0)
    .comparePoint((window as any).block().querySelector('del'), 0))).toBe(1);
  await page.keyboard.type('x');
  const { xml, failures } = await saved(page);
  expect(failures).toEqual([]);
  expect(xml.indexOf('>x</w:t>')).toBeGreaterThan(0);
  expect(xml.indexOf('>x</w:t>')).toBeLessThan(xml.indexOf('>xy</w:delText>'));
});

// A paragraph showing only a floating picture shows a placeholder space after it, which the session does not hold: the
// caret after that space is after the picture, and an alignment keeps it there.
test('an alignment with the caret after a floating picture a paragraph shows alone keeps the caret after the picture', async ({ page }) => {
  await openWithPictures(page, '', [0], {}, undefined, { floating: true });
  await page.evaluate(() => {
    const block: HTMLElement = (window as any).block();
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  });
  await page.evaluate(() => (window as any).editor.setAlignment('center'));
  await page.keyboard.type('x');
  expect((await saved(page)).content).toBe('[Picture 1]x');
});
