import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';
import { test, expect, type Page } from '@playwright/test';

// Issue #1906: a picture takes no offset in the text the editor commits, so a commit that diffed only the text saw no
// change when Backspace or Delete took a picture, and a paragraph whose only content was a picture was rewritten whole
// when text was typed beside it. These tests read the saved document, not the page.

const PICTURE = Array.from(fs.readFileSync(path.join(
  path.dirname(fileURLToPath(import.meta.url)), '..', '..', 'TestFiles', 'img.png')));

/**
 * Opens `DocxEditor` over one paragraph `text` with a picture inserted at each offset of `pictures` (named `Picture 1`,
 * `Picture 2`, … in the order they stand), by `author` under tracking when one is given.
 */
async function openWithPictures(page: Page, text: string, pictures: number[],
  options: Record<string, unknown> = {}, author?: string) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ text, pictures, png, options, author }) => {
    const w = window as any;
    const D = w.Docxodus;
    const blank = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const paragraph = (session: any) => Object.keys(session.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    if (!blank.replaceText(paragraph(blank), text).success) throw new Error('replaceText');
    const s = author
      ? D.openTypedSession(blank.save(), JSON.stringify({ trackedChanges: 'render_inline', revisionAuthor: author }))
      : blank;
    const anchor = paragraph(s);
    // Last offset first, so the earlier offsets still hold.
    for (const at of [...pictures].sort((a, b) => b - a))
      if (!s.insertImage(anchor, at, new Uint8Array(png), { widthPoints: 20, heightPoints: 20 }).success) throw new Error('insertImage');
    const bytes = s.save();
    s.close();
    if (s !== blank) blank.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D, { onEditFailed: (e: unknown) => w.failures.push(e), ...options });
    w.block = () => container.querySelector('p[data-anchor][contenteditable="true"]');
  }, { text, pictures, png: PICTURE, options, author });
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
      const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
      const xml: string = s.raw.getXml(id);
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
      const deleted = (node: Node | null): boolean =>
        node instanceof Element && ((node.namespaceURI === W && node.localName === 'del') || deleted(node.parentNode));
      const content = Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('*'))
        .map((e) => e.namespaceURI === W && e.localName === 't' ? e.textContent
          : e.namespaceURI === WP && e.localName === 'docPr' ? `[${deleted(e) ? '-' : ''}${e.getAttribute('name')}]` : '')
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

const shownPictures = (page: Page) => page.locator('p[data-anchor] img:not(del img)');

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
});

test('text typed beside the only picture of a paragraph is saved with the picture, not over it', async ({ page }) => {
  await openWithPictures(page, '', [0]);
  await caretBeside(page, 0, 'after');
  await page.keyboard.type('Caption');

  const doc = await saved(page);
  // Which side of the picture the text is saved on is issue #1907.
  expect(doc.content).toMatch(/^(\[Picture 1\]Caption|Caption\[Picture 1\])$/);
  expect(doc.failures).toEqual([]);
  await expect(shownPictures(page)).toHaveCount(1);
});
