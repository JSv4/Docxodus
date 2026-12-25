import { expect, test, type Page } from '@playwright/test';
import { wrappedDrawing, wrappedDrawingDocx, wrappingParagraph, wrappingTabs, wrappingWords } from './docx-wrapped-drawing-fixture.js';

const TEXT = wrappingWords(100, 160);
const CENTER = wrappedDrawing({ h: ['column', 'center'], v: ['paragraph', 0] });
const LEFT = wrappedDrawing({ h: ['column', 'left'], v: ['paragraph', 0] });

async function open(page: Page, ...blocks: string[]): Promise<void> {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(bytes => {
    const container = document.createElement('div'), { Docxodus } = window as any;
    document.body.appendChild(container);
    (window as any).editor = Docxodus.DocxEditor.open(container, new Uint8Array(bytes), Docxodus, { paginated: true });
  }, Array.from(wrappedDrawingDocx(...blocks)));
}

/** The blocks' text, and the words that lie on the page's object or on other words. */
const state = (page: Page) => page.evaluate(() => {
  const blocks = Array.from(document.querySelectorAll<HTMLElement>('.page-content [data-anchor]'));
  const object = document.querySelector('.page-box img')!.getBoundingClientRect(), words: Array<[string, DOMRect]> = [];
  for (const block of blocks) {
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const word of node.textContent!.matchAll(/\S+/g)) {
      const range = document.createRange(); range.setStart(node, word.index); range.setEnd(node, word.index + word[0].length);
      words.push([word[0], range.getBoundingClientRect()]);
    }
  }
  const meet = (a: DOMRect, b: DOMRect) => a.left < b.right - 1 && b.left < a.right - 1 && a.top < b.bottom - 4 && b.top < a.bottom - 4;
  return {
    shown: blocks.map(block => block.textContent!.trim()).filter(Boolean),
    hidden: words.filter(([, box], index) => meet(box, object) || words.some(([, other], at) => at < index && meet(box, other))).map(([word]) => word),
    beside: words.filter(([, box]) => box.top < object.bottom && box.bottom > object.top).length,
  };
});

async function caretAfter(page: Page, word: string): Promise<void> {
  await page.evaluate(word => {
    for (const block of Array.from(document.querySelectorAll<HTMLElement>('.page-content [data-anchor]'))) {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode() as Text; node; node = walker.nextNode() as Text) if (node.data.includes(word)) {
        block.focus();
        getSelection()!.collapse(node, node.data.indexOf(word) + word.length);
        return;
      }
    }
  }, word);
}

const saved = (page: Page) => page.evaluate(() => {
  const { editor, Docxodus } = window as any, session = Docxodus.openTypedSession(editor.save());
  try { return (session.project().markdown as string).replace(/\{#[^}]*\}/g, '').split('\n').map(line => line.trim()).filter(Boolean); }
  finally { session.close(); }
});

for (const [place, drawing] of [['in the middle', CENTER], ['at the left', LEFT]] as const) {
  test(`typed text keeps clear of an object ${place} and of the lines below it`, async ({ page }) => {
    await open(page, wrappingParagraph(TEXT, drawing), wrappingParagraph('After'));
    expect(await state(page)).toMatchObject({ shown: [TEXT, 'After'], hidden: [] });
    await caretAfter(page, 'w106');
    const typed = ' and many more words typed here, enough to run past the end of this short line and on to the next';
    await page.keyboard.type(typed);
    const edited = TEXT.replace('w106', `w106${typed}`);
    // While it is typed, and once the editor has taken it.
    expect(await state(page)).toMatchObject({ shown: [edited, 'After'], hidden: [] });
    await caretAfter(page, 'After');
    expect(await state(page)).toMatchObject({ shown: [edited, 'After'], hidden: [] });
    expect((await saved(page)).join('\n')).toContain(edited);
  });
}

test('a short paragraph grows beside its object, and the next one after it', async ({ page }) => {
  await open(page, wrappingParagraph('Short', LEFT), wrappingParagraph('Next'), wrappingParagraph('Last'));
  await caretAfter(page, 'Short');
  await page.keyboard.type(` ${wrappingWords(200, 14)}`);
  const long = `Short ${wrappingWords(200, 14)}`;
  expect(await state(page)).toMatchObject({ shown: [long, 'Next', 'Last'], hidden: [], beside: 16 });
  await page.keyboard.press('Enter');
  await page.keyboard.type('Between');
  expect(await state(page)).toMatchObject({ shown: [long, 'Between', 'Next', 'Last'], hidden: [], beside: 16 });
  await caretAfter(page, 'Last');
  const text = (await saved(page)).join('\n');
  for (const part of [long, 'Between', 'Next', 'Last']) expect(text).toContain(part);
});

test('text grows beside an object that stands below it', async ({ page }) => {
  await open(page, wrappingParagraph('Above', wrappedDrawing({ h: ['column', 'center'], v: ['page', 100] })));
  await caretAfter(page, 'Above');
  await page.keyboard.type(` ${wrappingWords(200, 60)}`);
  const { shown, hidden, beside } = await state(page);
  expect(shown).toEqual([`Above ${wrappingWords(200, 60)}`]);
  expect(hidden).toEqual([]);
  expect(beside).toBeGreaterThan(5);
});

test('text beside an object stays on its tab stop while the text before it is typed, and after', async ({ page }) => {
  await open(page, wrappingTabs('Item\tValue', [['left', 216]], LEFT), wrappingTabs('Next\tOther', [['left', 216]]), wrappingParagraph('After'));
  /** Where the words that `starts` names begin, in points from the paper's left side. */
  const at = (...starts: string[]) => page.evaluate(starts => {
    const sheet = document.querySelector('.page-box')!, corner = sheet.getBoundingClientRect(), walker = document.createTreeWalker(sheet, NodeFilter.SHOW_TEXT);
    const found: Record<string, number> = {}, range = document.createRange();
    for (let node = walker.nextNode() as Text; node; node = walker.nextNode() as Text) for (const word of starts) {
      const index = node.data.indexOf(word);
      if (index < 0) continue;
      range.setStart(node, index); range.setEnd(node, index + word.length);
      found[word] = Math.round((range.getBoundingClientRect().left - corner.left) * 612 / corner.width);
    }
    return starts.map(word => found[word]);
  }, starts);
  const words = ['Item', 'Value', 'Next', 'Other'];
  expect(await at(...words)).toEqual([201, 288, 201, 288]);
  await caretAfter(page, 'Item');
  await page.keyboard.type(' one');
  expect(await at(...words)).toEqual([201, 288, 201, 288]);
  await page.keyboard.type(', two');
  await caretAfter(page, 'After');
  expect(await at(...words)).toEqual([201, 288, 201, 288]);
  expect((await saved(page)).join('\n')).toMatch(/Item one, two\s+Value/);
});
