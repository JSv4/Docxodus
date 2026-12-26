import { expect, test, type Page } from '@playwright/test';
import { tabDocument } from './docx-multiple-tab-fixture.js';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const body = `<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr>${run('Lease')}${TAB}${run('Harbour Mill Road')}${TAB}${run('Draft')}</w:p><w:p>${run('After')}</w:p>`;

async function open(page: Page, content: string): Promise<void> {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(bytes => {
    const container = document.createElement('div'), { Docxodus } = window as any;
    document.body.appendChild(container);
    (window as any).editor = Docxodus.DocxEditor.open(container, new Uint8Array(bytes), Docxodus, { paginated: true });
  }, Array.from(tabDocument(content)));
}

/** Puts the caret before `offset` in the first block's text that holds `text`. */
const caretIn = (page: Page, text: string, offset: number) => page.evaluate(({ text, offset }) => {
  const block = document.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  let node = walker.nextNode() as Text;
  while (!node.data.includes(text)) node = walker.nextNode() as Text;
  block.focus();
  getSelection()!.collapse(node, node.data.indexOf(text) + offset);
}, { text, offset });

/** Where the first block's three block's three texts are, in points from its left side: the first's start, the second's middle, the third's end. */
const places = (page: Page) => page.evaluate(() => {
  const block = document.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!, box = block.getBoundingClientRect(), range = document.createRange();
  const scale = box.width / 468, texts: Array<{ left: number; right: number }> = [];
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  for (let text = walker.nextNode(); text; text = walker.nextNode()) if (text.textContent!.trim()) {
    range.selectNodeContents(text);
    const rect = range.getBoundingClientRect();
    texts.push({ left: (rect.left - box.left) / scale, right: (rect.right - box.left) / scale });
  }
  return { text: block.textContent, first: texts[0].left, middle: (texts[1].left + texts[1].right) / 2, end: texts[2].right };
});

test('the page view keeps text on its stops while the text before it is typed, and after', async ({ page }) => {
  await open(page, body);
  const onStops = async (text: RegExp) => {
    const found = await places(page);
    expect(found.text).toMatch(text);
    expect(found.first).toBeCloseTo(0, 0);
    expect(found.middle).toBeCloseTo(234, 0);
    expect(found.end).toBeCloseTo(468, 0);
  };
  await onStops(/^Lease\t?Harbour/);

  await caretIn(page, 'Lease', 5);
  await page.keyboard.type(' number seven');
  await onStops(/^Lease number seven\t?Harbour/);

  await page.locator('[data-anchor][contenteditable="true"]').nth(1).click();
  await onStops(/^Lease number seven\t?Harbour/);

  // An input method's text comes as one composition, whose last input still composes.
  await caretIn(page, 'Lease', 5);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('Input.imeSetComposition', { text: ' か', selectionStart: 2, selectionEnd: 2 });
  await cdp.send('Input.insertText', { text: ' 仮名仮名' });
  await onStops(/^Lease 仮名仮名 number seven\t?Harbour/);
});

// The first line goes on into the right indent, so what wraps from it is held in an element of its own.
test('typing in text that wrapped after a tab keeps the caret where it is', async ({ page }) => {
  const words = Array.from({ length: 40 }, (_, i) => `w${100 + i}`).join(' ');
  await open(page, `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="8000"/></w:tabs><w:ind w:right="2000"/></w:pPr>${run('Lease')}${TAB}${run(words)}</w:p>`);
  /** How far left of the paragraph's text the lines after the first one start, at most, and right of it. */
  const starts = () => page.evaluate(() => {
    const block = document.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!, left = block.getBoundingClientRect().left, range = document.createRange();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT), lines = new Map<number, number>();
    for (let text = walker.nextNode() as Text; text; text = walker.nextNode() as Text) for (const word of text.data.matchAll(/\S+/g)) {
      range.setStart(text, word.index); range.setEnd(text, word.index + word[0].length);
      const box = range.getBoundingClientRect(), line = Math.round(box.top);
      lines.set(line, Math.min(lines.get(line) ?? Infinity, Math.round(box.left - left)));
    }
    return [...lines].sort(([a], [b]) => a - b).map(([, start]) => start);
  });
  const before = await starts();
  expect(before.length).toBeGreaterThan(2);
  expect(before.slice(1).every(start => start === before[0])).toBe(true);
  await caretIn(page, 'w130', 4);
  await page.keyboard.type('abcd');
  expect(await starts()).toEqual(before);
  await caretIn(page, 'w100', 4);
  await page.keyboard.type('efgh');
  expect(new Set(await starts()).size).toBe(1);
  await expect.poll(async () => (await page.locator('[data-anchor][contenteditable="true"]').first().textContent())!.replace(/\t/g, ''))
    .toContain(`Lease${words.replace('w100', 'w100efgh').replace('w130', 'w130abcd')}`);
});

test("a number in a table cell stays on the cell's decimal stop while its digits are typed", async ({ page }) => {
  await open(page, `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:pPr>
    <w:tabs><w:tab w:val="decimal" w:pos="2000"/></w:tabs></w:pPr>${run('1.25')}</w:p></w:tc></w:tr></w:tbl><w:p>${run('After')}</w:p>`);
  /** From the paragraph's left side to its number's point, in points. */
  const point = () => page.evaluate(() => {
    const block = document.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!, box = block.getBoundingClientRect();
    const range = document.createRange(), walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    let left = 0;
    for (let text = walker.nextNode() as Text | null; text; text = walker.nextNode() as Text | null) {
      const at = text.data.indexOf('.');
      if (at < 0) continue;
      range.setStart(text, at); range.setEnd(text, at + 1);
      left = (range.getBoundingClientRect().left - box.left) * 0.75;
    }
    return left;
  });
  expect(await point()).toBeCloseTo(100, 0);
  await caretIn(page, '1.25', 1);
  await page.keyboard.type('234');
  expect(await point()).toBeCloseTo(100, 0);
  for (let i = 0; i < 3; i++) await page.keyboard.press('Backspace');
  expect(await point()).toBeCloseTo(100, 0);
});
