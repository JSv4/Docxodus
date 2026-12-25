import { expect, test, type Page } from '@playwright/test';
import { tabDocument } from './docx-multiple-tab-fixture.js';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const body = `<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr>${run('Lease')}${TAB}${run('Harbour Mill Road')}${TAB}${run('Draft')}</w:p><w:p>${run('After')}</w:p>`;

/** Where the first block's three texts are, in points from its left side: the first's start, the second's middle, the third's end. */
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
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(bytes => {
    const container = document.createElement('div'), { Docxodus } = window as any;
    document.body.appendChild(container);
    (window as any).editor = Docxodus.DocxEditor.open(container, new Uint8Array(bytes), Docxodus, { paginated: true });
  }, Array.from(tabDocument(body)));
  const onStops = async (text: RegExp) => {
    const found = await places(page);
    expect(found.text).toMatch(text);
    expect(found.first).toBeCloseTo(0, 0);
    expect(found.middle).toBeCloseTo(234, 0);
    expect(found.end).toBeCloseTo(468, 0);
  };
  await onStops(/^Lease\t?Harbour/);

  await page.evaluate(() => {
    const block = document.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
    block.focus();
    getSelection()!.collapse(document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode()!, 5);
  });
  await page.keyboard.type(' number seven');
  await onStops(/^Lease number seven\t?Harbour/);

  await page.locator('[data-anchor][contenteditable="true"]').nth(1).click();
  await onStops(/^Lease number seven\t?Harbour/);
});
