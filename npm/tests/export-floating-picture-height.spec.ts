import { expect, test } from '@playwright/test';
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { floatingPictureDocx } from './docx-page-fitting-fixture.js';

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}) } });

for (const [height, tight] of [[300, false], [920, false], [920, true]] as const) {
test(`a ${tight ? 'tight' : 'square'} floating picture ${height}pt tall stays beside its paragraph and fits the sheet`, async ({ browser, page }) => {
  test.setTimeout(120_000);
  const result = await renderDocxArtifacts(floatingPictureDocx(height, tight), { browser, outputs: ['html', 'pdf'],
    reviewProfile: 'markup', markupPresentation: 'word', commentProfile: 'margin',
    commentColumnPlacement: 'balloons', timeoutMs: 120_000 });
  const task = getDocument({ data: new Uint8Array(result.pdf!), verbosity: 0 });
  try {
    const pdf = await task.promise;
    const pages: string[] = [];
    let images = 0;
    for (let index = 1; index <= pdf.numPages; index++) {
      const pdfPage = await pdf.getPage(index), content = await pdfPage.getTextContent();
      pages.push(content.items.filter(item => 'str' in item).map(item => item.str).join(' '));
      images += (await pdfPage.getOperatorList()).fnArray.filter(op => op === OPS.paintImageXObject || op === OPS.paintInlineImageXObject).length;
    }
    expect(images).toBe(1);
    expect(pages.join(' ').match(/Hazel\d+/g)).toEqual(Array.from({ length: 26 }, (_, index) => `Hazel${String(index + 1).padStart(2, '0')}`));
    expect(pages.join(' ').match(/Hazel anchor\./g)).toHaveLength(1);
    expect(pages.join(' ').match(/Float inventory complete\./g)).toHaveLength(1);
    expect(pages.findIndex(text => text.includes('Hazel anchor.'))).toBe(0);
  } finally { await task.destroy(); }
  await page.setContent(result.html!);
  const picture = await page.locator('.page-box img').evaluate(image => {
    const rect = image.getBoundingClientRect(), sheet = image.closest('.page-box')!.getBoundingClientRect();
    return { width: rect.width * 0.75, height: rect.height * 0.75, top: (rect.top - sheet.top) * 0.75, overflow: rect.bottom - sheet.bottom,
      frameHeight: image.closest('[data-docx-anchor-exclusion]')!.getBoundingClientRect().height };
  });
  if (height === 300) {
    expect(picture.width).toBeCloseTo(240, 1);
    expect(picture.height).toBeCloseTo(300, 1);
    // 26 lines of 16pt lie above its paragraph. It reaches into the bottom margin, as in LibreOffice.
    expect(picture.top).toBeCloseTo(72 + 26 * 16, 0);
  } else {
    expect(picture.top).toBeCloseTo(0, 1);
    expect(picture.height).toBeCloseTo(792, 1);
    expect(picture.width / picture.height).toBeCloseTo(240 / height, 3);
  }
  expect(picture.overflow).toBeLessThanOrEqual(1);
  expect(picture.frameHeight * 0.75).toBeCloseTo(picture.height, 1);
});

}
