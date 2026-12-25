import { expect, test } from '@playwright/test';
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { wrappedDrawing, wrappedDrawingDocx, wrappingParagraph, wrappingWords } from './docx-wrapped-drawing-fixture.js';

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}) } });

for (const alignment of ['left', 'both'] as const) test(`the PDF runs ${alignment === 'both' ? 'justified' : 'plain'} text on both sides of a picture placed from the page`, async ({ browser }) => {
  test.setTimeout(120_000);
  const text = wrappingWords(100, 200);
  const result = await renderDocxArtifacts(wrappedDrawingDocx(wrappingParagraph(text, '', `<w:jc w:val="${alignment}"/>`),
    wrappingParagraph('End', wrappedDrawing({ h: ['page', 'center'], v: ['page', 120] }))), {
    browser, outputs: ['pdf'], reviewProfile: 'final', commentProfile: 'hidden', timeoutMs: 120_000 });
  expect(result.renderReport.unsupportedContent).toEqual([]);
  const task = getDocument({ data: new Uint8Array(result.pdf!), verbosity: 0 });
  try {
    const pdf = await task.promise, page = await pdf.getPage(1);
    expect(pdf.numPages).toBe(1);
    const words = (await page.getTextContent()).items.flatMap(item => 'str' in item && item.str.trim()
      ? [{ text: item.str.trim(), left: item.transform[4], right: item.transform[4] + item.width, baseline: 792 - item.transform[5] }] : []);
    expect(words.map(word => word.text).join(' ').split(/\s+/)).toEqual([...text.split(' '), 'End']);
    // 120pt by 60pt in the middle of the paper, with 9pt of clearance beside it.
    const beside = words.filter(word => word.baseline > 120 && word.baseline < 180);
    expect(beside.some(word => word.right <= 237.5)).toBe(true);
    expect(beside.some(word => word.left >= 374.5)).toBe(true);
    expect(beside.filter(word => word.right > 237.5 && word.left < 374.5)).toEqual([]);
    const operators = await page.getOperatorList();
    expect(operators.fnArray.filter(op => op === OPS.paintImageXObject || op === OPS.paintInlineImageXObject)).toHaveLength(1);
  } finally { await task.destroy(); }
});
