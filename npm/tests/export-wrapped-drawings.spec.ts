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

test('the PDF follows an outline along the height of the text, into gaps the next word fits', async ({ browser }) => {
  test.setTimeout(120_000);
  const text = wrappingWords(100, 150);
  const drawing = wrappedDrawing({ wrap: 'diamond', h: ['column', 20], v: ['paragraph', 0], height: 120 });
  const result = await renderDocxArtifacts(wrappedDrawingDocx(wrappingParagraph(text, drawing).replace(/w:line="400" w:lineRule="exact"/, 'w:line="240" w:lineRule="auto"')), {
    browser, outputs: ['pdf'], reviewProfile: 'final', commentProfile: 'hidden', timeoutMs: 120_000 });
  const task = getDocument({ data: new Uint8Array(result.pdf!), verbosity: 0 });
  try {
    const lines = new Map<number, Array<{ text: string; left: number }>>();
    for (const item of (await (await (await task.promise).getPage(1)).getTextContent()).items) if ('str' in item && item.str.trim())
      lines.set(Math.round(item.transform[5] * 10), [...(lines.get(Math.round(item.transform[5] * 10)) ?? []), { text: item.str.trim(), left: item.transform[4] }]);
    const rows = [...lines].sort(([a], [b]) => b - a).map(([, words]) => words), tops = [...lines.keys()].sort((a, b) => b - a);
    expect(rows.flat().map(word => word.text).join(' ')).toBe(text);
    // Baselines are drawn at whole pixels, so take the line height from the whole paragraph.
    const pitch = (tops[0] - tops.at(-1)!) / 10 / (tops.length - 1);
    let narrow = 0;
    for (let line = 0; (line + 1) * pitch < 120; line++) {
      // The diamond is at its widest halfway down, which some line crosses.
      const [top, bottom] = [line * pitch, (line + 1) * pitch], reach = top < 60 && bottom > 60 ? 60 : Math.min(bottom, 120 - top);
      const left = 72 + 20 + 60 - reach - 9, right = 72 + 20 + 60 + reach + 9;
      const beside = rows[line].filter(word => word.left < 152);
      expect(Math.abs(rows[line].find(word => word.left >= 152)!.left - right), `line ${line}`).toBeLessThan(1);
      if (beside.length) { narrow++; expect(beside[0].left).toBeCloseTo(72, 0); expect(left - 72).toBeGreaterThan(20); }
      else expect(left - 72).toBeLessThan(35);
    }
    expect(narrow).toBeGreaterThan(2);
  } finally { await task.destroy(); }
});
