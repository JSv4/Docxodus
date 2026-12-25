import { expect, test, type Browser } from '@playwright/test';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { continuedRowsDocx, nestedMergeDocx } from './docx-oversized-merge-fixture.js';
import { sourceTextboxClipDocx } from './docx-source-textbox-clip-fixture.js';
import { generateVerticalMergeDocx } from './docx-vertical-merge-fixture.js';

/**
 * A block the paginator cannot fit or find must not cost the reader the whole document. What can be laid out
 * is laid out; what cannot is named in the report, and `unsupportedContent: 'strict'` still refuses it.
 */
test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}) } });

async function exported(browser: Browser, bytes: Uint8Array, unsupportedContent: 'warn' | 'strict' = 'warn') {
  const result = await renderDocxArtifacts(bytes, { browser, outputs: ['html', 'pdf'],
    reviewProfile: 'final', commentProfile: 'hidden', unsupportedContent, timeoutMs: 120_000 });
  const task = getDocument({ data: new Uint8Array(result.pdf!), verbosity: 0 });
  try {
    const pdf = await task.promise, pages: string[] = [];
    for (let index = 1; index <= pdf.numPages; index++) {
      const text = await (await pdf.getPage(index)).getTextContent();
      pages.push(text.items.filter(item => 'str' in item).map(item => item.str).join(' '));
    }
    return { pages, pageMap: result.pageMap,
      incomplete: result.renderReport.warnings.filter(warning => /^(page_content_clipped|source_content_unplaced)$/.test(warning.code)) };
  } finally { await task.destroy(); }
}

test('a merged cell taller than the page is cut between its rows inside another table too', async ({ browser }) => {
  test.setTimeout(120_000);
  const { pages, incomplete } = await exported(browser, nestedMergeDocx());
  expect(pages).toHaveLength(2);
  expect(pages[0]).toMatch(/Rowan register\..*Rowan50/s); // It starts under the line before it.
  expect(pages.join(' ').match(/Rowan\d\d/g)).toEqual(Array.from({ length: 80 }, (_, row) => `Rowan${String(row + 1).padStart(2, '0')}`));
  expect(pages.join(' ').match(/RowanSpan/g)).toHaveLength(1);
  expect(pages.at(-1)).toContain('Rowan register closed.');
  expect(incomplete).toEqual([]);
});

test('rows that hold only the rest of a merged cell need no position of their own', async ({ browser }) => {
  test.setTimeout(120_000);
  const { pages, incomplete } = await exported(browser, continuedRowsDocx());
  expect(pages.join(' ')).toMatch(/Rowan merged.*Rowan last.*Rowan register closed\./s);
  expect(incomplete).toEqual([]);
});

test('a block no page can hold is exported and named, and strict export refuses it', async ({ browser }) => {
  test.setTimeout(240_000);
  const bytes = generateVerticalMergeDocx({ mergeSpan: 18, rowHeightRule: 'exact' });
  const { pages, incomplete } = await exported(browser, bytes);
  // The layout kept is the one that hides least: the first page is as full as it can be.
  expect(pages[0]).toContain('Left01 Cedar tray.');
  expect(pages[0]).toContain('Right10 Archive register.');
  const clipped = incomplete.filter(warning => warning.code === 'page_content_clipped');
  expect(clipped).toHaveLength(1);
  expect(clipped[0].message).toMatch(/^Page 1 body content is clipped .* The output is incomplete there\.$/);
  expect(clipped[0].anchorId).toMatch(/^t(bl|r|c):body:/);
  const unplaced = incomplete.filter(warning => warning.code === 'source_content_unplaced');
  expect(unplaced).toHaveLength(1);
  expect(unplaced[0].message).toMatch(/shows no part of \d+ source blocks\. The output is incomplete\.$/);
  await expect(exported(browser, bytes, 'strict')).rejects.toMatchObject({ code: 'pagination_failure' });
});

test('a paragraph the layout lost is named, and strict export refuses it', async ({ browser }) => {
  test.setTimeout(240_000);
  const bytes = sourceTextboxClipDocx('drawing', 'implicit');
  const { pages, pageMap, incomplete } = await exported(browser, bytes);
  expect(pages.join(' ')).toContain('Quail ledger complete');
  const [unplaced, ...rest] = incomplete.filter(warning => warning.code === 'source_content_unplaced');
  expect(rest).toEqual([]);
  expect(unplaced.message).toBe('The finished layout shows no part of 1 source block. The output is incomplete.');
  expect(pageMap.fragments.some(fragment => fragment.anchorId === unplaced.anchorId)).toBe(false);
  await expect(exported(browser, bytes, 'strict')).rejects.toThrow(/has no measurable fragment/);
});
