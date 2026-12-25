import { expect, test } from '@playwright/test';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { balloonDocx, plain } from './docx-markup-balloons-fixture.js';

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}),
} });

const border = (side: string) => `<w:${side} w:val="single" w:sz="6" w:space="0" w:color="auto"/>`;
const cell = (width: number, text: string) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${plain(text)}</w:tc>`;
/** A fixed table of 1500, 3000 and 1500 twips with `half` twips around each cell, half the space between two. */
const table = (half: number, rows: number) =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${half ? `<w:tblCellSpacing w:w="${half}" w:type="dxa"/>` : ''}<w:tblBorders>` +
  `${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(border).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>` +
  '<w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="3000"/><w:gridCol w:w="1500"/></w:tblGrid>' +
  Array.from({ length: rows }, (_, i) => `<w:tr>${cell(1410, `A${i}`)}${cell(2940, `B${i}`)}${cell(1410, `C${i}`)}</w:tr>`).join('') + '</w:tbl>';

/** The boxes, in points, of each page's part of the table and of its cells, row by row. */
async function tables(browser: import('@playwright/test').Browser, page: import('@playwright/test').Page, half: number, rows: number) {
  const { html, pageCount } = await renderDocxArtifacts(balloonDocx({ body: `${table(half, rows)}${plain('After.')}` }), {
    browser, outputs: ['html'], reviewProfile: 'final', commentProfile: 'hidden',
  });
  await page.setContent(html!);
  const parts = await page.locator('table').evaluateAll(all => all.filter(t => t.getClientRects().length > 0).map(t => {
    const box = (e: Element) => {
      const { left, top, right, bottom } = e.getBoundingClientRect();
      return { left: left * .75, top: top * .75, right: right * .75, bottom: bottom * .75 };
    };
    const pageBox = box(t.closest('.page-box') ?? document.body);
    return { table: box(t), page: pageBox, rows: Array.from((t as HTMLTableElement).rows, row => Array.from(row.cells, box)) };
  }));
  return { parts, pageCount };
}

test('spaced cells stand apart from each other and from the frame', async ({ browser, page }) => {
  const { parts: [{ table: frame, rows }] } = await tables(browser, page, 50, 2);
  const [[a, b, c], [below]] = rows;

  // 50 twips each side make 5pt between cells, and between the outer cells and the inside of the .75pt frame.
  // CSS gets six whole pixels of it, 4.5pt; the rest is inside the cells.
  for (const gap of [b.left - a.right, c.left - b.right, below.top - a.bottom,
    a.left - frame.left - .75, a.top - frame.top - .75, frame.right - c.right - .75, frame.bottom - below.bottom - .75])
    expect(gap).toBeCloseTo(4.5, 1);
  // The grid's 300pt hold the space, so the table is as wide as without it.
  expect(frame.right - frame.left).toBeCloseTo(300, 0);
  expect(b.right - b.left).toBeCloseTo(145.5, 0);
});

test('space between the cells adds its height to each row', async ({ browser, page }) => {
  const pitch = async (half: number) => {
    const { parts: [{ rows }] } = await tables(browser, page, half, 3);
    return rows[2][0].top - rows[1][0].top;
  };

  // Without space the two cells share one .75pt border; with it each has its own.
  expect(await pitch(50) - await pitch(0)).toBeCloseTo(5.75, 1);
});

test('a spaced table that runs over the page keeps its spacing and stays on the paper', async ({ browser, page }) => {
  const { parts, pageCount } = await tables(browser, page, 50, 60);

  expect(pageCount).toBeGreaterThan(1);
  expect(parts.flatMap(part => part.rows)).toHaveLength(60);
  for (const { table: frame, page: paper, rows } of parts) {
    expect(rows[0][0].top - frame.top).toBeCloseTo(5.25, 1);
    expect(frame.bottom).toBeLessThanOrEqual(paper.bottom - 72 + .5);
  }
});
