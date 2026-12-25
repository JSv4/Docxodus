import { expect, test, type Browser } from '@playwright/test';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { sectionMarkDocx } from './docx-section-mark-fixture.js';

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}) } });

/** Letter paper with one-inch margins: the text is 468pt wide and starts 72pt from the paper's edges. */
const LETTER = `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
  <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
const p = (text: string, properties = '') => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>${properties}</w:pPr>
  <w:r><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif"/><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
/** A table of 12pt rows, `width` points wide, whose cells pad their text by 8pt. */
const table = (position: string, { rows = 2, width = 450, name = 'cell', properties = '' } = {}) => `<w:tbl><w:tblPr><w:tblpPr ${position}/>
  <w:tblW w:w="${width * 20}" w:type="dxa"/>${properties}<w:tblLayout w:type="fixed"/><w:tblCellMar>
  <w:left w:w="160" w:type="dxa"/><w:right w:w="160" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${width * 20}"/></w:tblGrid>
  ${Array.from({ length: rows }, (_, i) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="${width * 20}" w:type="dxa"/></w:tcPr>${p(`${name}${i + 1}`)}</w:tc></w:tr>`).join('')}</w:tbl>`;

/** The first word of every printed line: its page, its left edge and the number of 12pt lines above it on the paper. */
async function print(browser: Browser, body: string, mode = 15) {
  const result = await renderDocxArtifacts(sectionMarkDocx(body, LETTER, mode), { browser, outputs: ['pdf'],
    reviewProfile: 'final', commentProfile: 'hidden', timeoutMs: 120_000 });
  const task = getDocument({ data: new Uint8Array(result.pdf!), verbosity: 0 }), found: Array<{ text: string; page: number; x: number; line: number }> = [];
  try {
    const pdf = await task.promise;
    for (let page = 1; page <= pdf.numPages; page++)
      for (const item of (await (await pdf.getPage(page)).getTextContent()).items)
        if ('str' in item && item.str.trim()) found.push({ text: item.str.trim(), page, x: item.transform[4],
          line: Math.round((792 - item.transform[5] - 10) / 12) });
  } finally { await task.destroy(); }
  return found.sort((a, b) => a.page - b.page || a.line - b.line);
}
const lines = (printed: Awaited<ReturnType<typeof print>>) => printed.map(({ text, page, line }) => `${page}/${line} ${text}`);

for (const [name, position, x15, x14] of [
  ['an offset in the margins', 'w:horzAnchor="margin" w:vertAnchor="text" w:tblpX="401" w:tblpY="1"', 72 + 20 + 8, 72 + 20],
  ['an offset on the page', 'w:horzAnchor="page" w:vertAnchor="text" w:tblpX="601" w:tblpY="1"', 30 + 8, 30],
  ['the centre', 'w:horzAnchor="margin" w:vertAnchor="text" w:tblpXSpec="center" w:tblpY="1"', 72 + 9 + 8, 72 + 9 + 8],
  ['the right edge', 'w:horzAnchor="margin" w:vertAnchor="text" w:tblpXSpec="right" w:tblpY="1"', 72 + 18 + 8, 72 + 18 + 8],
] as const) for (const [mode, x] of [[15, x15], [14, x14]]) test(`a floating table prints at ${name}, mode ${mode}`, async ({ browser }) => {
  test.setTimeout(120_000);
  // Its own alignment and indent do not move it.
  for (const properties of ['', '<w:jc w:val="center"/><w:tblInd w:w="720" w:type="dxa"/>']) {
    const printed = await print(browser, p('Before') + table(position, { properties }) + p('After'), mode);
    expect(lines(printed)).toEqual(['1/6 Before', '1/7 cell1', '1/8 cell2', '1/9 After']);
    for (const cell of printed.filter(({ text }) => text.startsWith('cell'))) expect(Math.abs(cell.x - x)).toBeLessThan(1);
  }
});

const text = Array.from({ length: 6 }, (_, i) => p(`Line ${i + 1}`)).join('');
for (const [name, body, expected] of [
  ['three lines below its paragraph', p('Before') + table('w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="721"') + text,
    ['1/6 Before', '1/7 Line 1', '1/8 Line 2', '1/9 Line 3', '1/10 cell1', '1/11 cell2', '1/12 Line 4', '1/13 Line 5', '1/14 Line 6']],
  ['on the page above its paragraph', text + table('w:vertAnchor="page" w:horzAnchor="margin" w:tblpY="1921"') + p('After'),
    ['1/6 Line 1', '1/7 Line 2', '1/8 cell1', '1/9 cell2', '1/10 Line 3', '1/11 Line 4', '1/12 Line 5', '1/13 Line 6', '1/14 After']],
  ['in the top margin', table('w:vertAnchor="page" w:horzAnchor="margin" w:tblpY="1201"') + p('After'),
    ['1/5 cell1', '1/6 cell2', '1/7 After']],
  ['in the bottom margin', p('Before') + table('w:vertAnchor="page" w:horzAnchor="margin" w:tblpYSpec="bottom"') + p('After'),
    ['1/6 Before', '1/7 After', '1/64 cell1', '1/65 cell2']],
  ['at the foot of the text', p('Before') + table('w:horzAnchor="margin" w:tblpYSpec="bottom"') + p('After'),
    ['1/6 Before', '1/7 After', '1/58 cell1', '1/59 cell2']],
  ['over the end of its page', p('Before') + table('w:horzAnchor="margin" w:tblpY="12481"', { rows: 4 }) + p('After'),
    ['1/6 Before', '1/7 After', '1/58 cell1', '1/59 cell2', '2/6 cell3', '2/7 cell4']],
  ['with the paragraph that starts the next page', p('Before') + table('w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="1"') + p('After', '<w:pageBreakBefore/>'),
    ['1/6 Before', '2/6 cell1', '2/7 cell2', '2/8 After']],
] as const) test(`a floating table prints ${name}`, async ({ browser }) => {
  test.setTimeout(120_000);
  expect(lines(await print(browser, body))).toEqual(expected);
});

test('a table whose position says nothing prints in the text', async ({ browser }) => {
  test.setTimeout(120_000);
  expect(lines(await print(browser, p('Before') + table('w:vertAnchor="page" w:tblpX="0" w:tblpY="0"') + p('After'))))
    .toEqual(['1/6 Before', '1/7 cell1', '1/8 cell2', '1/9 After']);
});
