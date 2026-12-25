import { expect, test } from '@playwright/test';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { tabDocument } from './docx-multiple-tab-fixture.js';

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}),
} });

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const stops = (...own: Array<[string, number]>) => `<w:tabs>${own.map(([kind, at]) => `<w:tab w:val="${kind}" w:pos="${at}"/>`).join('')}</w:tabs>`;
const p = (properties: string, ...content: string[]) => `<w:p><w:pPr>${properties}<w:spacing w:before="0" w:after="0"/></w:pPr>${content.join('')}</w:p>`;

/** Exports the body and returns where each of its texts starts and ends, in points from the 72pt margin. */
async function places(browser: import('@playwright/test').Browser, body: string): Promise<Map<string, { left: number; right: number; line: number }>> {
  const result = await renderDocxArtifacts(tabDocument(body), { browser, outputs: ['html', 'pdf'], reviewProfile: 'final', commentProfile: 'hidden', timeoutMs: 120_000 });
  const task = getDocument({ data: new Uint8Array(result.pdf!), verbosity: 0 });
  try {
    const items = (await (await (await task.promise).getPage(1)).getTextContent()).items.filter(item => 'str' in item && item.str.trim());
    return new Map(items.map(item => 'str' in item ? [item.str.trim(), { left: item.transform[4] - 72, right: item.transform[4] - 72 + item.width, line: item.transform[5] }] : ['', { left: 0, right: 0, line: 0 }]));
  } finally { await task.destroy(); }
}

test('the text after each tab prints on its stop', async ({ browser }) => {
  test.setTimeout(120_000);
  const at = await places(browser,
    p('', run('Commencement date'), TAB, run('auto1'), TAB, run('auto2'))
    + p(stops(['center', 4680], ['right', 9360]), run('Lease no. 7'), TAB, run('Harbour Mill Road'), TAB, run('Draft of May'))
    + p(stops(['decimal', 6000]), run('Rate'), TAB, run('1,250.75'))
    + p(stops(['decimal', 6000]), run('Share'), TAB, run('(12)%'))
    + p(stops(['right', 9000]) + '<w:ind w:right="1440"/>', run('Entry'), TAB, run('104'))
    + p('', run('Left'), '<w:r><w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/></w:r>', run('Placed'),
      '<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>', run('Last')));
  const middle = (text: string) => (at.get(text)!.left + at.get(text)!.right) / 2;
  expect(at.get('auto1')!.left).toBeCloseTo(108, 0);
  expect(at.get('auto2')!.left).toBeCloseTo(144, 0);
  expect(middle('Harbour Mill Road')).toBeCloseTo(234, 0);
  expect(at.get('Draft of May')!.right).toBeCloseTo(468, 0);
  // Digits are 6pt wide in this font, a comma or point 3pt and a parenthesis 4pt.
  expect(at.get('1,250.75')!.left).toBeCloseTo(300 - 27, 0);
  expect(at.get('(12)%')!.left).toBeCloseTo(300 - 16, 0);
  expect(at.get('104')!.right).toBeCloseTo(450, 0);
  expect(at.get('104')!.line).toBeCloseTo(at.get('Entry')!.line, 1);
  expect(middle('Placed')).toBeCloseTo(234, 0);
  expect(at.get('Last')!.right).toBeCloseTo(468, 0);
});

test('a table cell with one decimal stop lines its numbers up without tabs', async ({ browser }) => {
  test.setTimeout(120_000);
  const cell = (text: string) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(stops(['decimal', 1400]), run(text))}</w:tc></w:tr>`;
  const at = await places(browser, `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${cell('9.5')}${cell('120.25')}${cell('48')}</w:tbl>`);
  expect(at.get('9.5')!.left).toBeCloseTo(70 - 6, 0);
  expect(at.get('120.25')!.left).toBeCloseTo(70 - 18, 0);
  expect(at.get('48')!.right).toBeCloseTo(70, 0);
});
