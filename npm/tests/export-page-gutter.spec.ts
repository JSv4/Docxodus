import { expect, test } from '@playwright/test';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { line, sectionMarkDocx, SINGLE } from './docx-section-mark-fixture.js';

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}) } });

/** Letter paper, 72pt margins but 54pt at the right, and a 36pt gutter. */
const section = (extra = '') => `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1080" w:bottom="1440"
  w:left="1440" w:header="720" w:footer="720" w:gutter="720"/>${extra}</w:sectPr>`;
const page = (name: string) => line(name, `<w:pageBreakBefore/>${SINGLE}`) + line(`${name}End`, `${SINGLE}<w:jc w:val="right"/>`);

/** Where each word starts and ends across its page, and its baseline from the top, in points. */
async function words(pdf: Uint8Array) {
  const task = getDocument({ data: new Uint8Array(pdf), verbosity: 0 }), found = new Map<string, { left: number; right: number; top: number }>();
  try {
    const document = await task.promise;
    for (let number = 1; number <= document.numPages; number++)
      for (const item of (await (await document.getPage(number)).getTextContent()).items)
        if ('str' in item && item.str.trim()) found.set(item.str.trim(), { left: item.transform[4], right: item.transform[4] + item.width, top: 792 - item.transform[5] });
    return found;
  } finally { await task.destroy(); }
}

for (const [name, extra, settings, [first, second]] of [
  // The text runs from its left edge to its right one; the baseline is that of a first line 72pt from the paper.
  ['at the left', '', '', [[108, 558, 0], [108, 558, 0]]],
  ['at the right', '<w:rtlGutter/>', '', [[72, 522, 0], [72, 522, 0]]],
  ['at the top', '', '<w:gutterAtTop/>', [[72, 558, 36], [72, 558, 36]]],
  ['between facing pages', '', '<w:mirrorMargins/>', [[108, 558, 0], [54, 504, 0]]],
] as const) test(`a page gutter ${name} moves the printed text`, async ({ browser }) => {
  test.setTimeout(120_000);
  const print = async (final: string, settings: string) => words((await renderDocxArtifacts(sectionMarkDocx(line('Lead') + page('One') + page('Two'), final, 15, settings),
    { browser, outputs: ['pdf'], reviewProfile: 'final', commentProfile: 'hidden', timeoutMs: 120_000 })).pdf!);
  const found = await print(section(extra), settings), top = (await print(section().replace('w:gutter="720"', 'w:gutter="0"'), '')).get('One')!.top;
  // "Lead" takes page 1, so page "One" is even and page "Two" odd.
  for (const [word, [left, right, down]] of [['One', second], ['Two', first]] as const) {
    expect(Math.abs(found.get(word)!.left - left), `${word} left`).toBeLessThan(1);
    expect(Math.abs(found.get(`${word}End`)!.right - right), `${word} right`).toBeLessThan(1);
    expect(Math.abs(found.get(word)!.top - top - down), `${word} top`).toBeLessThan(1);
  }
});
