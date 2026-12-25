import { expect, test } from '@playwright/test';
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { line, sectionMarkDocx, SINGLE } from './docx-section-mark-fixture.js';

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}) } });

/** On each page, the box in points from the top left that the middle of the red lines spans, and their width. */
async function redBoxes(pdf: Uint8Array) {
  const task = getDocument({ data: new Uint8Array(pdf), verbosity: 0 });
  try {
    const document = await task.promise, pages: Array<number[] | null> = [];
    for (let number = 1; number <= document.numPages; number++) {
      const list = await (await document.getPage(number)).getOperatorList(), saved: Array<[number[], string, number]> = [];
      let matrix = [1, 0, 0, 1, 0, 0], colour = '', width = 0, bounds: number[] | null = null;
      list.fnArray.forEach((op, index) => {
        const args = list.argsArray[index];
        if (op === OPS.save) saved.push([matrix, colour, width]);
        else if (op === OPS.restore) [matrix, colour, width] = saved.pop()!;
        else if (op === OPS.setStrokeRGBColor) colour = String(args[0]).toLowerCase();
        else if (op === OPS.setLineWidth) width = args[0];
        else if (op === OPS.setGState) width = args[0].find(([key]: [string]) => key === 'LW')?.[1] ?? width;
        else if (op === OPS.transform) {
          const [a, , , d, e, f] = args, [A, B, C, D, E, F] = matrix;
          matrix = [A * a, B, C, D * d, A * e + E, D * f + F];
        } else if (op === OPS.constructPath && args[0] === OPS.stroke && colour === '#ff0000') {
          const [x1, y1, x2, y2] = Array.from(args[2] as ArrayLike<number>);
          const xs = [x1, x2].map(x => matrix[0] * x + matrix[4]), ys = [y1, y2].map(y => 792 - (matrix[3] * y + matrix[5]));
          bounds = [Math.min(bounds?.[0] ?? 1e9, ...xs), Math.min(bounds?.[1] ?? 1e9, ...ys),
            Math.max(bounds?.[2] ?? 0, ...xs), Math.max(bounds?.[3] ?? 0, ...ys), Math.abs(width * matrix[0])];
        }
      });
      pages.push(bounds && (bounds as number[]).map(value => Math.round(value * 10) / 10));
    }
    return pages;
  } finally { await task.destroy(); }
}

const section = (borders: string) => `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${borders}</w:sectPr>`;
const borders = (attributes: string, space: number) => `<w:pgBorders ${attributes}>${['top', 'left', 'bottom', 'right'].map(side =>
  `<w:${side} w:val="single" w:sz="12" w:space="${space}" w:color="FF0000"/>`).join('')}</w:pgBorders>`;

for (const [name, attributes, space, expected] of [
  // The lines' ends reach their outer edge, half a line past the middle of the lines they meet.
  ['24pt from the paper', 'w:offsetFrom="page"', 24, [24, 24, 588, 768, 1.5]],
  ['4pt from the text', '', 4, [66.5, 66.5, 545.5, 725.5, 1.5]],
] as const) test(`page borders print ${name}, in their own section and at their own width`, async ({ browser }) => {
  test.setTimeout(120_000);
  const body = `<w:p><w:pPr>${SINGLE}${section('')}</w:pPr><w:r><w:t>Plain</w:t></w:r></w:p>${line('Framed')}`;
  const result = await renderDocxArtifacts(sectionMarkDocx(body, section(borders(attributes, space))), { browser, outputs: ['pdf'],
    reviewProfile: 'final', commentProfile: 'hidden', timeoutMs: 120_000 });
  expect(await redBoxes(result.pdf!)).toEqual([null, expected]);
});
