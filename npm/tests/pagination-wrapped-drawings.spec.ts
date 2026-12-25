import { expect, test, type Page } from '@playwright/test';
import { wrappedDrawing as drawing, wrappedDrawingDocx, wrappingParagraph as paragraph, wrappingTabs as tabs,
  wrappingWords as words, type WrappedDrawing } from './docx-wrapped-drawing-fixture.js';

interface Line { page: number; top: number; spans: Array<[left: number, right: number]> }

/** Every line of the body's text in points from the paper's corner, with the parts of the column its words fill. */
async function layOut(page: Page, bytes: Uint8Array, scale = 1) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true);
  await page.addScriptTag({ url: '/pagination.bundle.js' });
  return page.evaluate(({ bytes, scale }) => {
    const html = (window as any).Docxodus.DocumentConverter.ConvertDocxToHtmlComplete(new Uint8Array(bytes), 'Document', 'docx-', true, '', -1,
      'comment-', 1, 1, 'page-', false, 0, 'annot-', false, false, false, false, false) as string;
    if (html.startsWith('{')) throw new Error(html);
    document.body.innerHTML = '<main id="fixture"></main>';
    (window as any).DocxodusPagination.paginateHtml(html, document.getElementById('fixture'), { showPageNumbers: false, pageGap: 0, scale });
    const lines: Array<{ page: number; top: number; spans: Array<[number, number]> }> = [], objects: number[][] = [], text: string[] = [];
    document.querySelectorAll<HTMLElement>('#fixture .page-box').forEach((sheet, index) => {
      const corner = sheet.getBoundingClientRect();
      const inPoints = (box: DOMRect) => [box.left - corner.left, box.top - corner.top, box.right - corner.left, box.bottom - corner.top].map(v => v * .75 / scale);
      for (const object of Array.from(sheet.querySelectorAll('img,[data-docx-drawing-anchor]:not(:has(img))'))) objects.push(inPoints(object.getBoundingClientRect()));
      const rows = new Map<number, Array<[number, number]>>();
      const walker = document.createTreeWalker(sheet.querySelector('.page-content')!, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.textContent!.matchAll(/\S+/g)) {
        const range = document.createRange(); range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length);
        const [left, top, right, bottom] = inPoints(range.getBoundingClientRect());
        text.push(match[0]);
        const row = Math.round((top + bottom) / 2 - 12); // Word sets text 2pt below the middle of an exact 20pt line
        rows.set(row, [...(rows.get(row) ?? []), [left, right]]);
      }
      for (const [top, parts] of [...rows].sort(([a], [b]) => a - b)) {
        const spans: Array<[number, number]> = [];
        for (const [left, right] of parts.sort(([a], [b]) => a - b))
          if (spans.length && left - spans.at(-1)![1] < 20) spans.at(-1)![1] = right; else spans.push([left, right]);
        lines.push({ page: index + 1, top, spans });
      }
    });
    return { lines, objects, text: text.join(' ') };
  }, { bytes: Array.from(bytes), scale });
}

const near = (value: number, expected: number, within = 1) => expect(Math.abs(value - expected), `${value} is not ${expected}`).toBeLessThanOrEqual(within);
/** The lines' tops are 20pt apart; a line belongs to `[from, to)` by its place in the text area. */
const between = (lines: Line[], from: number, to: number) => lines.filter(line => line.page === 1 && line.top > from - 8 && line.top < to - 8);

/** Two or three words fit in 72pt, so a full part of a line ends within one word of its edge. */
function expectParts(lines: Line[], parts: Array<[left: number, right: number]>) {
  expect(lines.length).toBeGreaterThan(0);
  for (const line of lines) {
    expect(line.spans, JSON.stringify(line)).toHaveLength(parts.length);
    parts.forEach(([left, right], index) => {
      near(line.spans[index][0], left);
      expect(line.spans[index][1]).toBeLessThanOrEqual(right + 0.5);
      expect(line.spans[index][1]).toBeGreaterThan(right - 34);
    });
  }
}

const TEXT = words(100, 200), FULL: Array<[number, number]> = [[72, 540]];
const besides = (options: Partial<WrappedDrawing>) => wrappedDrawingDocx(paragraph(TEXT, drawing({ h: ['column', 0], v: ['paragraph', 0], ...options })));

for (const kind of ['picture', 'shape', 'textbox'] as const) for (const [name, h, side, parts] of [
  ['at the left edge', 'left', 'bothSides', [[201, 540]]],
  ['at the right edge', 'right', 'bothSides', [[72, 411]]],
  ['in the middle', 'center', 'bothSides', [[72, 237], [375, 540]]],
  ['in the middle with text on its left only', 'center', 'left', [[72, 237]]],
  ['in the middle with text on its right only', 'center', 'right', [[375, 540]]],
  ['nearer the left with text on its larger side', 100, 'largest', [[301, 540]]],
] as const) test(`text runs beside a ${kind} ${name}`, async ({ page }) => {
  const { lines, objects, text } = await layOut(page, besides({ kind, h: ['column', h], side }));
  // 60pt and 5pt of clearance below it reach into the fourth line, and the text goes on under it.
  expectParts(between(lines, 72, 152), parts as unknown as Array<[number, number]>);
  expectParts(between(lines, 152, 192), FULL);
  near(lines[0].top, 72);
  const left = { left: 72, center: 246, right: 420, 100: 172 }[h];
  objects[0].forEach((value, index) => near(value, [left, 72, left + 120, 132][index], 0.5));
  expect(text).toBe(TEXT);
});

test('text runs only above and below an object with top and bottom wrapping', async ({ page }) => {
  const { lines, objects } = await layOut(page, wrappedDrawingDocx(paragraph('First line'),
    paragraph(TEXT, drawing({ wrap: 'topAndBottom', h: ['column', 'center'], v: ['paragraph', 25] }))));
  near(objects[0][1], 92 + 25);
  // One line fits above the 5pt of clearance. The next one starts below the object.
  expect(lines.slice(0, 2).map(line => Math.round(line.top))).toEqual([72, 92]);
  near(lines[2].top, 92 + 25 + 60 + 5);
  expectParts(lines.slice(1, 4), FULL);
});

test('text runs along the outline of a tightly wrapped picture', async ({ page }) => {
  const { lines } = await layOut(page, besides({ wrap: 'tight', height: 120 }));
  // The outline is as wide as it is far down, so a line starts beside the widest part it touches.
  for (const line of between(lines, 72, 172)) near(line.spans[0][0], 72 + (line.top - 72 + 20) + 9, 3);
  expectParts(between(lines, 192, 232), FULL);
});

test('text fills a narrow gap beside an outline when the next word fits', async ({ page }) => {
  const { lines, text } = await layOut(page, besides({ wrap: 'diamond', h: ['column', 20], height: 120 }));
  const beside = between(lines, 72, 192);
  expect(beside).toHaveLength(6);
  // The lines beside the tips have 51pt on the left, enough for one word. Those beside the middle have 11pt.
  for (const [index, reach] of [80, 100, 120, 120, 100, 80].entries()) near(beside[index].spans.at(-1)![0], 72 + 20 + reach + 9, 2);
  for (const line of [beside[0], beside[5]]) near(line.spans[0][0], 72);
  for (const line of beside.slice(2, 4)) expect(line.spans).toHaveLength(1);
  expect(text).toBe(TEXT);
});

test('text on one side of an outline fills narrow gaps too, and never breaks a word there', async ({ page }) => {
  const { lines, text } = await layOut(page, besides({ wrap: 'diamond', h: ['column', 20], height: 120, side: 'left' }));
  // The gap is 51pt, 31pt and 11pt wide on the way to the middle. A word needs 26pt, so 15pt below the middle it fits again.
  expect(between(lines, 72, 192).map(line => Math.round(line.top))).toEqual([72, 92, 147, 167]);
  expectParts(between(lines, 72, 192), [[72, 72 + 34]]);
  // The line beside the lower tip takes two words, and the next one starts below it.
  expectParts([lines[4]], [[72, 144]]);
  expectParts(between(lines, 207, 247), FULL);
  expect(text).toBe(TEXT);
});

test('an outline with points far outside its object takes no longer to lay out', async ({ page }) => {
  const { lines, text } = await layOut(page, wrappedDrawingDocx(paragraph(TEXT, drawing({ wrap: 'tight', h: ['column', 0], v: ['paragraph', 0] })
    .replace(/y="21600"/g, 'y="2147483000"'))));
  // Its left side runs down along the text, and its slanted side leaves it at once.
  expect(new Set(lines.map(line => line.page)).size).toBe(1);
  for (const line of lines) near(line.spans[0][0], 81);
  expect(text).toBe(TEXT);
});

const wrappedFrame = '<w:p><w:pPr><w:framePr w:w="2400" w:h="800" w:hRule="exact" w:hSpace="180" w:wrap="around" w:vAnchor="text" w:yAlign="inline" w:hAnchor="page" w:x="4920"/>' +
  '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:t>Framed</w:t></w:r></w:p>';

test('text around a paragraph frame keeps its lines when an object stands further down', async ({ page }) => {
  const besideFrame = async (...after: string[]) => (await layOut(page, wrappedDrawingDocx(paragraph('First'), wrappedFrame, paragraph(TEXT), ...after)))
    .lines.filter(line => line.top > 84 && line.top < 124);
  const alone = await besideFrame(paragraph('Last'));
  expect(alone.some(line => line.spans.length > 1)).toBe(true);
  expect(await besideFrame(paragraph('Last', drawing({ h: ['column', 'center'], v: ['paragraph', 10] })))).toEqual(alone);
});

test('text runs around a paragraph frame and an object beside the same lines', async ({ page }) => {
  const { lines, text } = await layOut(page, wrappedDrawingDocx(paragraph('First'), wrappedFrame, paragraph(TEXT),
    paragraph('Last', drawing({ h: ['margin', 'left'], v: ['page', 135] }))));
  // The frame keeps 237pt to 375pt free on two lines. The picture keeps the first 129pt free from the second line on.
  const starts = between(lines, 92, 212).map(line => line.spans.map(([left]) => Math.round(left)));
  expect(starts).toEqual([[72, 375], [201, 375], [201], [201], [201], [201]]);
  expectParts(between(lines, 212, 252), FULL);
  expect(text).toBe(`First ${TEXT} Last`);
});

for (const relative of [false, true]) test(`a picture larger than the paper keeps its proportions${relative ? ' when its width is relative' : ''}`, async ({ page }) => {
  const picture = drawing({ h: ['page', 'left'], v: ['page', 'top'], wrap: 'topAndBottom', width: 468, height: 1000 });
  const wp14 = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
  const { objects: [[left, top, right, bottom]] } = await layOut(page, wrappedDrawingDocx(paragraph('Before'), paragraph('Beside', relative ? picture.replace('</wp:anchor>',
    `<wp14:sizeRelH xmlns:wp14="${wp14}" relativeFrom="margin"><wp14:pctWidth>100000</wp14:pctWidth></wp14:sizeRelH></wp:anchor>`) : picture)));
  near(bottom - top, 792);
  near(right - left, 792 * 468 / 1000);
});

test('an object placed from the page moves the text of an earlier paragraph', async ({ page }) => {
  const { lines, objects } = await layOut(page, wrappedDrawingDocx(paragraph(TEXT), paragraph('Last', drawing({ h: ['margin', 'left'], v: ['page', 120] }))));
  near(objects[0][1], 120);
  expectParts(between(lines, 72, 112), FULL);
  expectParts(between(lines, 112, 192), [[201, 540]]);
  expectParts(between(lines, 192, 232), FULL);
});

test('an object in the page margin narrows the text only by the clearance that reaches it', async ({ page }) => {
  const { lines, objects } = await layOut(page, besides({ h: ['page', 'left'], width: 70 }));
  near(objects[0][0], 0);
  expectParts(between(lines, 72, 152), [[79, 540]]);
  expectParts(between(lines, 152, 192), FULL);
});

for (const [gap, parts] of [[60, [[261, 540]]], [90, [[72, 153], [291, 540]]]] as const)
  test(`text ${parts.length > 1 ? 'fills' : 'stays out of'} a ${gap - 9}pt gap beside an object`, async ({ page }) => {
    const { lines } = await layOut(page, besides({ h: ['column', gap] }));
    expectParts(between(lines, 72, 152), parts as unknown as Array<[number, number]>);
  });

test('indents count from the object that takes the place of the column edge', async ({ page }) => {
  const { lines } = await layOut(page, wrappedDrawingDocx(paragraph(TEXT,
    drawing({ h: ['column', 'left'], v: ['paragraph', 0] }), '<w:ind w:left="720" w:hanging="360"/>')));
  expectParts(between(lines, 72, 92), [[201 + 18, 540]]);
  expectParts(between(lines, 92, 152), [[201 + 36, 540]]);
  expectParts(between(lines, 152, 192), [[72 + 36, 540]]);
});

test('a table that does not fit beside an object starts below it', async ({ page }) => {
  const table = (width: number) => `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid>
    <w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${paragraph('Cell')}</w:tc></w:tr></w:tbl>`;
  const { lines } = await layOut(page, wrappedDrawingDocx(paragraph('Beside', drawing({ h: ['column', 'left'], v: ['paragraph', 0] })), table(9360), paragraph('After')));
  expect(lines[0].spans[0][0]).toBeGreaterThan(200);
  expect(lines[1].top).toBeGreaterThanOrEqual(137 - 1);
  near(lines[2].spans[0][0], 72);
});

test('text goes on beside an object on the next page', async ({ page }) => {
  const TALL = words(100, 400);
  const { lines, objects, text } = await layOut(page, wrappedDrawingDocx(
    ...Array.from({ length: 25 }, () => paragraph('Lead')), paragraph(TALL), paragraph('End', drawing({ h: ['margin', 'right'], v: ['margin', 'top'] }))));
  const beside = lines.filter(line => line.page === 2 && line.top < 144);
  expect(objects).toHaveLength(1);
  expectParts(beside, [[72, 411]]);
  expectParts(lines.filter(line => line.page === 1).slice(25), FULL);
  expect(text).toBe('Lead '.repeat(25) + TALL + ' End');
});

test('long paragraphs, each around an object, fill their pages line by line', async ({ page }) => {
  const LONG = words(100, 400), count = 5;
  const { lines, objects, text } = await layOut(page, wrappedDrawingDocx(
    ...Array.from({ length: count }, () => paragraph(LONG, drawing({ h: ['column', 'center'], v: ['paragraph', 20] })))));
  expect(objects).toHaveLength(count);
  expect(text).toBe(Array.from({ length: count }, () => LONG).join(' '));
  const pages = Math.max(...lines.map(line => line.page));
  for (let number = 1; number <= pages; number++) {
    const tops = lines.filter(line => line.page === number).map(line => line.top);
    // 32 lines of 20pt fit on a page. Lines set on top of each other would leave the page with fewer rows, or too many.
    if (number < pages) expect(tops).toHaveLength(32);
    tops.forEach((top, index) => near(top, 72 + 20 * index));
  }
  // An object and its clearance reach from 15pt to 85pt down its paragraph, into the first five lines. The rest are whole.
  expect(lines.filter(line => line.spans.length === 2)).toHaveLength(count * 5);
});

test('an object that leaves no room for a line lies on the text', async ({ page }) => {
  const { lines, text } = await layOut(page, besides({ h: ['page', 'left'], v: ['page', 'top'], width: 612, height: 792 }));
  expect(lines.every(line => line.page === 1)).toBe(true);
  expectParts(lines.slice(0, -1), FULL);
  expect(text).toBe(TEXT);
});

for (const scale of [0.6, 1.3]) test(`a page shown at a scale of ${scale} has its text at the same places`, async ({ page }) => {
  const { lines, objects, text } = await layOut(page, besides({ h: ['column', 'center'] }), scale);
  objects[0].forEach((value, index) => near(value, [246, 72, 366, 132][index]));
  expectParts(between(lines, 72, 152), [[72, 237], [375, 540]]);
  expectParts(between(lines, 152, 192), FULL);
  expect(text).toBe(TEXT);
});

test('a page has room for the lines a later object adds to its first paragraph', async ({ page }) => {
  // Two lines without the object, three beside it.
  const first = words(100, 32), rows = Array.from({ length: 40 }, (_, i) => `r${200 + i}`);
  const { lines, text } = await layOut(page, wrappedDrawingDocx(paragraph(first),
    paragraph(rows[0], drawing({ h: ['column', 'left'], v: ['margin', 0] })), ...rows.slice(1).map(row => paragraph(row))));
  expect(text).toBe([first, ...rows].join(' '));
  expect(lines.filter(line => line.spans[0][1] > 240)).toHaveLength(3);
  // 648pt hold 32 lines of 20pt.
  const onFirst = lines.filter(line => line.page === 1);
  expect(onFirst).toHaveLength(32);
  near(onFirst.at(-1)!.top, 72 + 31 * 20);
});

test('words too long for the room beside an outline go below it whole', async ({ page }) => {
  const LONG = Array.from({ length: 12 }, (_, i) => `${'supplementary'.repeat(5)}${i}`).join(' ');
  const { lines, text } = await layOut(page, wrappedDrawingDocx(paragraph(LONG,
    drawing({ wrap: 'tight', h: ['column', 'center'], v: ['paragraph', 0], height: 200 }))));
  expect(text).toBe(LONG);
  for (const line of lines) for (const [left, right] of line.spans) expect(right - left).toBeGreaterThan(300);
  expect(lines[0].top).toBeGreaterThan(72 + 200 - 10);
});

test('an object without wrapping leaves the text alone', async ({ page }) => {
  const { lines } = await layOut(page, besides({ wrap: 'none' }));
  expectParts(lines.slice(0, -1), FULL);
});

for (const [name, stop, start, end] of [['left', 216, 288, 0], ['right', 468, 0, 540]] as const) for (const scale of [1, 1.3])
  test(`text beside an object stays on its ${name} tab stop, which counts from the column, at a scale of ${scale}`, async ({ page }) => {
    const lines = (object: string) => Array.from({ length: 6 }, (_, line) => tabs(`Item ${line}\tValue`, [[name, stop]], line ? '' : object));
    const { lines: found } = await layOut(page, wrappedDrawingDocx(...lines(drawing({ h: ['column', 0], v: ['paragraph', 0] }))), scale);
    expect(found).toHaveLength(6);
    found.forEach(({ top, spans }, line) => {
      near(top, 72 + line * 20);
      expect(spans).toHaveLength(2);
      near(spans[0][0], line < 4 ? 201 : 72);
      if (start) near(spans[1][0], start); else near(spans[1][1], end);
    });
  });

test('an object placed from the page moves the start of an earlier line, not the text on its tab stop', async ({ page }) => {
  const { lines } = await layOut(page, wrappedDrawingDocx(tabs('Item 0\tValue', [['left', 216]]), tabs('Item 1\tValue', [['left', 216]]),
    paragraph('End', drawing({ h: ['page', 72], v: ['page', 100], height: 20 }))));
  expect(lines.map(({ spans }) => spans.map(([left]) => Math.round(left)))).toEqual([[72, 288], [201, 288], [201]]);
});

test('a line with a tab goes below an object that has room for text on both sides', async ({ page }) => {
  const { lines } = await layOut(page, wrappedDrawingDocx(tabs('Item\tValue', [['left', 320]], drawing({ h: ['column', 170], v: ['paragraph', 0] }))));
  expect(lines.map(({ spans }) => spans.map(([left]) => Math.round(left)))).toEqual([[72, 392]]);
  expect(lines[0].top).toBeGreaterThan(132);
});
