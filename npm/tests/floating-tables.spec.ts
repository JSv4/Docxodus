import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';

/**
 * A floating table (w:tblpPr) stands at its own place on the page and the text goes around it. The pages below
 * are sixteen 12pt lines high inside 24pt margins, so every place reads as `line:text`, counted from the body's top.
 */
const bundle = fileURLToPath(new URL('../dist/pagination.bundle.js', import.meta.url));
type Place = Partial<Record<'h' | 'hAlign' | 'hOffset' | 'v' | 'vAlign' | 'vOffset' | 'above' | 'style', string | number>>;

/** A paragraph of `lines` lines named a1, a2 … */
const p = (name: string, lines = 1, attributes = '') => `<p data-widow-control="true" ${attributes}>${
  Array.from({ length: lines }, (_, i) => name + (i + 1)).join('<br>')}</p>`;
/** A table of `rows` one-line rows named t1, t2 … */
const table = (place: Place, rows = 2, name = 't') => `<div align="left" data-docx-table-h-anchor="${place.h ?? 'text'}"
  data-docx-table-v-anchor="${place.v ?? 'text'}" ${(['hAlign', 'hOffset', 'vAlign', 'vOffset', 'above'] as const)
    .filter(key => place[key] !== undefined).map(key => `data-docx-table-${key.replace(/^([hv])(.)/, (_, axis, first) => `${axis}-${first.toLowerCase()}`)}="${place[key]}"`).join(' ')}>
  <table data-docx-fixed-width="true" style="${place.style ?? 'width:180pt'}">${Array.from({ length: rows }, (_, i) => `<tr><td>${name}${i + 1}</td></tr>`).join('')}</table></div>`;

async function layout(page: import('@playwright/test').Page, body: string, fragmentParagraphs = true, attributes = '') {
  await page.setContent(`<!doctype html><style>#staging,#output{font:10pt/12pt 'Courier New'}p{margin:0}table{border-collapse:collapse}td{padding:0}</style>
    <div id="staging"><div id="pagination-footnote-registry" style="display:none"><div class="footnote-item" data-footnote-id="f1">
      <span class="footnote-number">1</span><div class="footnote-content"><p>note</p></div></div></div>
    <section data-section-index="0" data-page-width="228" data-page-height="240" data-content-width="180" data-content-height="192"
      data-margin-top="24" data-margin-bottom="24" data-margin-left="24" data-margin-right="24" ${attributes}>${body}</section></div><div id="output"></div>`);
  await page.addScriptTag({ path: bundle });
  return page.evaluate(fragment => {
    new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'), document.getElementById('output'),
      { showPageNumbers: false, fragmentParagraphs: fragment, fragmentTables: true }).paginate();
    return Array.from(document.querySelectorAll<HTMLElement>('#output .page-box'), box => {
      const origin = box.getBoundingClientRect(), scale = origin.width / 228, found: Array<[number, number, string]> = [];
      const walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT), range = document.createRange();
      for (let text = walker.nextNode(); text; text = walker.nextNode()) {
        if (!/^[a-z]\d+$/.test(text.textContent!)) continue;
        range.selectNodeContents(text);
        const rect = range.getBoundingClientRect(), y = (rect.top + rect.bottom) / 2 - origin.top;
        found.push([Math.round(((y / scale - 24) / 12 - 0.5) * 10) / 10, Math.round((rect.left - origin.left) / scale), text.textContent!]);
      }
      return found.sort((a, b) => a[0] - b[0]).map(([y, x, text]) => ({ y, x, text }));
    });
  }, fragmentParagraphs);
}
const lines = (pages: Awaited<ReturnType<typeof layout>>) => pages.map(page => page.map(({ y, text }) => `${y}:${text}`).join(' '));

const long = p('b', 5);
for (const [name, body, expected] of [
  ['at the text, the text after it follows', p('a') + table({}) + long, ['0:a1 1:t1 2:t2 3:b1 4:b2 5:b3 6:b4 7:b5']],
  ['a little lower, no line fits above', p('a') + table({ vOffset: 6 }) + long, ['0:a1 1.5:t1 2.5:t2 3.5:b1 4.5:b2 5.5:b3 6.5:b4 7.5:b5']],
  ['one line lower, one line goes above', p('a') + table({ vOffset: 18 }) + long, ['0:a1 1:b1 2.5:t1 3.5:t2 4.5:b2 5.5:b3 6.5:b4 7.5:b5']],
  ['with a distance above, the line does not fit', p('a') + table({ vOffset: 18, above: 9 }) + long, ['0:a1 2.5:t1 3.5:t2 4.5:b1 5.5:b2 6.5:b3 7.5:b4 8.5:b5']],
  ['below several paragraphs', p('a') + table({ vOffset: 54 }) + p('b') + p('c') + p('d', 3) + p('e'),
    ['0:a1 1:b1 2:c1 3:d1 4:d2 5.5:t1 6.5:t2 7.5:d3 8.5:e1']],
  ['a line higher, the line before it goes behind', p('a') + p('c') + table({ vOffset: -12 }) + p('b'), ['0:a1 1:t1 2:t2 3:c1 4:b1']],
  ['at a place on the page above its paragraph', p('a', 6) + table({ v: 'page', vOffset: 48 }) + p('b'),
    ['0:a1 1:a2 2:t1 3:t2 4:a3 5:a4 6:a5 7:a6 8:b1']],
  ['at a place on the page below its paragraph', p('a') + table({ v: 'margin', vOffset: 60 }) + p('b', 2) + p('c'),
    ['0:a1 1:b1 2:b2 3:c1 5:t1 6:t2']],
  ['in the top margin', table({ v: 'page', vOffset: 6 }) + p('b'), ['-1.5:t1 -0.5:t2 0.5:b1']],
  ['wholly in the top margin', table({ v: 'page', vOffset: 0 }) + p('b'), ['-2:t1 -1:t2 0:b1']],
  ['wholly in the bottom margin', p('a') + table({ v: 'page', vAlign: 'bottom' }) + p('b', 17),
    [`0:a1 ${Array.from({ length: 15 }, (_, i) => `${i + 1}:b${i + 1}`).join(' ')} 16:t1 17:t2`, '0:b16 1:b17']],
  ['in the bottom margin and another above its text', p('a', 2) + table({ v: 'page', vAlign: 'bottom' }) + p('b') + table({ v: 'margin' }, 1, 'u') + p('c'),
    ['0:u1 1:a1 2:a2 3:b1 4:c1 16:t1 17:t2']],
  ['at the foot of the paper, higher than the margin', p('a') + table({ v: 'page', vAlign: 'bottom' }, 3) + p('b', 16),
    [`0:a1 ${Array.from({ length: 14 }, (_, i) => `${i + 1}:b${i + 1}`).join(' ')} 15:t1 16:t2 17:t3`, '0:b15 1:b16']],
  ['at the foot of the paper, higher than the margin, at the end', p('a') + table({ v: 'page', vAlign: 'bottom' }, 3), ['0:a1 15:t1 16:t2 17:t3']],
  ['whose only row ends below the text', p('a') + table({ v: 'page', vOffset: 210 }, 1) + p('b', 16),
    [`0:a1 ${Array.from({ length: 14 }, (_, i) => `${i + 1}:b${i + 1}`).join(' ')} 15.5:t1`, '0:b15 1:b16']],
  ['below the paper stays in the text', p('a') + table({ v: 'page', vOffset: 240 }) + p('b'), ['0:a1 1:t1 2:t2 3:b1']],
  ['at the foot of the text', p('a') + table({ v: 'margin', vAlign: 'bottom' }) + long, ['0:a1 1:b1 2:b2 3:b3 4:b4 5:b5 14:t1 15:t2']],
  ['at the middle of the text', table({ v: 'margin', vAlign: 'center' }) + p('b'), ['0:b1 7:t1 8:t2']],
  ['too long for its page', p('a') + table({ v: 'margin', vOffset: 168 }, 4) + p('b'), ['0:a1 1:b1 14:t1 15:t2', '0:t3 1:t4']],
  ['whose paragraph starts a page', p('a') + table({ vOffset: 12 }) + p('b', 1, 'data-page-break-before="true"'), ['0:a1', '0:b1 1:t1 2:t2']],
  ['whose paragraph goes to the next page', p('a', 16) + table({ v: 'margin', vOffset: 24 }) + p('b', 3),
    [Array.from({ length: 16 }, (_, i) => `${i}:a${i + 1}`).join(' '), '0:b1 1:b2 2:t1 3:t2 4:b3']],
  ['twice in a row at the text', p('a') + table({}) + table({}, 1, 'u') + p('b'), ['0:a1 1:t1 2:t2 3:u1 4:b1']],
  ['twice in a row at places on the page, the lower one first',
    p('a') + table({ v: 'margin', vOffset: 72 }) + table({ v: 'margin', vOffset: 24 }, 1, 'u') + p('b', 5),
    ['0:a1 1:b1 2:u1 3:b2 4:b3 5:b4 6:t1 7:t2 8:b5']],
  ['twice, the second above text and the first', p('a', 4) + table({ v: 'margin', vOffset: 72 }) + p('b') + table({ v: 'margin', vOffset: 12 }, 1, 'u') + p('c'),
    ['0:a1 1:u1 2:a2 3:a3 4:a4 5:b1 6:t1 7:t2 8:c1']],
  ['on the page, whose distance above reaches the text before it', p('a') + table({ v: 'margin', vOffset: 18, above: 9 }) + p('b'), ['1.5:t1 2.5:t2 3.5:a1 4.5:b1']],
  ['after a tall paragraph whose note waits for the next page',
    '<p data-keep-lines="true" style="line-height:90pt">b1<br>b2<sup data-footnote-id="f1" style="line-height:0">1</sup></p>' + table({ v: 'margin', vOffset: 12 }) + p('c'), ['3.2:b1 10.7:b2 15:t1', '0:t2 1:c1']],
  ['beside a note, which ties the text to the page', p('a', 3) + '<p>b1<sup data-footnote-id="f1" style="line-height:0">1</sup></p>' + table({ v: 'margin', vOffset: 12 }) + p('c'),
    ['0:a1 1:a2 2:a3 3:b1 4:t1 5:t2 6:c1']],
] as Array<[string, string, string[]]>) test(`a floating table ${name}`, async ({ page }) => {
  expect(lines(await layout(page, body))).toEqual(expected);
});

const cite = '<sup data-footnote-id="f1" style="line-height:0">1</sup>';
test('a table in the margin that cites a note stays in the text, and its note is printed', async ({ page }) => {
  const box = table({ v: 'page', vAlign: 'bottom' }).replace('t2</td>', `t2${cite}</td>`);
  expect(lines(await layout(page, p('a') + box + p('b')))).toEqual(['0:a1 1:t1 2:t2 3:b1']);
  await expect(page.locator('#output .page-footnotes')).toContainText('note');
});

for (const place of [{ vOffset: 0 }, { vOffset: 6 }, { vAlign: 'bottom' }])
test(`a note is kept clear of the text beside a table in the margin (${JSON.stringify(place)})`, async ({ page }) => {
  await layout(page, table({ v: 'page', ...place }) + `<p>a1${cite}</p><p style="height:0"><span style="display:block;height:400px">tall</span></p>`);
  expect(await page.evaluate(() => {
    const note = document.querySelector('#output .page-footnotes')!.getBoundingClientRect(), tall = document.querySelector('#output .page-content span')!;
    const hits = (y: number) => document.elementsFromPoint(note.left + 5, y).includes(tall);
    return { beside: hits(note.top - 5), over: hits(note.top + 5), table: document.elementsFromPoint(note.left + 5, document.querySelector('#output td')!.getBoundingClientRect().top + 3).some(e => e.localName === 'td') };
  })).toEqual({ beside: true, over: false, table: true });
});

test('text of an exact line height stands at the same height in the margin as in the text', async ({ page }) => {
  const exact = (place: Place) => table(place, 1).replace('t1', `<p style="--docx-exact-line-height:18pt;line-height:18pt">${
    [['s1', 6], ['t1', 12]].map(([text, size]) => `<span data-docx-exact-run style="vertical-align:top;font-size:${size}pt">${text}</span>`).join('')}</p>`);
  const baselines = async (place: Place) => {
    await layout(page, p('a') + exact(place) + p('b'));
    return page.evaluate(() => {
      const top = document.querySelector('#output td')!.getBoundingClientRect().top;
      return Array.from(document.querySelectorAll('#output [data-docx-exact-run]'), run => {
        const mark = document.createElement('span');
        mark.style.cssText = 'display:inline-block;width:0;height:0';
        run.append(mark);
        return Math.round(mark.getBoundingClientRect().bottom - top);
      });
    });
  };
  const inText = await baselines({});
  expect(inText[0]).toBe(inText[1]);
  expect(await baselines({ v: 'page', vAlign: 'bottom' })).toEqual(inText);
});

for (const [place, x] of [[{ hOffset: 9 }, 33], [{ hAlign: 'right' }, 44], [{ h: 'page', hOffset: 90 }, 24]] as const)
  test(`a table in a column keeps its side and its distance from the text (${JSON.stringify(place)})`, async ({ page }) => {
    const pages = await layout(page, p('a') + table({ style: 'width:60pt', ...place }) + p('b'), true, 'data-cols="2" data-col-gap="20"');
    expect(pages[0].find(line => line.text === 't1')!.x).toBe(x);
  });

test('text above a table in a column stays at its distance', async ({ page }) => {
  expect(lines(await layout(page, p('a') + table({ style: 'width:60pt', above: 6 }) + p('b') + p('c') + p('d') + p('e'), true, 'data-cols="2"'))).toEqual(['0:a1 0:b1 1:c1 1.5:t1 2:d1 2.5:t2 3:e1']);
});

test('the page view keeps the order of the document', async ({ page }) => {
  expect(lines(await layout(page, p('a') + table({ v: 'page', vOffset: 96 }) + p('b'), false))).toEqual(['0:a1 1:t1 2:t2 3:b1']);
});

for (const [place, x] of [
  [{ hOffset: 30 }, 54], [{ h: 'margin', hOffset: -6 }, 18], [{ h: 'page', hOffset: 30 }, 30],
  [{ hAlign: 'center' }, 84], [{ hAlign: 'right' }, 144], [{ h: 'page', hAlign: 'right' }, 168], [{ h: 'page', hAlign: 'left' }, 0],
  [{ hAlign: 'center', style: 'width:220pt' }, 4],
] as Array<[Place, number]>) test(`a floating table placed across the page by ${JSON.stringify(place)}`, async ({ page }) => {
  const [first] = await layout(page, table({ style: 'width:60pt', ...place }) + p('b'));
  expect(first.map(({ text, x }) => [text, x])).toEqual([['t1', x], ['t2', x], ['b1', 24]]);
});
