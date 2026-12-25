import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';

/**
 * Page borders (w:pgBorders) on a 228pt by 240pt page with 24pt margins, a header 10pt from the paper's top and a
 * footer 8pt from its foot. Lines read as `x1,y1 x2,y2 width`, in points from the paper's corner, along their middle.
 */
const bundle = fileURLToPath(new URL('../dist/pagination.bundle.js', import.meta.url));

async function lines(page: import('@playwright/test').Page, attributes: string, { pages = 1, stories = false } = {}) {
  const story = (kind: string) => `<div data-section="0" data-hf-type="${kind}-default"><p>${kind}</p></div>`;
  await page.setContent(`<!doctype html><style>#staging,#output{font:10pt/12pt 'Courier New'}p{margin:0}</style><div id="staging">
    ${stories ? `<div id="pagination-hf-registry" style="display:none">${story('header')}${story('footer')}</div>` : ''}
    <section data-section-index="0" data-page-width="228" data-page-height="240" data-content-width="180" data-content-height="192"
      data-margin-top="24" data-margin-bottom="24" data-margin-left="24" data-margin-right="24" data-header-height="10" data-footer-height="8"
      ${attributes}>${'<p data-page-break-before="true">Text</p>'.repeat(pages)}</section></div><div id="output"></div>`);
  await page.addScriptTag({ path: bundle });
  return page.evaluate(() => {
    new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'), document.getElementById('output'),
      { showPageNumbers: false }).paginate();
    return Array.from(document.querySelectorAll<HTMLElement>('#output .page-box'), box => {
      const origin = box.getBoundingClientRect(), scale = origin.width / 228;
      return Array.from(box.querySelectorAll('line'), line => {
        const matrix = line.getScreenCTM()!, at = (end: 1 | 2) => new DOMPoint(line[`x${end}`].baseVal.value, line[`y${end}`].baseVal.value).matrixTransform(matrix);
        const point = ({ x, y }: DOMPoint) => [x - origin.left, y - origin.top].map(value => Math.round(value / scale * 100) / 100).join(',');
        return `${point(at(1))} ${point(at(2))} ${line.getAttribute('stroke-width')}`;
      });
    });
  });
}
const box = (value: string) => ['top', 'right', 'bottom', 'left'].map(side => `data-page-border-${side}="${value}"`).join(' ');

for (const [name, attributes, options, expected] of [
  ['from the page, to the outer edge', `data-page-borders="page allPages front header footer" ${box('6 2 solid red')}`, {},
    ['6,7 222,7 2', '221,6 221,234 2', '6,233 222,233 2', '7,6 7,234 2']],
  ['from the text, to the inner edge', `data-page-borders="text allPages front header footer" ${box('4 2 solid red')}`, {},
    ['18,19 210,19 2', '209,18 209,222 2', '18,221 210,221 2', '19,18 19,222 2']],
  ['from the text, around the header and footer', `data-page-borders="text allPages front header footer" ${box('4 2 solid red')}`, { stories: true },
    ['18,5 210,5 2', '209,4 209,238 2', '18,237 210,237 2', '19,4 19,238 2']],
  ['from the text, inside the header and footer', `data-page-borders="text allPages front" ${box('4 2 solid red')}`, { stories: true },
    ['18,19 210,19 2', '209,18 209,222 2', '18,221 210,221 2', '19,18 19,222 2']],
  ['as two lines', `data-page-borders="page allPages front" data-page-border-left="6 1 double red"`, {}, ['6.5,24 6.5,216 1', '8.5,24 8.5,216 1']],
  ['as two lines around the page', `data-page-borders="page allPages front" ${box('6 1 double red')}`, {},
    ['6,6.5 222,6.5 1', '8,8.5 220,8.5 1', '221.5,6 221.5,234 1', '219.5,8 219.5,232 1',
      '6,233.5 222,233.5 1', '8,231.5 220,231.5 1', '6.5,6 6.5,234 1', '8.5,8 8.5,232 1']],
  ['as two lines of another width beside', `data-page-borders="page allPages front" data-page-border-top="6 1 double red" data-page-border-left="6 3 double red"`, {},
    ['6,6.5 204,6.5 1', '12,8.5 204,8.5 1', '7.5,6 7.5,216 3', '13.5,8 13.5,216 3']],
  ['as two lines beside one', `data-page-borders="page allPages front" data-page-border-top="6 1 double red" data-page-border-left="6 3 solid red"`, {},
    ['6,6.5 204,6.5 1', '6,8.5 204,8.5 1', '7.5,6 7.5,216 3']],
  ['on one side, between the margins', `data-page-borders="page allPages front" data-page-border-top="6 2 solid red"`, {}, ['24,7 204,7 2']],
] as Array<[string, string, { stories?: boolean }, string[]]>) test(`a page border is drawn ${name}`, async ({ page }) => {
  expect(await lines(page, attributes, options)).toEqual([expected]);
});

for (const [display, expected] of [['allPages', [4, 4, 4]], ['firstPage', [4, 0, 0]], ['notFirstPage', [0, 4, 4]]] as const)
  test(`page borders for ${display} are on those pages of the section`, async ({ page }) => {
    const drawn = await lines(page, `data-page-borders="page ${display} front" ${box('6 2 solid red')}`, { pages: 3 });
    expect(drawn.map(page => page.length)).toEqual(expected);
  });

test('a margin comment lies on top of the page border it crosses', async ({ page }) => {
  await page.setContent(`<!doctype html><style>#staging{font:10pt/12pt 'Courier New'}p{margin:0}</style><div id="staging">
    <div id="pagination-comment-margin-registry" style="display:none"><div class="comment-margin-note" data-comment-id="0">Note</div></div>
    <section data-section-index="0" data-page-width="228" data-page-height="240" data-content-width="152" data-content-height="192"
      data-margin-top="24" data-margin-bottom="24" data-margin-left="24" data-margin-right="52"
      data-page-borders="text allPages front" ${box('8 2 solid red')}><p><span data-comment-id="0">Text</span></p></section></div><div id="output"></div>`);
  await page.addScriptTag({ path: bundle });
  const top = await page.evaluate(() => {
    new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'), document.getElementById('output')).paginate();
    const lines = document.querySelector<SVGElement>('#output svg')!, note = document.querySelector('#output .comment-margin-note')!.getBoundingClientRect();
    lines.style.pointerEvents = 'auto';
    const right = lines.querySelectorAll('line')[1].getBoundingClientRect();
    const at = (y: number) => document.elementFromPoint(right.left, y)!.closest('svg, .comment-margin-note')!.nodeName;
    return [at(note.top + note.height / 2), at(right.bottom - 9)];
  });
  expect(top).toEqual(['DIV', 'svg']);
});

test('a border in front lies on top of the header, the text and the footer', async ({ page }) => {
  await lines(page, `data-page-borders="page allPages front" data-page-border-left="30 8 solid red"`, { stories: true });
  expect(await page.evaluate(() => {
    const line = document.querySelector<SVGElement>('#output line')!, x = line.getBoundingClientRect().left + 2;
    line.closest('svg')!.style.pointerEvents = 'auto';
    return ['.page-header', '.page-content', '.page-footer'].map(story => {
      const text = document.querySelector(`#output ${story} p`)!.getBoundingClientRect();
      return document.elementFromPoint(x, text.top + text.height / 2)!.closest('svg, p')!.nodeName;
    });
  })).toEqual(['svg', 'svg', 'svg']);
});

test('a page without borders gets no lines', async ({ page }) => { expect(await lines(page, '')).toEqual([[]]); });
