import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';
import { balloonDocx, commented } from './docx-markup-balloons-fixture.js';

/** Pages that face each other (w:mirrorMargins): on even pages the left and right margins trade places. The page here
 * is 200pt wide with 40pt at the left and 20pt at the right. */
const bundle = fileURLToPath(new URL('../dist/pagination.bundle.js', import.meta.url));

/** The left edge, in points on its page, of each page's text, header, picture and second section. */
async function layout(page: import('@playwright/test').Page, attributes: string, body: string, section = '', story = '<p>head</p>') {
  const dimensions = (left: number, right: number) => `data-page-width="200" data-page-height="100" data-content-width="${200 - left - right}"
    data-content-height="60" data-margin-top="20" data-margin-bottom="20" data-margin-left="${left}" data-margin-right="${right}" data-header-height="4" data-footer-height="4"`;
  await page.setContent(`<!doctype html><style>#staging,#output{font:10pt/12pt 'Courier New'}p{margin:0}</style><div id="staging" ${attributes}>
    <div id="pagination-hf-registry" style="display:none"><div data-section="0" data-hf-type="header-default">${story}</div></div>
    <section data-section-index="0" ${dimensions(40, 20)} ${section}>${body}</section>
    <section data-section-index="1" data-section-type="continuous" ${dimensions(50, 30)}><p>inner</p></section></div><div id="output"></div>`);
  await page.addScriptTag({ path: bundle });
  return page.evaluate(() => {
    new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'), document.getElementById('output'),
      { showPageNumbers: false }).paginate();
    return Array.from(document.querySelectorAll<HTMLElement>('#output .page-box'), box => {
      const origin = box.getBoundingClientRect(), scale = origin.width / 200, found: Record<string, number> = {};
      for (const element of Array.from(box.querySelectorAll<HTMLElement>('p,.anchor'))) {
        const text = document.createRange();
        text.selectNodeContents(element);
        found[element.textContent!] = Math.round((text.getBoundingClientRect().left - origin.left) / scale);
      }
      return found;
    });
  });
}
const pages = (count: number) => Array.from({ length: count }, (_, i) => `<p ${i ? 'data-page-break-before="true"' : ''}>p${i + 1}</p>`).join('');
const MIRROR = 'data-docx-mirror-margins="true"';

test('facing pages swap their side margins', async ({ page }) => {
  expect(await layout(page, MIRROR, pages(3))).toEqual([{ head: 40, p1: 40 }, { head: 20, p2: 20 }, { head: 40, p3: 40, inner: 50 }]);
});

const at = (name: string, place: string) => `<div align="left" data-docx-table-h-anchor="page" ${place}><table style="width:30pt;border-collapse:collapse"><tr><td style="padding:0"><p>${name}</p></td></tr></table></div>`;
for (const [name, place, odd, even] of [['at a distance from the paper', 'data-docx-table-h-offset="10"', 10, 10],
  ['at the right of the paper', 'data-docx-table-h-align="right"', 170, 170], ['at the outside of the paper', 'data-docx-table-h-align="outside"', 170, 0]] as const)
  test(`a floating table ${name} stands there on both facing pages`, async ({ page }) => {
    const body = `<p>p1</p>${at('t1', place)}<p data-page-break-before="true">p2</p>${at('t2', place)}<p data-page-break-before="true">p3</p>`;
    expect(await layout(page, MIRROR, body, '', at('head', place))).toEqual([{ head: odd, p1: 40, t1: odd }, { head: even, p2: 20, t2: even }, { head: odd, p3: 40, inner: 50 }]);
  });

test('a floating table half as wide as its place keeps that width on both facing pages', async ({ page }) => {
  const half = (name: string) => at(name, 'data-docx-table-h-offset="10"').replace('width:30pt', 'width:50%');
  await layout(page, MIRROR, `<p>p1</p>${half('t1')}<p data-page-break-before="true">p2</p>${half('t2')}`, '', half('head'));
  const widths = await page.locator('#output table').evaluateAll(tables => tables.map(table => Math.round(table.getBoundingClientRect().width * 0.75)));
  expect(widths).toEqual([85, 85, 85, 85]);
});

test('a section that shares an even page swaps its own margins', async ({ page }) => {
  expect(await layout(page, MIRROR, pages(2))).toEqual([{ head: 40, p1: 40 }, { head: 20, p2: 20, inner: 30 }]);
});

test('the page number decides which pages are even', async ({ page }) => {
  expect(await layout(page, MIRROR, pages(3), 'data-page-num-start="2"')).toEqual([{ head: 20, p1: 20 }, { head: 40, p2: 40 }, { head: 20, p3: 20, inner: 30 }]);
});

test('pages that do not face each other keep their margins', async ({ page }) => {
  expect(await layout(page, '', pages(2))).toEqual([{ head: 40, p1: 40 }, { head: 40, p2: 40, inner: 50 }]);
});

test('text beside a header frame placed on the paper clears it on both sides of the sheet', async ({ page }) => {
  const frame = `<div data-docx-frame-container="true" style="position:relative;height:0"><div data-docx-frame-exclusion="true" style="float:left">
    <div data-docx-text-frame="true" data-docx-frame-h-anchor="page" data-docx-frame-v-anchor="text" data-docx-frame-yalign="inline"
      style="position:relative;display:flow-root;width:80pt;height:60pt;margin-left:0"><p>frame</p></div></div></div><p>head</p>`;
  const found = await layout(page, MIRROR, pages(3), '', frame);
  expect(found.map(({ frame, head }) => [frame, head])).toEqual([[0, 80], [0, 80], [0, 80]]);
  expect([found[0].p1, found[1].p2, found[2].p3]).toEqual([80, 80, 80]);
});

for (const placement of ['margin', 'balloons'] as const) for (const mirror of [true, false]) {
  test(`comments printed after the document ${mirror ? 'swap' : 'keep'} the margins of their own pages (${placement})`, async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true);
    await page.addScriptTag({ url: '/pagination.bundle.js' });
    const ids = Array.from({ length: placement === 'margin' ? 3 : 25 }, (_, id) => id);
    const bytes = balloonDocx({
      body: '<w:p><w:r><w:t>First page</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page</w:t></w:r></w:p>' +
        ids.map(id => `<w:p>${commented(id, `Section ${id}`)}</w:p>`).join(''),
      comments: ids.map(id => ({ id, author: 'Ines Moreau', initials: 'IM',
        text: `${id}: Confirm the long-stop date before signing. `.repeat(placement === 'margin' ? 90 : 12) })),
    });
    const lefts = await page.evaluate(({ bytes, placement, mirror }) => {
      const html: string = (window as any).Docxodus.DocumentConverter.ConvertDocxToHtmlComplete(
        new Uint8Array(bytes), 'Facing pages', 'docx-', false, '', 2, 'comment-',
        1, 1, 'page-', false, 0, 'annot-', false, true, true, true, true, false, null, false, 1);
      const parsed = new DOMParser().parseFromString(html, 'text/html');
      if (mirror) parsed.querySelector<HTMLElement>('#pagination-staging')!.dataset.docxMirrorMargins = 'true';
      for (const section of Array.from(parsed.querySelectorAll<HTMLElement>('[data-section-index]'))) {
        section.dataset.marginLeft = '90';
        section.dataset.marginRight = '54';
      }
      document.head.insertAdjacentHTML('beforeend', parsed.head.innerHTML);
      document.body.innerHTML = '<div id="host"></div>';
      const host = document.querySelector<HTMLElement>('#host')!;
      (window as any).DocxodusPagination.paginateHtml(parsed.body.innerHTML, host, { showPageNumbers: false,
        commentColumnPlacement: placement, ...(placement === 'margin' ? { commentOverflow: 'appendix' } : { balloonOverflow: 'appendix' }) });
      return Array.from(host.querySelectorAll<HTMLElement>('.page-box'),
        box => parseFloat((box.querySelector<HTMLElement>('.page-balloon-appendix') ?? box.querySelector<HTMLElement>('.page-content'))!.style.left));
    }, { bytes: Array.from(bytes), placement, mirror });
    expect(lefts.length).toBeGreaterThan(3);
    expect(lefts).toEqual(lefts.map((_, index) => mirror && index % 2 ? 54 : 90));
  });
}
