import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';

/** Pages that face each other (w:mirrorMargins): on even pages the left and right margins trade places. The page here
 * is 200pt wide with 40pt at the left and 20pt at the right. */
const bundle = fileURLToPath(new URL('../dist/pagination.bundle.js', import.meta.url));

/** The left edge, in points on its page, of each page's text, header, picture and second section. */
async function layout(page: import('@playwright/test').Page, attributes: string, body: string, section = '') {
  const dimensions = (left: number, right: number) => `data-page-width="200" data-page-height="100" data-content-width="${200 - left - right}"
    data-content-height="60" data-margin-top="20" data-margin-bottom="20" data-margin-left="${left}" data-margin-right="${right}" data-header-height="4" data-footer-height="4"`;
  await page.setContent(`<!doctype html><style>#staging,#output{font:10pt/12pt 'Courier New'}p{margin:0}</style><div id="staging" ${attributes}>
    <div id="pagination-hf-registry" style="display:none"><div data-section="0" data-hf-type="header-default"><p>head</p></div></div>
    <section data-section-index="0" ${dimensions(40, 20)} ${section}>${body}</section>
    <section data-section-index="1" data-section-type="continuous" ${dimensions(50, 30)}><p>inner</p></section></div><div id="output"></div>`);
  await page.addScriptTag({ path: bundle });
  return page.evaluate(() => {
    new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'), document.getElementById('output'),
      { showPageNumbers: false }).paginate();
    return Array.from(document.querySelectorAll<HTMLElement>('#output .page-box'), box => {
      const origin = box.getBoundingClientRect(), scale = origin.width / 200, found: Record<string, number> = {};
      for (const element of Array.from(box.querySelectorAll<HTMLElement>('p,.anchor')))
        found[element.textContent!] = Math.round((element.getBoundingClientRect().left - origin.left) / scale);
      return found;
    });
  });
}
const pages = (count: number) => Array.from({ length: count }, (_, i) => `<p ${i ? 'data-page-break-before="true"' : ''}>p${i + 1}</p>`).join('');
const MIRROR = 'data-docx-mirror-margins="true"';

test('facing pages swap their side margins', async ({ page }) => {
  expect(await layout(page, MIRROR, pages(3))).toEqual([{ head: 40, p1: 40 }, { head: 20, p2: 20 }, { head: 40, p3: 40, inner: 50 }]);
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
