import { expect, test, type Page } from '@playwright/test';
import { fileURLToPath } from 'node:url';

/**
 * The page view puts the text after a tab on its stop from the browser's own text widths (src/tab-stops.ts). The pages
 * here are 360pt wide between their margins, in a font whose every character is 6pt wide, so each place can be read off:
 * `line:text@left`, in points from the margin. A paragraph states its left indent, the automatic stops' interval and its
 * own stops in twips.
 */
const bundle = fileURLToPath(new URL('../dist/pagination.bundle.js', import.meta.url));
const TAB = '<span data-docx-tab="left" style="display:inline-block;width:0;height:0"></span>';
const place = (value: string) => TAB.replace('<span', `<span data-docx-tab-place="${value}"`);
/** A paragraph with these stops. A tab character stands for a tab. */
const p = (stops: string, text: string, style = '') =>
  `<p data-docx-tab-stops="${stops}" style="${style}">${text.replace(/[^\t<>]+(?![^<]*>)/g, run => `<span>${run}</span>`).split('\t').join(TAB)}</p>`;

async function pages(page: Page, body: string, { scale = 1, header = '', columns = 1 } = {}): Promise<string[]> {
  await page.setContent(`<!doctype html><style>#staging,#output{font:10pt/12pt 'Liberation Mono'}p{margin:0;white-space:pre-wrap}td{padding:0}table{border-collapse:collapse}</style>
    <div id="staging"><div id="pagination-hf-registry" style="display:none"><div data-section="0" data-hf-type="header-default">${header}</div></div>
    <section data-section-index="0" data-page-width="420" data-page-height="240" data-content-width="360" data-content-height="180"
      data-margin-top="30" data-margin-bottom="30" data-margin-left="30" data-margin-right="30" data-header-height="6" data-footer-height="6" data-cols="${columns}" data-col-gap="40"${
      columns > 1 ? ` style="column-count: ${columns}; column-gap: 40pt;"` : ''}>${body}</section></div><div id="output"></div>`);
  await page.addScriptTag({ path: bundle });
  return page.evaluate(scale => {
    new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'), document.getElementById('output'),
      { showPageNumbers: false, fragmentParagraphs: true, scale }).paginate();
    return Array.from(document.querySelectorAll<HTMLElement>('#output .page-box'), box => {
      const paper = box.getBoundingClientRect(), k = paper.width / 420, range = document.createRange(), found: string[] = [];
      const story = box.querySelector('.page-header p') ? box.querySelector('.page-header')! : box.querySelector('.page-content')!;
      const top = story.getBoundingClientRect().top, walker = document.createTreeWalker(story, NodeFilter.SHOW_TEXT);
      for (let text = walker.nextNode(); text; text = walker.nextNode()) for (const word of text.textContent!.matchAll(/\S+/g)) {
        range.setStart(text, word.index); range.setEnd(text, word.index + word[0].length);
        const rect = range.getBoundingClientRect();
        found.push(`${Math.round(((rect.top + rect.bottom) / 2 - top) / k / 12 - 0.5)}:${word[0]}@${Math.round((rect.left - paper.left) / k - 30)}`);
      }
      return found.join(' ');
    });
  }, scale);
}

const filler = 'x'.repeat(50); // 300pt
for (const [name, body, expected] of [
  ['automatic stops, each from where the text before it ends', p('0 720', 'a1\tb1\tc1'), '0:a1@0 0:b1@36 0:c1@72'],
  ['the automatic stop after a long text', p('0 720', 'abcdefg\tb1'), '0:abcdefg@0 0:b1@72'],
  ['automatic stops after the last stop of the paragraph', p('0 720 1000', 'a1\tb1\tc1'), '0:a1@0 0:b1@50 0:c1@72'],
  ['the left indent, which is a stop', p('600 720', 'a1\tb1', 'margin-left:30pt;text-indent:-30pt'), '0:a1@0 0:b1@30'],
  ['a centered text', p('0 720 4000c', 'a1\tmiddle'), '0:a1@0 0:middle@182'],
  ['a centered and a right text', p('0 720 3600c 7200r', 'left\tmid dle\tright'), '0:left@0 0:mid@159 0:dle@183 0:right@330'],
  ['a right text and the space that ends its line', p('0 720 7200r', 'a1\tend '), '0:a1@0 0:end@342'],
  ['a centered text and the space before the next tab', p('0 720 4000c 7200r', 'a1\tmiddle \tb1'), '0:a1@0 0:middle@179 0:b1@348'],
  ['a number on its point', p('0 720 4000d', 'a1\t12.50'), '0:a1@0 0:12.50@188'],
  ['a number without a point on its last digit', p('0 720 4000d', '\t1,250%') + p('0 720 4000d', '\t(123)'), '0:1,250%@170 1:(123)@176'],
  ['words on a decimal stop to its left', p('0 720 4000d', '\tnone'), '0:none@176'],
  ['a number whose digits reach past the line, moved left', p('0 720 7000d', 'a1\t1.2345678'), '0:a1@0 0:1.2345678@306'],
  ['a centered text that reaches past the line, moved left', p('0 720 6800c', 'a1\tabcdefghij'), '0:a1@0 0:abcdefghij@300'],
  ['a tab after text that wrapped', p('0 720 4000', `${filler} ${filler}\tb1`) + p('0 720 6400', `${filler} ${filler}\tb1`),
    `0:${filler}@0 1:${filler}@0 1:b1@324 2:${filler}@0 3:${filler}@0 3:b1@320`],
  ['a tab with no stop left on the line, on the next line', p('0 1440 5000', `${filler}${'x'.repeat(8)}\tb1`), `0:${filler}xxxxxxxx@0 1:b1@250`],
  ['a stop in the right indent, whose line goes on to the margin', p('0 720 6400', 'a1\tb1 c1 d1 e1', 'margin-right:80pt'),
    '0:a1@0 0:b1@320 0:c1@338 1:d1@0 1:e1@18'],
  ['two stops in the right indent', p('0 720 6000r 7200r', 'a1\tb1\tc1', 'margin-right:80pt'), '0:a1@0 0:b1@288 0:c1@348'],
  ['an automatic stop in the right indent, on the next line', p('0 720', `${'x'.repeat(46)}\tb1`, 'margin-right:80pt'), `0:${'x'.repeat(46)}@0 1:b1@36`],
  ['a centered line, moved as a whole', p('0 720', 'a1\tb1', 'text-align:center'), '0:a1@156 0:b1@192'],
  ['a table cell with one decimal stop and no tab', `<table style="width:300pt;table-layout:fixed"><tr><td>${p('0 720 2000d', '12.5')}${p('0 720 2000d', '1.25')}</td></tr></table>`, '0:12.5@88 1:1.25@94'],
  ['the same stop outside a table, which needs a tab', p('0 720 2000d', '12.5'), '0:12.5@0'],
  ['positional tabs, whatever the stops are', `<p data-docx-tab-stops="0 720 1000">a1${place('margin c')}mid1${place('margin r')}end</p>`, '0:a1@0 0:mid1@168 0:end@342'],
  ['positional tabs between the indents', `<p data-docx-tab-stops="1200 720" style="margin:0 40pt 0 60pt">a1${place('indent c')}mid1${place('indent r')}end</p>`, '0:a1@60 0:mid1@178 0:end@302'],
  ['a positional tab whose place is behind the text, on the next line', `<p data-docx-tab-stops="0 720">${filler}${place('margin c')}mid1</p>`, `0:${filler}@0 1:mid1@168`],
] as Array<[string, string, string]>) test(`text after a tab: ${name}`, async ({ page }) => {
  expect(await pages(page, body)).toEqual([expected]);
});

test('in columns, tabs go by the width of a column', async ({ page }) => {
  const right = `<p data-docx-tab-stops="0 720">a1${place('indent r')}end</p>`;
  expect(await pages(page, right + p('0 720', `${'x'.repeat(25)}\tb1`) + p('0 720 1200r', 'a1\tb1'), { columns: 2 }))
    .toEqual([`0:a1@0 0:end@142 1:${'x'.repeat(25)}@0 2:b1@36 0:a1@200 0:b1@248`]);
});

test('a table made narrower to fit the paper has its tabs set again', async ({ page }) => {
  const cell = `<td><p data-docx-tab-stops="0 720">a1${place('margin r')}end</p></td>`;
  expect(await pages(page, `<table style="width:720pt;table-layout:fixed"><tr>${cell}${cell}</tr></table>`))
    .toEqual(['0:a1@0 0:end@162 0:a1@180 0:end@342']);
});

test('a header with a longer heading on this page has its tabs set for it', async ({ page }) => {
  const line = `<p data-docx-tab-stops="0 720 3600c"><span data-field="STYLEREF" data-field-style="H">One</span>${TAB}mid1</p>`;
  const heading = (text: string, rest = '') => `<p data-paragraph-style="H" data-styleref-text="${text}" ${rest}>${text}</p>`;
  const found = await pages(page, heading('One') + heading('y'.repeat(40), 'data-page-break-before="true"'), { header: line + line });
  expect(found[0]).toBe('0:One@0 0:mid1@168 1:One@0 1:mid1@168');
  expect(found[1]).toBe(`0:${'y'.repeat(40)}@0 0:mid1@252 1:${'y'.repeat(40)}@0 1:mid1@252`);
  // Two lines leave the body where the page has it. With the first heading's wide tabs the header would take four.
  expect(await page.locator('#output .page-content').evaluateAll(bodies => bodies.map(body => (body as HTMLElement).offsetTop))).toEqual([40, 40]);
});

test('a page shown at a scale has its text at the same places', async ({ page }) => {
  const number = `Page <span data-field="PAGE">1</span>`;
  expect(await pages(page, '<p>body</p>', { scale: 0.6, header: `<p data-docx-tab-stops="0 720 3600c 7200r">a1${TAB}${number}${TAB}end</p>` }))
    .toEqual(['0:a1@0 0:Page@162 0:1@192 0:end@342']);
});

test('a header stays on its stops when its page number grows', async ({ page }) => {
  const header = `<p data-docx-tab-stops="0 720 3600c 7200r">a1${TAB}<span data-field="PAGE">1</span>${TAB}of <span data-field="NUMPAGES">1</span></p>`;
  const found = await pages(page, Array.from({ length: 10 }, (_, i) => `<p ${i ? 'data-page-break-before="true"' : ''}>body</p>`).join(''), { header });
  expect(found[8]).toBe('0:a1@0 0:9@177 0:of@330 0:10@348');
  expect(found[9]).toBe('0:a1@0 0:10@174 0:of@330 0:10@348');
});

test('a paragraph with a line past its right indent still splits across pages', async ({ page }) => {
  const words = Array.from({ length: 80 }, (_, i) => `w${100 + i}`).join(' ');
  const found = await pages(page, '<p>line</p>'.repeat(9) + p('0 720 6400', `a1\tb1 c1 ${words}`, 'margin-right:80pt;orphans:2;widows:2'));
  expect(found).toHaveLength(2);
  expect(found[0]).toContain('9:a1@0 9:b1@320 9:c1@338 10:w100@0');
  expect(found[1]).toMatch(/^0:w\d+@0 /);
});

test('a paragraph whose text is on its stops keeps its markup', async ({ page }) => {
  const right = '<p data-docx-tab-stops="0 720 1000"><span style="display:inline-block;min-width:50pt"><span>a1</span><span style="display:inline-block;width:38pt;height:0" data-docx-tab="left"></span></span><span>b1</span></p>';
  expect(await pages(page, right + right.replace('min-width:50pt', 'min-width:60pt').replace('38pt', '48pt'))).toEqual(['0:a1@0 0:b1@50 1:a1@0 1:b1@50']);
  const [kept, changed] = await page.locator('#output p').evaluateAll(found => found.map(paragraph => paragraph.innerHTML));
  expect(kept).toContain('width:38pt');
  expect(changed).not.toContain('width:48pt');
});
