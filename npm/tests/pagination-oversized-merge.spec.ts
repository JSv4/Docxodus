import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';
const bundle=fileURLToPath(new URL('../dist/pagination.bundle.js',import.meta.url));

for(const mode of ['recover','editor','exact','header'] as const) {
  test(`oversized merged grids retain ${mode} semantics`,async({page})=>{
    const rows=Array.from({length:6},(_,i)=>`<tr ${mode==='exact'&&i===0?'data-docx-row-height-rule="exact"':''}
      ${mode==='header'&&i===0?'data-docx-header-row="true"':''} data-docx-cant-split="true">
      ${i===0?'<td id="merge-cell" data-anchor="cell:body:merge" rowspan="0" colspan="2"><p>WillowSpan</p></td>':''}
      <td id="cell-${i}"><p>Willow${i}</p></td></tr>`).join('');
    await page.setContent(`<style>table{border-collapse:collapse;width:260pt}td{padding:0;vertical-align:top}p{margin:0;font:12pt/40pt Arial}</style>
      <div id="staging"><section data-section-index="0" data-page-width="300" data-page-height="160"
      data-content-width="260" data-content-height="120" data-margin-top="20" data-margin-bottom="20"
      data-margin-left="20" data-margin-right="20"><div><table>${rows}</table></div></section></div><div id="container"></div>`);
    await page.addScriptTag({path:bundle});
    const result=await page.evaluate(fragment=>{
      new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'),document.getElementById('container'),
        {fragmentParagraphs:fragment,showPageNumbers:false}).paginate();
      const root=document.getElementById('container')!;
      return{text:root.textContent,tables:root.querySelectorAll('table').length,
        spans:Array.from(root.querySelectorAll('td'),cell=>cell.rowSpan),
        ids:Array.from(root.querySelectorAll('[id]'),element=>element.id),
        cells:root.querySelectorAll('td').length,
        kept:Array.from(root.querySelectorAll('tr')).every(row=>row.dataset.docxCantSplit==='true')};
    },mode!=='editor');
    expect(result.text?.match(/Willow\d/g)).toEqual(Array.from({length:6},(_,i)=>`Willow${i}`));
    expect(result.text?.match(/WillowSpan/g)).toHaveLength(1);
    expect(new Set(result.ids).size).toBe(result.ids.length);
    expect(result.ids.filter(id=>id==='merge-cell')).toHaveLength(1);
    expect(result.kept).toBe(true);
    if(mode==='recover') {
      expect(result.tables).toBeGreaterThan(1);
      expect(result.spans.every(span=>span===1)).toBe(true);
      expect(result.cells).toBe(12);
    } else {
      expect(result.tables).toBe(1);
      expect(result.spans).toContain(0);
      expect(result.cells).toBe(7);
    }
  });
}

for (const exact of [false, true]) test(`a nested merged group taller than the page ${exact ? 'with an exact-height row stays whole' : 'is cut between its rows'}`, async ({ page }) => {
  const rows = Array.from({ length: 6 }, (_, i) => `<tr ${exact && i === 2 ? 'data-docx-row-height-rule="exact"' : ''}>
    ${i === 0 ? '<td id="merge-cell" rowspan="6"><p>AlderSpan</p></td>' : ''}<td><p>Alder${i}</p></td></tr>`).join('');
  await page.setContent(`<style>table{border-collapse:collapse;width:200pt}td{padding:0;vertical-align:top}p{margin:0;font:12pt/40pt Arial}</style>
    <div id="staging"><section data-section-index="0" data-page-width="300" data-page-height="160"
    data-content-width="260" data-content-height="120" data-margin-top="20" data-margin-bottom="20"
    data-margin-left="20" data-margin-right="20"><div><table><tr><td><p>Alder outer</p><div><table>${rows}</table></div></td></tr></table></div></section></div><div id="container"></div>`);
  await page.addScriptTag({ path: bundle });
  const result = await page.evaluate(() => {
    const { totalPages } = new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'),
      document.getElementById('container'), { fragmentParagraphs: true, showPageNumbers: false }).paginate();
    const root = document.getElementById('container')!;
    return { totalPages, text: root.textContent!, firstPage: root.querySelector('.page-content')!.textContent!, identities: root.querySelectorAll('#merge-cell').length,
      overflow: Math.max(...Array.from(root.querySelectorAll('.page-content'), band => band.scrollHeight - band.clientHeight)) };
  });
  expect(result.text.match(/Alder\d/g)).toEqual(Array.from({ length: 6 }, (_, i) => `Alder${i}`));
  expect(result.text.match(/AlderSpan/g)).toHaveLength(1);
  expect(result.identities).toBe(1);
  if (exact) expect(result.overflow).toBeGreaterThan(1);
  else { expect(result.firstPage).toMatch(/Alder outer\s*AlderSpan\s*Alder0\s*Alder1\s*$/); expect(result.totalPages).toBe(3); expect(result.overflow).toBeLessThanOrEqual(1); }
});

test('a long narrow merged group retains every row and only its active span identity',async({page})=>{
  const count=640;
  await page.setContent(`<style>table{border-collapse:collapse;width:260pt}td{padding:0;vertical-align:top}p{margin:0;font:3pt/4pt Arial}</style>
    <div id="staging"><section data-section-index="0" data-page-width="300" data-page-height="160"
    data-content-width="260" data-content-height="120" data-margin-top="20" data-margin-bottom="20"
    data-margin-left="20" data-margin-right="20"><div><table>${Array.from({length:count},(_,i)=>`<tr>
    ${i===0?`<td rowspan="${count}" id="spruce-span"><p>SpruceSpan</p></td>`:''}
    <td><p>Spruce${String(i+1).padStart(3,'0')}</p></td></tr>`).join('')}</table></div></section></div><div id="container"></div>`);
  await page.addScriptTag({path:bundle});
  const result=await page.evaluate(()=>{
    const result=new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'),document.getElementById('container'),
      {fragmentParagraphs:true,showPageNumbers:false}).paginate();
    const root=document.getElementById('container')!;
    return{pages:result.totalPages,text:root.textContent,rows:root.querySelectorAll('tr').length,
      identities:root.querySelectorAll('#spruce-span').length};
  });
  expect(result.pages).toBeGreaterThan(10);
  expect(result.rows).toBe(count);
  expect(result.identities).toBe(1);
  expect(result.text?.match(/Spruce\d+/g)).toEqual(Array.from({length:count},(_,i)=>`Spruce${String(i+1).padStart(3,'0')}`));
  expect(result.text?.match(/SpruceSpan/g)).toHaveLength(1);
});
