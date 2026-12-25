import { fittingImageRun, pageFittingDocx } from './docx-page-fitting-fixture.js';

/** Original four-column ledger with overlapping vertical and horizontal merges. */
export function oversizedMergeDocx(rowCount = 46): Uint8Array {
  const paragraph = (text: string, image = '') => `<w:p><w:pPr><w:keepLines w:val="0"/><w:widowControl w:val="0"/>
    <w:spacing w:after="0" w:line="280" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r>${image}</w:p>`;
  const cell = (width: number, content: string, properties = '') => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>
    <w:vAlign w:val="top"/>${properties}</w:tcPr>${content}</w:tc>`;
  const header = `<w:tr><w:trPr><w:tblHeader/></w:trPr>${[900,900,1800,5400].map((width,i)=>cell(width,paragraph(`CedarHeading${i}`))).join('')}</w:tr>`;
  const crossingStart = Math.floor(rowCount / 2);
  const rows = Array.from({ length: rowCount }, (_, row) => {
    const number = String(row + 1).padStart(2, '0');
    const wide = cell(1800, row === 0 ? paragraph('CedarSpan', fittingImageRun(71,32,16)) : '<w:p/>',
      `<w:gridSpan w:val="2"/><w:vMerge${row === 0 ? ' w:val="restart"' : ''}/>`);
    const crossing = cell(1800, row < crossingStart ? paragraph(`Copse${number}`)
      : row === crossingStart ? paragraph('CedarOverlap') : '<w:p/>', row >= crossingStart
        ? `<w:vMerge${row === crossingStart ? ' w:val="restart"' : ''}/>` : '');
    const details = cell(5400, ['A','B','C'].map((suffix,index)=>paragraph(`Cedar${number}${suffix} checked`,
      row === rowCount-1 && index === 2 ? fittingImageRun(72,24,12) : '')).join(''));
    return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${wide}${crossing}${details}</w:tr>`;
  }).join('');
  return pageFittingDocx(`<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblLayout w:type="fixed"/>
    <w:tblBorders><w:top w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/>
      <w:left w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders>
    </w:tblPr><w:tblGrid>${[900,900,1800,5400].map(width=>`<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${header}${rows}</w:tbl>
    <w:p><w:r><w:t>Cedar ledger complete.</w:t></w:r></w:p>`);
}

/** One outer cell around a register whose first column is a single merged cell beside every row. */
export function nestedMergeDocx(rowCount = 80): Uint8Array {
  const paragraph = (text = '') => `<w:p><w:pPr><w:spacing w:after="0"/></w:pPr>${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;
  const cell = (width: number, content: string, merge = '') =>
    `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${merge}</w:tcPr>${content}</w:tc>`;
  const table = (widths: number[], rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b)}" w:type="dxa"/>
    <w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${widths.map(width => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
  const rows = Array.from({ length: rowCount }, (_, row) => `<w:tr>${cell(2000, paragraph(row === 0 ? 'RowanSpan' : ''),
    `<w:vMerge${row === 0 ? ' w:val="restart"' : ''}/>`)}${cell(6000, paragraph(`Rowan${String(row + 1).padStart(2, '0')}`))}</w:tr>`).join('');
  return pageFittingDocx(table([9000], `<w:tr>${cell(9000, paragraph('Rowan register.') + table([2000, 6000], rows) + paragraph())}</w:tr>`)
    + paragraph('Rowan register closed.'));
}

/** A one-column table whose first cell is merged down over the next two rows, so those rows hold nothing. */
export function continuedRowsDocx(): Uint8Array {
  const row = (text: string, merge = '') => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${merge}</w:tcPr>
    <w:p>${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p></w:tc></w:tr>`;
  return pageFittingDocx(`<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
    <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${row('Rowan merged', '<w:vMerge w:val="restart"/>')}
    ${row('', '<w:vMerge/>')}${row('', '<w:vMerge/>')}${row('Rowan last')}</w:tbl>
    <w:p><w:r><w:t>Rowan register closed.</w:t></w:r></w:p>`);
}
