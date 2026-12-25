import type { PageBands, PageDimensions } from './page-geometry.js';

const SVG_NS = 'http://www.w3.org/2000/svg';
const SIDES = ['top', 'right', 'bottom', 'left'] as const;

/**
 * Draw a section's page borders (`w:pgBorders`) on one of its pages. The lines are an SVG in points, because CSS
 * rounds a border's width to whole pixels. A distance from the page is to a line's outer edge, and one from the
 * text to its inner edge; the text's frame takes in the header and footer unless the document says otherwise.
 */
export function drawPageBorders(page: HTMLElement, section: HTMLElement, dims: PageDimensions, bands: PageBands,
  pageInSection: number, header: boolean, footer: boolean): void {
  const words = section.dataset.pageBorders!.split(' ');
  if (words.includes('firstPage') && pageInSection !== 1 || words.includes('notFirstPage') && pageInSection === 1) return;
  const text = {
    top: header && words.includes('header') ? bands.headerTop : bands.bodyTop,
    right: dims.pageWidth - dims.marginRight,
    bottom: footer && words.includes('footer') ? dims.pageHeight - dims.footerDistance : bands.bodyTop + bands.bodyHeight,
    left: dims.marginLeft,
  };
  const lines = SIDES.map(side => {
    const [space, width, style, ...color] = (section.getAttribute(`data-page-border-${side}`) ?? '').split(' ');
    return { side, space: Number(space), width: Number(width || 0), style, color: color.join(' '), thickness: Number(width || 0) * (style === 'double' ? 3 : 1) };
  });
  // The frame's outer edges. Beside a side without a line, the others end at the text.
  const [top, right, bottom, left] = lines.map(({ side, space, thickness }) => {
    const outward = side === 'top' || side === 'left' ? -1 : 1;
    const paper = side === 'right' ? dims.pageWidth : side === 'bottom' ? dims.pageHeight : 0;
    return !thickness ? text[side] : words.includes('page') ? paper - outward * space : text[side] + outward * (space + thickness);
  });
  const svg = page.ownerDocument.createElementNS(SVG_NS, 'svg');
  for (const [name, value] of Object.entries({ 'aria-hidden': 'true', 'data-page-map-exclude': 'true', viewBox: `0 0 ${dims.pageWidth} ${dims.pageHeight}` }))
    svg.setAttribute(name, value);
  svg.style.cssText = `position:absolute;left:0;top:0;width:${dims.pageWidth}pt;height:${dims.pageHeight}pt;pointer-events:none;z-index:${words.includes('back') ? -1 : 'auto'}`;
  lines.forEach(({ side, width, style, color, thickness }) => {
    const [before, after] = side === 'top' || side === 'bottom' ? [lines[3], lines[1]] : [lines[0], lines[2]];
    // The second line of a double border runs inside the first, and meets the second lines beside it.
    for (const inset of !thickness ? [] : style === 'double' ? [0, 2 * width] : [0]) {
      const [start, end] = [before, after].map(other => inset && other.style === 'double' ? 2 * other.width : 0);
      const line = page.ownerDocument.createElementNS(SVG_NS, 'line'), across = side === 'top' || side === 'bottom';
      const at = side === 'top' ? top + inset + width / 2 : side === 'bottom' ? bottom - inset - width / 2
        : side === 'left' ? left + inset + width / 2 : right - inset - width / 2;
      const [x1, x2, y1, y2] = across ? [left + start, right - end, at, at] : [at, at, top + start, bottom - end];
      for (const [name, value] of Object.entries({ x1, x2, y1, y2, stroke: color, 'stroke-width': width })) line.setAttribute(name, String(value));
      if (style === 'dashed' || style === 'dotted') line.setAttribute('stroke-dasharray', style === 'dashed' ? `${3 * width} ${2 * width}` : `${width} ${width}`);
      svg.append(line);
    }
  });
  page.append(svg);
}
