import { fittingImageRun, pageFittingDocx } from './docx-page-fitting-fixture.js';

const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
type Place = [from: string, at: number | string];
export interface WrappedDrawing {
  kind?: 'picture' | 'shape' | 'textbox';
  /** Points from the reference frame, or an alignment in it. */
  h: Place; v: Place;
  wrap?: 'square' | 'tight' | 'diamond' | 'topAndBottom' | 'none';
  side?: 'bothSides' | 'left' | 'right' | 'largest';
  width?: number; height?: number;
  /** Clearance in points: top, right, bottom, left. */
  clear?: [number, number, number, number];
}

const emu = (points: number) => Math.round(points * 12_700);
let id = 0;
/** One floating object: a 120pt by 60pt picture, filled shape or text box, unless stated otherwise. */
export function wrappedDrawing({ kind = 'picture', h, v, wrap = 'square', side = 'bothSides', width = 120, height = 60,
  clear = [5, 9, 5, 9] }: WrappedDrawing): string {
  const position = (axis: string, [from, at]: Place) => `<wp:position${axis} relativeFrom="${from}">${typeof at === 'number'
    ? `<wp:posOffset>${emu(at)}</wp:posOffset>` : `<wp:align>${at}</wp:align>`}</wp:position${axis}>`;
  // The outline of `tight` is a triangle with its right angle at the bottom left, that of `diamond` joins the middles of the sides.
  const outline = (...points: string[]) => `<wp:wrapTight wrapText="${side}"><wp:wrapPolygon edited="0"><wp:start ${points[0]}/>${
    [...points.slice(1), points[0]].map(point => `<wp:lineTo ${point}/>`).join('')}</wp:wrapPolygon></wp:wrapTight>`;
  const wrapping = { none: '<wp:wrapNone/>', topAndBottom: '<wp:wrapTopAndBottom/>', square: `<wp:wrapSquare wrapText="${side}"/>`,
    tight: outline('x="0" y="0"', 'x="21600" y="21600"', 'x="0" y="21600"'),
    diamond: outline('x="10800" y="0"', 'x="21600" y="10800"', 'x="10800" y="21600"', 'x="0" y="10800"') }[wrap];
  const [top, right, bottom, left] = clear.map(emu);
  const shape = `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr${kind === 'textbox' ? ' txBox="1"' : ''}/>
    <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(width)}" cy="${emu(height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="C8D8F0"/></a:solidFill></wps:spPr>${kind === 'textbox'
      ? '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx>' : ''}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>`;
  const run = fittingImageRun(++id, width, height).replace('<wp:inline>', `<wp:anchor distT="${top}" distB="${bottom}" distL="${left}" distR="${right}"
      simplePos="0" relativeHeight="${id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${position('H', h)}${position('V', v)}`)
    .replace('<wp:docPr', wrapping + '<wp:docPr').replace('</wp:inline>', '</wp:anchor>');
  return kind === 'picture' ? run : run.replace(/<a:graphic[ >].*<\/a:graphic>/s, shape);
}

export const wrappingWords = (from: number, count: number) => Array.from({ length: count }, (_, i) => `w${from + i}`).join(' ');

/** A paragraph of lines that are exactly 20pt high. */
export const wrappingParagraph = (text: string, drawing = '', properties = '') => `<w:p><w:pPr><w:widowControl w:val="0"/>
  <w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>${properties}</w:pPr>${drawing}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** The same with tab stops, each a kind and points from the margin. A tab character in `text` becomes a tab. */
export const wrappingTabs = (text: string, stops: Array<[kind: 'left' | 'center' | 'right', at: number]>, drawing = '') =>
  wrappingParagraph(text, drawing, `<w:tabs>${stops.map(([kind, at]) => `<w:tab w:val="${kind}" w:pos="${at * 20}"/>`).join('')}</w:tabs>`)
    .replace(/\t/g, '</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t xml:space="preserve">');

/** Letter paper with one inch margins: the text spans 72pt to 540pt across and 72pt to 720pt down. */
export const wrappedDrawingDocx = (...paragraphs: string[]) => pageFittingDocx(paragraphs.join(''),
  '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>');
