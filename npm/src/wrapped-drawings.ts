/**
 * Lays a story's text out around its floating pictures, shapes and text boxes (`wp:anchor` with a wrap
 * element). The converter states what each one keeps clear of text; here every object first gets its
 * place on the page, and then the text goes where the objects leave room, above their own paragraph too.
 */

import { resolveTabStops, tabbedParagraph } from './tab-stops.js';

const EXCLUSION = '[data-docx-anchor-exclusion]';
const FLOAT = 'data-docx-wrap-float';
const LINES = '[data-docx-frame-line],[data-docx-frame-slot]';
const PARAGRAPHS = 'p,h1,h2,h3,h4,h5,h6';
/** Content with a flow of its own. */
const APART = 'table,[data-docx-drawing-anchor],[data-docx-textbox],[data-docx-text-frame],[data-pagination-columns]';
/** Marks a paragraph whose tabs were set on lines that an object narrows. */
const TABS_BESIDE = 'data-docx-tabs-beside';
/** Word leaves the space beside an object's box empty when it is less than an inch wide. Beside an outline it does not. */
const NARROWEST_SIDE = 96;
/** A contour is followed in steps this high. */
const CONTOUR_STEP = 2;
const FAR = 1e6;
/** A line that exactly reaches an object still fits, whatever Chromium's rounding of its height. */
const ROUNDING = 1 / 16;

/** A rectangle in CSS pixels from the story's top left corner. */
export interface Area { left: number; top: number; right: number; bottom: number }
/** An outline that keeps text away on both of its sides, and the clearance there. */
export interface Outline { points: Array<{ x: number; y: number }>; left: number; right: number }
interface Cleared extends Area { object: HTMLElement; outline?: Outline }
/** The parts of the column a horizontal band of the story leaves for text, and what takes the rest. */
interface Row { top: number; bottom: number; slots: Array<[left: number, right: number]>; cleared: Cleared[] }

export interface DrawingFlow {
  width: number;
  /** How far down the page's text can reach. */
  height: number;
  /** Fix the object's place on the page and return its box. */
  place(drawing: HTMLElement): Area;
  /**
   * Set a paragraph's lines in every part of the column that the blocked areas, in viewport pixels, and the paragraph
   * frames beside it leave open.
   * Without it, as for text that is edited, a paragraph stays running text in the widest part.
   */
  setLines?(paragraph: HTMLElement, blocked: Area[]): void;
  /** Whether the paragraph's text can be set around the one outline (in viewport pixels) beside it when it is painted. */
  followsOutline?(paragraph: HTMLElement, outline: Outline): boolean;
  checkpoint?(): void;
}

/** What the running text of each story was laid out around. */
const laidOut = new WeakMap<Element, { rows: Row[]; flow: DrawingFlow }>();

export function wrapsText(element: Element): boolean {
  return element.matches(EXCLUSION) || element.querySelector(EXCLUSION) !== null;
}

/** The outline of a tightly wrapped object that stands in this box. */
export function outlineOf(drawing: HTMLElement, box: Area): Outline | null {
  const points = (drawing.dataset.docxAnchorContour ?? '').split(' ').filter(Boolean).map(point => {
    const [x, y] = point.split(',').map(Number);
    return { x: box.left + x * (box.right - box.left), y: box.top + y * (box.bottom - box.top) };
  });
  const [, right, , left] = clearance(drawing);
  return points.length < 3 || points.some(point => !Number.isFinite(point.x + point.y)) ? null : { points, left, right };
}

function clearance(drawing: HTMLElement): number[] {
  return [0, 1, 2, 3].map(side => (Number((drawing.dataset.docxAnchorClearance ?? '').split(' ')[side]) || 0) * 4 / 3);
}

/** What one object keeps clear of text: a rectangle, or a step per slice of its outline. */
function clearedAreas(drawing: HTMLElement, box: Area, { width, height, checkpoint }: DrawingFlow): Cleared[] {
  const [top, right, bottom, left] = clearance(drawing);
  const outer = { left: box.left - left, top: box.top - top + ROUNDING, right: box.right + right, bottom: box.bottom + bottom - ROUNDING };
  if (outer.right <= 0 || outer.left >= width || !(outer.bottom > outer.top)) return [];
  let side = drawing.dataset.docxAnchorExclusion;
  if (side === 'largest') side = outer.left >= width - outer.right ? 'left' : 'right';
  const all = side === 'topAndBottom', outline = outlineOf(drawing, box);
  const widen = (area: Area): Cleared => ({ ...area, object: drawing, outline: outline ?? undefined,
    left: all || side === 'right' ? -FAR : area.left, right: all || side === 'left' ? FAR : area.right });
  if (!outline) return [widen(outer)];
  // An outline's points can lie far outside the object, so take only the slices on the page.
  const points = outline.points, areas: Cleared[] = [], ys = points.map(point => point.y), end = Math.min(height, Math.max(...ys));
  for (let from = Math.max(0, Math.min(...ys)); from < end; from += CONTOUR_STEP) {
    checkpoint?.();
    const to = Math.min(end, from + CONTOUR_STEP), middle = (from + to) / 2, xs: number[] = [];
    points.forEach((a, index) => {
      const b = points[(index + 1) % points.length];
      if (a.y >= from && a.y <= to) xs.push(a.x);
      if ((a.y - middle) * (b.y - middle) < 0) xs.push(a.x + (b.x - a.x) * (middle - a.y) / (b.y - a.y));
    });
    if (xs.length) areas.push(widen({ left: Math.min(...xs) - left, top: from, right: Math.max(...xs) + right, bottom: to }));
  }
  return areas;
}

function openRows(areas: Cleared[], width: number): Row[] {
  const levels = [...new Set(areas.flatMap(area => [Math.max(0, area.top), Math.max(0, area.bottom)]))].sort((a, b) => a - b);
  return levels.slice(1).map((bottom, index) => {
    const top = levels[index], cleared = areas.filter(area => area.top < bottom && area.bottom > top);
    let slots: Row['slots'] = [[0, width]];
    for (const area of cleared)
      slots = slots.flatMap(([left, right]) => area.right <= left || area.left >= right ? [[left, right] as [number, number]]
        : ([[left, area.left], [area.right, right]] as Row['slots']).filter(slot => slot[1] - slot[0] >= (area.outline ? 1 : NARROWEST_SIDE)));
    return { top, bottom, slots, cleared };
  });
}

const narrow = ([left, right]: Row['slots'][number]) => right - left < NARROWEST_SIDE;

/**
 * How far the text's room is from the column's two edges in this band. Lines get the widest open part. The browser would
 * break a word that does not fit a narrow one.
 */
function insets(row: Row, width: number, indent = 0): [left: number, right: number] {
  const slots = row.slots.filter(slot => !narrow(slot));
  if (!slots.length) return [width, 0];
  const [left, right] = slots.reduce((best, slot) => slot[1] - slot[0] > best[1] - best[0] ? slot : best);
  return [left > 0 ? left + indent : 0, width - right];
}

/**
 * Narrow the lines of one block with floats placed before it, a pair for each stretch of the block's
 * height. They end with the block, so the next one's own floats and tables find their usual place.
 */
function addFloats(block: HTMLElement, rows: Row[], width: number, indent: number, toStory: (y: number) => number): HTMLElement[] {
  const document = block.ownerDocument, floats: HTMLElement[] = [];
  const add = (side: 'left' | 'right') => {
    const float = document.createElement('div');
    float.setAttribute(FLOAT, side);
    float.setAttribute('aria-hidden', 'true');
    float.dataset.pageMapExclude = 'true';
    float.style.cssText = `float:${side};clear:${side};width:0;height:0;pointer-events:none`;
    block.before(float);
    floats.push(float);
    return float;
  };
  let from = toStory(add('left').getBoundingClientRect().top), pieces: Array<{ height: number; left: number; right: number }> = [];
  const finish = () => {
    const height = pieces.reduce((sum, piece) => sum + piece.height, 0);
    if (height > 0) for (const side of ['left', 'right'] as const) {
      const float = add(side), size = Math.max(...pieces.map(piece => piece[side]));
      float.style.width = `${size}px`;
      float.style.height = `${height}px`;
      if (pieces.every(piece => piece[side] === size)) continue;
      const at = (inset: number, y: number) => `${side === 'left' ? inset : size - inset}px ${y}px`;
      let y = 0;
      const outline = pieces.flatMap(piece => [at(piece[side], y), at(piece[side], y += piece.height)]);
      float.style.shapeOutside = `polygon(${[at(0, 0), ...outline, at(0, height)].join(',')})`;
    }
    pieces = [];
  };
  for (const row of rows) {
    if (row.bottom <= from) continue;
    if (row.top > from) { finish(); pieces.push({ height: row.top - from, left: 0, right: 0 }); finish(); from = row.top; }
    const [left, right] = insets(row, width, indent);
    // Two floats that do not fit beside each other would stand one below the other.
    if (Math.max(left, ...pieces.map(piece => piece.left)) + Math.max(right, ...pieces.map(piece => piece.right)) > width
      || pieces.some(piece => piece.left + piece.right === 0) !== (left + right === 0)) finish();
    pieces.push({ height: row.bottom - from, left, right });
    from = row.bottom;
  }
  finish();
  return floats;
}

/** Whether the bands leave a line of text room anywhere on the page. */
function leavesRoom(rows: Row[], height: number, line: number): boolean {
  let room = 0, reached = 0;
  for (const row of rows) {
    room += Math.max(0, Math.min(height, row.top) - reached);
    if (room >= line) return true;
    room = row.slots.length ? room + Math.min(height, row.bottom) - Math.min(height, row.top) : 0;
    if (room >= line) return true;
    reached = Math.min(height, row.bottom);
  }
  return room + height - reached >= line;
}

/** The indent that Word counts from the object instead of the column, when the object reaches the paragraph's text. */
function indentBeside(block: HTMLElement, story: DOMRect, scale: number, reach: number): number {
  const paragraphs = paragraphsOf(block);
  const view = block.ownerDocument.defaultView!;
  const indents = paragraphs.map(paragraph => {
    const left = (paragraph.getBoundingClientRect().left - story.left) / scale;
    return left > 0 && reach > left + Math.min(0, Number.parseFloat(view.getComputedStyle(paragraph).textIndent) || 0) ? left : 0;
  });
  return Math.min(...indents, Infinity) === Math.max(...indents, 0) ? indents[0] : 0;
}

const paragraphsOf = (block: HTMLElement): HTMLElement[] =>
  block.matches(PARAGRAPHS) ? [block] : Array.from(block.querySelectorAll<HTMLElement>(PARAGRAPHS));

/** Put the text after the tabs back on its stops, which count from the column, where an object moved the line's start or no longer does. */
function settleTabs(paragraphs: HTMLElement[], beside: boolean): void {
  const tabbed = paragraphs.filter(paragraph => tabbedParagraph(paragraph) === paragraph && (beside || paragraph.hasAttribute(TABS_BESIDE)));
  for (const paragraph of tabbed) paragraph.toggleAttribute(TABS_BESIDE, beside);
  resolveTabStops(tabbed, undefined, beside);
}

/** Set the blocks, from the top down, in the room the rows leave them. */
function layBlocks(story: HTMLElement, blocks: HTMLElement[], rows: Row[], flow: DrawingFlow): void {
  const wraps = (row: Row) => insets(row, flow.width).some(inset => inset > 0);
  for (const block of blocks) {
    flow.checkpoint?.();
    const corner = story.getBoundingClientRect(), scale = corner.width / flow.width;
    const toStory = (y: number) => (y - corner.top) / scale;
    const beside = (element: HTMLElement) => {
      const { top, bottom } = element.getBoundingClientRect();
      return rows.filter(row => row.bottom > toStory(top) && row.top < toStory(bottom) && wraps(row));
    };
    const own = beside(block);
    if (!own.length) { settleTabs(paragraphsOf(block), false); continue; }
    const indent = indentBeside(block, corner, scale, Math.max(...own.map(row => row.slots.every(narrow) ? 0 : insets(row, flow.width)[0])));
    const floats = addFloats(block, rows, flow.width, indent, toStory);
    // Floats leave one open part a line. Where an object has room on both sides, set the lines in each.
    const setLines = flow.setLines, blocked = !setLines ? [] : rows.flatMap(({ top, bottom, slots }) => {
      // The column's own edges block nothing: a paragraph may reach into the margin.
      const areas: Area[] = [];
      let left = -FAR;
      for (const slot of slots) { if (slot[0] > 0) areas.push({ top, bottom, left, right: slot[0] + (left === -FAR ? indent : 0) }); left = slot[1]; }
      if (left !== flow.width) areas.push({ top, bottom, left, right: FAR });
      return areas;
    }).map(area => ({ left: corner.left + area.left * scale, right: corner.left + area.right * scale,
      top: corner.top + area.top * scale, bottom: corner.top + area.bottom * scale }));
    for (const paragraph of paragraphsOf(block)) {
      if (paragraph.closest(APART)) continue;
      const near = beside(paragraph), cleared = near.flatMap(row => row.cleared), outline = cleared[0]?.outline;
      if (!setLines) { settleTabs([paragraph], near.length > 0); continue; }
      const framed = paragraph.querySelector(LINES) !== null;
      if (outline && !framed && cleared[0].object.dataset.docxAnchorExclusion === 'bothSides' && !indent && cleared.every(area => area.object === cleared[0].object) && flow.followsOutline?.(paragraph, { ...outline,
        points: outline.points.map(({ x, y }) => ({ x: corner.left + x * scale, y: corner.top + y * scale })) }))
        paragraph.dataset.docxFollowsOutline = 'true';
      // Floats do not move lines that already stand around a paragraph frame.
      else if (near.some(row => row.slots.length > 1 || row.slots.some(narrow)) || framed && near.length) {
        setLines(paragraph, blocked);
        if (!framed) paragraph.dataset.docxDrawingLines = 'true';
      }
      else settleTabs([paragraph], near.length > 0);
    }
    const end = toStory(block.getBoundingClientRect().bottom);
    for (const float of floats) {
      const top = toStory(float.getBoundingClientRect().top);
      if (top >= end && float.style.height !== '0px') float.remove();
      else float.style.height = `${Math.min(Number.parseFloat(float.style.height), end - top)}px`;
    }
  }
}

function removeFloats(blocks: Element[]): void {
  for (const block of blocks) while (block.previousElementSibling?.hasAttribute(FLOAT)) block.previousElementSibling.remove();
}

function clear(blocks: Element[]): void {
  removeFloats(blocks);
  for (const block of blocks) for (const paragraph of [block, ...Array.from(block.querySelectorAll('[data-docx-follows-outline]'))])
    paragraph.removeAttribute('data-docx-follows-outline');
  for (const block of blocks) for (const owner of [block, ...Array.from(block.querySelectorAll('[data-docx-drawing-lines]'))]) {
    if (!owner.hasAttribute('data-docx-drawing-lines')) continue;
    for (const line of Array.from(owner.querySelectorAll(LINES)).reverse()) line.replaceWith(...Array.from(line.childNodes));
    owner.normalize();
    owner.removeAttribute('data-docx-drawing-lines');
  }
  settleTabs(blocks.flatMap(block => paragraphsOf(block as HTMLElement)), false);
}

function blocksOf(story: Element): HTMLElement[] {
  return (Array.from(story.children) as HTMLElement[]).filter(block => !block.hasAttribute(FLOAT));
}

/** Keep edited running text, and what follows it, clear of the page's objects. The objects stay where they are. */
export function reflowBesideDrawings(element: Element): void {
  let block = element, story = block.parentElement;
  while (story && !laidOut.has(story)) { block = story; story = block.parentElement; }
  if (!story) return;
  const blocks = blocksOf(story), affected = blocks.slice(blocks.indexOf(block as HTMLElement)), { rows, flow } = laidOut.get(story)!;
  removeFloats(affected);
  layBlocks(story, affected, rows, flow);
}

/** Returns whether an object of the story's last block reaches above that block, where it can move earlier text. */
export function flowAroundDrawings(story: HTMLElement, flow: DrawingFlow): boolean {
  // Setting a paragraph's lines replaces its elements, so every step looks its drawings up again.
  const drawings = () => Array.from(story.querySelectorAll<HTMLElement>(EXCLUSION));
  const blocks = blocksOf(story), last = blocks.at(-1);
  clear(blocks);
  const edge = (block: HTMLElement, side: 'top' | 'bottom') => {
    const corner = story.getBoundingClientRect();
    return (block.getBoundingClientRect()[side] - corner.top) * flow.width / corner.width;
  };
  // An object placed from the page or its margins does not depend on the text, so those come first. The
  // others keep the place their paragraph gives them before its own objects move its text.
  const groups = new Map<Element | null, number[]>();
  drawings().forEach((drawing, index) => {
    const owner = ['paragraph', 'line'].includes(drawing.dataset.docxAnchorVRelative ?? '') ? drawing.closest(PARAGRAPHS) : null;
    groups.set(owner, [...(groups.get(owner) ?? []), index]);
  });
  let areas: Cleared[] = [], highest = Infinity;
  for (const [, group] of [...groups].sort(([a], [b]) => Number(a !== null) - Number(b !== null))) {
    const all = drawings(), before = areas;
    const cleared = group.map(index => clearedAreas(all[index], flow.place(all[index]), flow));
    group.forEach((index, at) => { if (last?.contains(all[index])) highest = Math.min(highest, ...cleared[at].map(area => area.top)); });
    const line = Number.parseFloat(story.ownerDocument.defaultView!.getComputedStyle(all[group[0]]).lineHeight) || 16;
    // Text must go somewhere: an object that would leave a page without a single line lies on the text.
    cleared.forEach((own, at) => {
      const fits = leavesRoom(openRows([...areas, ...own], flow.width), flow.height, line);
      if (fits) areas = [...areas, ...own];
      // The export reports a shape whose own lines above and below cannot be kept.
      all[group[at]].toggleAttribute('data-docx-relaxed-clearance', !fits && all[group[at]].dataset.docxAnchorWrap === 'wrapTopAndBottom'
        && all[group[at]].dataset.docxShapeAnchor === 'true');
    });
    // Blocks that end above the new objects stay as they are.
    const top = Math.min(...areas.slice(before.length).map(area => area.top));
    const affected = blocks.slice(blocks.findIndex(block => edge(block, 'bottom') > top));
    if (areas.length === before.length || edge(blocks.at(-1)!, 'bottom') <= top) continue;
    clear(affected);
    layBlocks(story, affected, openRows(areas, flow.width), flow);
  }
  if (!flow.setLines) laidOut.set(story, { rows: openRows(areas, flow.width), flow });
  return !!last && highest < edge(last, 'top');
}
