/**
 * Tab stops, resolved from the text the browser laid out.
 *
 * Which stop a tab reaches depends on where the text before it ends, and the place of a centered, right or
 * decimal stop's text on how wide that text is. The converter only estimates both, and an estimate a few
 * points off can pick another stop. It states each paragraph's stops on `data-docx-tab-stops`; this step
 * measures the text and corrects the paragraphs in which a tab's text is not where its stop puts it.
 */

const STOPS = 'data-docx-tab-stops';
/** Marks a paragraph this step has seen, on its copies on the pages too. */
const RESOLVED = 'data-docx-tabs-resolved';
/** Fills the rest of a line whose next tab starts a new one. */
const ROOM = 'data-docx-tab-room';
/** Holds what wrapped to the next line of a text whose first line is shifted. */
const WRAPPED = 'data-docx-tab-wrapped';
/** The first-line indent, in pixels, that a cell's paragraph had before its text moved to its decimal stop. */
const INDENT = 'data-docx-tab-indent';
const PX = 96 / 1440;
/** Places closer than this are the same place: about a twip and a half. */
const NEAR = 0.1;
/** A tab whose text is off by less than this stays as the converter wrote it. */
const TOLERANCE = 0.25;

interface Stop { at: number; kind: string; own: boolean }
interface Tab {
  box: HTMLElement;
  /** The box the converter put around the tab, and mostly the text before it, to keep it on its stop. */
  frame: HTMLElement | null;
  /** For a positional tab, which has a place of its own instead of the paragraph's stops: what that is counted from, and its kind. */
  place?: string[];
  /** The text and pictures after the tab, up to the next tab or line break. */
  after: Node[];
  /** Whether that text ends its line, where the spaces that end it take no room. */
  ends: boolean;
  /** Whether the tab was already moved to a new line. */
  moved?: boolean;
  /** How far right of its place in the line the text is drawn, on a line that runs past the paragraph's right indent. */
  past?: number;
}
interface TabbedParagraph {
  element: HTMLElement;
  /** What a table cell's only stop, a decimal one, aligns without a tab. */
  aligned: Pick<Tab, 'after' | 'ends'> | undefined;
  tabs: Tab[];
  next: number;
  /** Screen pixels to a CSS pixel, where the page is shown at a scale. The stops below are in screen pixels. */
  scale: number;
  indent: number;
  interval: number;
  stops: Stop[];
}

function read({ element, scale }: { element: HTMLElement; scale: number }): TabbedParagraph {
  const view = element.ownerDocument.defaultView!;
  const [indent, interval, ...stops] = element.getAttribute(STOPS)!.split(' ');
  const tabs: Tab[] = [];
  const first: Pick<Tab, 'after' | 'ends'> = { after: [], ends: true };
  let open: typeof first | undefined = first;
  const visit = (parent: Element): void => {
    for (const node of Array.from(parent.childNodes)) {
      const child = node as HTMLElement;
      if (node.nodeType === 3) { if ((node as Text).data) open?.after.push(node); }
      else if (node.nodeType !== 1 || child.hasAttribute('data-docx-textbox') || child.hasAttribute('data-docx-drawing-anchor')) continue;
      else if (child.hasAttribute('data-docx-tab')) {
        let frame: HTMLElement | null = null;
        for (let owner = child.parentElement; owner && owner !== element && !frame; owner = owner.parentElement) {
          const style = view.getComputedStyle(owner);
          if (style.display === 'inline-flex' || style.display === 'inline-block' && Number.parseFloat(style.minWidth) > 0) frame = owner;
        }
        if (open) open.ends = false;
        const tab: Tab = { box: child, frame, place: child.getAttribute('data-docx-tab-place')?.split(' '), after: [], ends: true };
        tabs.push(tab);
        open = tab;
      } else if (child.localName === 'br') open = undefined;
      else if (child.localName === 'img' || child.localName === 'svg') open?.after.push(child);
      else visit(child);
    }
  };
  visit(element);
  const aligned = stops.length === 1 && stops[0].endsWith('d') && element.closest('td,th') ? first : undefined;
  const place = (twips: string): number => Number.parseInt(twips, 10) * PX * scale;
  return { element, tabs, aligned, scale, next: 0, indent: place(indent), interval: place(interval),
    stops: stops.map(stop => ({ at: place(stop), kind: stop.replace(/^-?\d+/, ''), own: true })) };
}

/** The first stop past `pen`, or the next multiple of the interval after the paragraph's last stop. */
function stopAfter({ stops, indent, interval }: TabbedParagraph, pen: number): Stop | undefined {
  const all = indent ? [...stops, { at: indent, kind: '', own: true }] : stops;
  const next = all.filter(stop => stop.at > pen + NEAR).sort((a, b) => a.at - b.at)[0];
  if (next || !(interval > 0)) return next;
  return { at: (Math.floor((pen + NEAR) / interval) + 1) * interval, kind: '', own: false };
}

/** Where a positional tab goes: the start, middle or end of the text column, or of the paragraph between its indents. */
function placeOf([from, kind]: string[], { left, right, edge, origin }: Frame): Stop {
  const [start, end] = from === 'margin' ? [0, edge - origin] : [left - origin, right - origin];
  return { at: kind === 'c' ? (start + end) / 2 : kind === 'r' ? end : start, kind, own: true };
}

/** Where a decimal stop aligns a text: at its first point, or else where its first number ends. */
const DECIMAL = /\.|(?<=[0-9])[^0-9,]/;

/** The room `nodes` take in one line: up to where a decimal stop aligns them, or all but the spaces that end a line. */
function widthOf(nodes: Node[], range: Range, kind: string, ends: boolean): number {
  const texts = nodes.map(node => node.nodeType === 3 ? (node as Text).data : '\ufffc'), all = texts.join('');
  const point = kind === 'd' ? all.search(DECIMAL) : -1;
  let left = point >= 0 ? point : ends ? all.trimEnd().length : all.length, width = 0;
  nodes.forEach((node, index) => {
    const length = Math.min(left, texts[index].length);
    if (!length) return;
    left -= length;
    if (node.nodeType === 3) { range.setStart(node, 0); range.setEnd(node, length); } else range.selectNode(node);
    for (const rect of Array.from(range.getClientRects())) width += rect.width;
  });
  return width;
}

/** A paragraph's sides: `edge` is where its column ends, which can lie past `right` by the paragraph's right indent. */
interface Frame { left: number; right: number; edge: number; origin: number; em: number }
function measure({ element, indent, scale }: TabbedParagraph): Frame {
  const style = element.ownerDocument.defaultView!.getComputedStyle(element), box = element.getBoundingClientRect();
  const px = (value: string): number => (Number.parseFloat(value) || 0) * scale;
  const left = box.left + px(style.borderLeftWidth) + px(style.paddingLeft), right = box.right - px(style.borderRightWidth) - px(style.paddingRight);
  return { left, right, edge: right + Math.max(0, px(style.marginRight)), origin: left - indent, em: px(style.fontSize) };
}

/** The stop a tab at `pen` reaches, the tab's advance there, and the room the text aligned on that stop takes. */
function advanceFrom(paragraph: TabbedParagraph, tab: Tab, pen: number, range: Range, frame: Frame): { stop?: Stop; width: number; advance: number } {
  const { right, edge, origin } = frame, stop = tab.place ? placeOf(tab.place, frame) : stopAfter(paragraph, pen);
  if (!stop?.kind) return { stop, width: 0, advance: stop ? Math.max(0, stop.at - pen) : 0 };
  const width = widthOf(tab.after, range, '', tab.ends);
  const before = stop.kind === 'c' ? width / 2 : stop.kind === 'd' ? widthOf(tab.after, range, 'd', tab.ends) : width;
  // Text that reaches past the stop moves left until it ends on the line: a number's digits at the paragraph's
  // right side, centered text at the column's.
  const end = stop.kind === 'd' ? right : edge;
  const at = width === before || stop.at > edge - origin ? stop.at : Math.min(stop.at, end - origin - (width - before));
  return { stop, width, advance: Math.max(0, at - pen - before) };
}

/** Whether a tab at `pen` has no place on its line: its left stop is past the line's end, or a positional tab's place is
 * behind it. The paragraph's own stops reach into its right indent. */
const passes = (tab: Tab, stop: Stop, pen: number, { origin, right, edge }: Frame): boolean =>
  tab.place ? stop.at < pen + NEAR : !stop.kind && origin + stop.at > (stop.own ? edge : right) - NEAR;

/** Whether every tab's text is already where its stop puts it. */
function settled(paragraph: TabbedParagraph, range: Range): boolean {
  const frameOf = measure(paragraph), { right, origin } = frameOf;
  return paragraph.tabs.every(tab => {
    const place = tab.box.getBoundingClientRect(), frame = tab.frame?.getBoundingClientRect();
    if (!frame || tab.frame!.parentElement !== paragraph.element && !tab.frame!.parentElement!.closest('a,ins,del')) return false;
    const holdsAfter = !tab.frame!.lastElementChild!.contains(tab.box);
    const { stop, advance } = advanceFrom(paragraph, tab, place.left - origin, range, frameOf);
    return frame.right <= right + TOLERANCE && place.width > 0 && !!stop && !passes(tab, stop, place.left - origin, frameOf)
      && Math.abs((holdsAfter ? place.right : frame.right) - place.left - advance) < TOLERANCE;
  });
}

const runOf = (node: Node): HTMLElement => (node.nodeType === 1 ? node : node.parentElement) as HTMLElement;

/** Puts the paragraph's tabs back in the line, each without width and the text before it in one piece. */
function flatten({ element, tabs }: TabbedParagraph): void {
  element.querySelectorAll(`[${ROOM}]`).forEach(room => room.remove());
  element.querySelectorAll(`[${WRAPPED}]`).forEach(rest => rest.replaceWith(...Array.from(rest.childNodes)));
  for (const { box, frame, after } of tabs) {
    for (let owner = box.parentElement; owner && owner !== element; owner = owner.parentElement)
      Object.assign(owner.style, { display: 'inline', width: 'auto', maxWidth: 'none', margin: '0', whiteSpace: 'inherit' });
    for (const child of Array.from(frame?.children ?? []) as HTMLElement[]) if (!child.contains(box))
      Object.assign(child.style, { display: child === frame!.firstElementChild ? 'inline-block' : 'inline', width: 'auto', minWidth: '0', whiteSpace: 'inherit' });
    Object.assign(box.style, { width: '0', left: '', marginRight: '' });
    for (const run of after.map(runOf)) run.style.left = '';
  }
}

/**
 * Settles tabs in order while each stays on the first one's line, where every place is known from this
 * layout and the widths already chosen. Returns the writes; the rest wait for the next layout.
 */
function settle(paragraph: TabbedParagraph, range: Range): Array<() => void> {
  const frame = measure(paragraph), { left, right, edge, origin, em } = frame, css = (length: number): string => `${length / paragraph.scale}px`;
  const writes: Array<() => void> = [];
  // A line whose text reaches a stop in the right indent goes on past that indent. It is counted `over` less wide.
  let shift = 0, over = 0, line: number | undefined;
  for (; paragraph.next < paragraph.tabs.length; paragraph.next++) {
    const tab = paragraph.tabs[paragraph.next], { box } = tab;
    const place = box.getBoundingClientRect(), start = place.left + shift;
    if (line !== undefined && (Math.abs(place.top - line) > em / 2 || start > right + TOLERANCE)) break;
    line = place.top;
    const { stop, width, advance } = advanceFrom(paragraph, tab, start + over - origin, range, frame);
    shift += advance;
    if (stop && passes(tab, stop, start + over - origin, frame) && !tab.moved && start > left + TOLERANCE) {
      // No stop is left on this line: the tab starts the next one, and advances from there.
      tab.moved = true;
      const room = box.ownerDocument.createElement('span');
      room.setAttribute(ROOM, '');
      room.style.cssText = `display:inline-block;width:${css(right - start - NEAR)};height:0`;
      writes.push(() => { box.style.width = '1px'; box.before(room); });
      break;
    }
    const before = over;
    if (stop && !stop.kind && !passes(tab, stop, start + over - origin, frame) && origin + stop.at > right - NEAR) over = Math.max(over, edge - right);
    else if (stop?.kind && advance > 0) over = Math.max(over, start + over + advance + width - right);
    const past = tab.past = over;
    writes.push(() => {
      box.style.width = css(advance);
      if (!past) return;
      box.style.position = 'relative';
      box.style.left = css(before);
      box.style.marginRight = css(before - past - NEAR);
    });
    shift -= past - before;
  }
  return writes;
}

/** Draws the text of a line that goes on past the right indent where its tab puts it. What wrapped from it stays. */
function shiftPast({ tabs, scale }: TabbedParagraph, range: Range): Array<() => void> {
  const writes: Array<() => void> = [];
  for (const { box, after, past } of tabs) if (past) {
    // The tab stands on its line's baseline, and the middle of a text above it only when they share the line.
    const baseline = box.getBoundingClientRect().bottom;
    const onLine = (): boolean => { const rect = range.getClientRects()[0]; return !!rect && rect.top + rect.height / 2 < baseline; };
    const hold = (rest: ChildNode): void => {
      const held = box.ownerDocument.createElement('span');
      held.setAttribute(WRAPPED, '');
      held.style.cssText = `position:relative;left:${-past / scale}px`;
      rest.replaceWith(held);
      held.append(rest);
    };
    let run: HTMLElement | undefined, below = false;
    for (const node of after) {
      range.selectNode(node);
      below ||= !onLine();
      if (below) {
        // Texts that an earlier layout split off stand in the run that moves.
        if (runOf(node) === run) writes.push(() => hold(node as Text));
        continue;
      }
      run = runOf(node);
      const wrapped = node.nodeType === 3 ? Array.from((node as Text).data.matchAll(/\S+/g))
        .find(({ index, 0: word }) => { range.setStart(node, index); range.setEnd(node, index + word.length); return !onLine(); }) : undefined;
      writes.push(() => {
        Object.assign(runOf(node).style, { position: 'relative', left: `${past / scale}px` });
        if (!wrapped) return;
        hold((node as Text).splitText(wrapped.index));
      });
      below = !!wrapped;
    }
  }
  return writes;
}

/** Aligns a table cell's text on its only stop, a decimal one. Word needs no tab for that. */
function alignWithoutTab({ element, aligned, indent, stops, scale }: TabbedParagraph, range: Range): (() => void) | undefined {
  if (!aligned?.after.length) return undefined;
  const begin = Number.parseFloat(element.ownerDocument.defaultView!.getComputedStyle(element).textIndent) || 0;
  const own = Number(element.getAttribute(INDENT) ?? begin);
  const moved = Math.max(own, (stops[0].at - indent - widthOf(aligned.after, range, 'd', aligned.ends)) / scale);
  return Math.abs(moved - begin) * scale < TOLERANCE ? undefined : () => {
    element.setAttribute(INDENT, String(own));
    element.style.textIndent = `${moved}px`;
  };
}

/** Screen pixels to a CSS pixel in `element`, or 0 where it is not shown or its lines do not run across the screen. */
function scaleOf(element: HTMLElement): number {
  const view = element.ownerDocument.defaultView!, style = view.getComputedStyle(element);
  const px = (value: string): number => Number.parseFloat(value) || 0;
  const width = px(style.width) + (style.boxSizing === 'border-box' ? 0
    : px(style.paddingLeft) + px(style.paddingRight) + px(style.borderLeftWidth) + px(style.borderRightWidth));
  if (!element.offsetWidth || !width || style.writingMode !== 'horizontal-tb') return 0;
  let turn = new view.DOMMatrix();
  for (let owner: Element | null = element; owner; owner = owner.parentElement) {
    const { transform } = view.getComputedStyle(owner);
    if (transform !== 'none') turn = new view.DOMMatrix(transform).multiply(turn);
  }
  if (Math.abs(turn.b) > 1e-6 || turn.a < 0) return 0;
  const scale = element.getBoundingClientRect().width / width;
  return Math.abs(scale - 1) < 0.002 ? 1 : scale;
}

/** The paragraphs with tab stops in `root`, itself included. */
export const tabbedParagraphs = (root: HTMLElement): HTMLElement[] =>
  [root, ...Array.from(root.querySelectorAll<HTMLElement>(`[${STOPS}]`))].filter(element => element.hasAttribute(STOPS));

/** Those whose tabs are still where the converter put them. */
export const unresolvedTabs = (root: HTMLElement): HTMLElement[] => tabbedParagraphs(root).filter(element => !element.hasAttribute(RESOLVED));

/** The paragraph with tab stops around `node`. */
export const tabbedParagraph = (node: Element): HTMLElement | null => node.closest<HTMLElement>(`[${STOPS}]`);

/** Resolves the tabs of a whole document before it is cut into pages. A section in columns gets a column's width for that. */
export function resolveDocumentTabs(root: HTMLElement, checkpoint?: () => void): void {
  const sections = Array.from(root.querySelectorAll<HTMLElement>('[data-section-index][data-cols]')).filter(({ dataset }) => Number(dataset.cols) > 1);
  const styles = sections.map(({ style }) => [style.width, style.columnCount]);
  for (const { style, dataset } of sections) {
    const count = Number(dataset.cols), gap = Number.parseFloat(dataset.colGap ?? '');
    style.width = `${(Number(dataset.contentWidth) - (Number.isFinite(gap) ? gap : 36) * (count - 1)) / count}pt`;
    // The section's own columns would divide that width again.
    style.columnCount = 'auto';
  }
  resolveTabStops(unresolvedTabs(root), checkpoint);
  sections.forEach(({ style }, index) => { [style.width, style.columnCount] = styles[index]; });
}

/** Makes a change that splits and moves texts, and leaves the selection's ends at the characters they were at. */
function keepSelection(document: Document, change: () => void): void {
  const selection = document.getSelection();
  const ends: Array<[Node | null, number]> = selection ? [[selection.anchorNode, selection.anchorOffset], [selection.focusNode, selection.focusOffset]] : [];
  change();
  if (!ends.some(([node]) => node?.nodeType === 3)) return;
  const [[anchor, from], [focus, to]] = ends.map(([node, offset]): [Node, number] => {
    const texts = document.createTreeWalker(document, 4);
    texts.currentNode = node!;
    // What was split off a text follows it.
    while (texts.currentNode.nodeType === 3 && offset > (texts.currentNode as Text).length) {
      offset -= (texts.currentNode as Text).length;
      if (!texts.nextNode()) break;
    }
    return [texts.currentNode, offset];
  });
  if (selection!.anchorNode !== anchor || selection!.anchorOffset !== from || selection!.focusNode !== focus || selection!.focusOffset !== to)
    selection!.setBaseAndExtent(anchor, from, focus, to);
}

/**
 * Puts the text after every tab in `elements` on its stop. Paragraphs that are not shown yet stay unresolved.
 * `anew` also sets the tabs of lines whose text is on its stops: with the widths these have, a line can be too wide for
 * the room beside an object and stand below it.
 */
export function resolveTabStops(elements: HTMLElement[], checkpoint?: () => void, anew = false): void {
  if (elements.length) keepSelection(elements[0].ownerDocument, () => setTabs(elements, checkpoint, anew));
}

function setTabs(elements: HTMLElement[], checkpoint: (() => void) | undefined, anew: boolean): void {
  const shown = elements.map(element => ({ element, scale: scaleOf(element) })).filter(({ scale }) => scale > 0);
  if (shown.length === 0) return;
  const range = shown[0].element.ownerDocument.createRange();
  const paragraphs = shown.map(read);
  for (const { element } of shown) element.setAttribute(RESOLVED, '');
  for (const write of paragraphs.map(paragraph => alignWithoutTab(paragraph, range))) write?.();
  const off = paragraphs.filter(paragraph => anew && paragraph.tabs.length || !settled(paragraph, range));
  const alignments = off.map(({ element }) => element.style.textAlign);
  for (const paragraph of off) {
    flatten(paragraph);
    // Stops count from the margin; an aligned line moves as a whole once its tabs are set.
    paragraph.element.style.textAlign = 'left';
  }
  for (let pending = off; pending.length; pending = pending.filter(paragraph => paragraph.next < paragraph.tabs.length)) {
    checkpoint?.();
    for (const write of pending.flatMap(paragraph => settle(paragraph, range))) write();
  }
  for (const write of off.flatMap(paragraph => shiftPast(paragraph, range))) write();
  off.forEach(({ element }, index) => { element.style.textAlign = alignments[index]; });
}
