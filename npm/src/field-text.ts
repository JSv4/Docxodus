/**
 * The text an editor field marker counts, kept off the DOM (issue #1898).
 *
 * The converter writes a field's counted text, its cached result with any hidden code text such as a merged address,
 * into the marker's `data-field-cached`. An attribute travels with the page: a copy the browser makes of a selection
 * that starts outside the editor, or a drag, carries it into the clipboard's HTML. So the editor takes the text into
 * memory as soon as a marker lands in its container, and the marker keeps only a key to it. A key, not the element,
 * because Chromium can replace a field marker with a copy of itself while editing, and a copy keeps its attributes. Equal
 * texts share a key, so re-rendering a block adds nothing. A key is random, so markup the editor did not write (another
 * page's, or an older build's) names no text it keeps.
 */

const texts = new Map<string, string>();
const keys = new Map<string, string>();

function freshKey(): string {
  return Array.from(crypto.getRandomValues(new Uint8Array(12)), (byte) => byte.toString(16).padStart(2, "0")).join("");
}

/** Take `field`'s counted text off the DOM: its `data-field-cached` when it has one, else, once, what it shows now. */
export function keepCountedText(field: HTMLElement): void {
  const cached = field.dataset.fieldCached;
  if (cached === undefined && field.dataset.fieldText !== undefined) return;
  const text = cached ?? field.textContent ?? "";
  let key = keys.get(text);
  if (key === undefined) {
    key = freshKey();
    keys.set(text, key);
    texts.set(key, text);
  }
  field.dataset.fieldText = key;
  field.removeAttribute("data-field-cached");
}

/** Keep the counted text of `root` and of every field marker in it that still holds its `data-field-cached`. */
export function keepCountedTextIn(root: Element): void {
  if (root instanceof HTMLElement && root.dataset.fieldCached !== undefined) keepCountedText(root);
  root.querySelectorAll<HTMLElement>("[data-field-cached]").forEach(keepCountedText);
}

/** The text `field` counts: the text kept for it, else the converter's `data-field-cached`, else what it shows. */
export function countedText(field: HTMLElement): string {
  const key = field.dataset.fieldText;
  return (key === undefined ? undefined : texts.get(key)) ?? field.dataset.fieldCached ?? field.textContent ?? "";
}
