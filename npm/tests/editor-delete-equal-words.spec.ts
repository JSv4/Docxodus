import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// Deleting the first of two identical neighbouring words removed the second (issue #2037). The editor tells an edit from
// the paragraph's text before and after it, which is the same whichever of the two went. With changes tracked, the wrong
// word was marked; otherwise the word that stayed could have the other's formatting.

const text = (value: string, bold: boolean) => `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${value}</w:t></w:r>`;
const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (value: string) => `<w:r><w:instrText xml:space="preserve">${value}</w:instrText></w:r>`;
const HREF = `<w:hyperlink w:anchor="Top">`;
// A field whose code holds another field: the editor deletes or keeps it whole.
const field = (flag: string, result: string) => char('begin') + code(' IF ') + char('begin') + code(' MERGEFIELD Flag ')
  + char('separate') + text(flag, false) + char('end') + code(' = 1 "Yes" "No" ') + char('separate') + text(result, false) + char('end');

/** A document with one paragraph, `content`, before another. `**` turns bold on and off, `{}` is the field, `{red }` one that
 *  reads `red red `, and `<>` encloses a link. */
function docx(content: string): Uint8Array {
  let bold = false;
  const runs = content.split(/(\*\*|\{.*?\}|<|>)/).map((part) => {
    if (part === '**') bold = !bold;
    if (part === '<' || part === '>') return part === '<' ? HREF : '</w:hyperlink>';
    if (part.startsWith('{')) return part === '{}' ? field('1', 'Yes') : field(part.slice(1, -1), part.slice(1, -1));
    return part === '**' || !part ? '' : text(part, bold);
  }).join('');
  const rels = (rel: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`;
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/>`
      + `<Override PartName="/word/styles.xml" ContentType="${type}.styles+xml"/></Types>`,
    '_rels/.rels': rels(`<Relationship Id="r1" Type="${R_NS}/officeDocument" Target="word/document.xml"/>`),
    'word/_rels/document.xml.rels': rels(`<Relationship Id="r1" Type="${R_NS}/styles" Target="styles.xml"/>`),
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p>${runs}</w:p><w:p>${text('After', false)}</w:p><w:sectPr/></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"/>`,
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

async function open(page: Page, content: string, tracked: boolean) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, tracked }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { ...(tracked ? { trackedChanges: 1 } : {}), onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.block = container.querySelector('[data-anchor][contenteditable="true"]');
  }, { bytes: Array.from(docx(content)), tracked });
}

/** Select from the start of the `nth` (from 0) `from` in the first paragraph, `length` characters, a text node at a time. */
async function select(page: Page, from: string, length: number, nth = 0) {
  await page.evaluate(({ from, length, nth }) => {
    const block: HTMLElement = (window as any).block;
    block.focus();
    const nodes: Text[] = [];
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) nodes.push(node as Text);
    let start = -1;
    for (let i = 0; i <= nth; i++) start = nodes.map((node) => node.data).join('').indexOf(from, start + 1);
    // A place between two nodes is the end of the first, as a click or a key puts it, unless a selection starts there.
    const place = (at: number, starts: boolean): [Text, number] => {
      for (const node of nodes) {
        if (at < node.length || (!starts && at === node.length)) return [node, at];
        at -= node.length;
      }
      return [nodes[nodes.length - 1], nodes[nodes.length - 1].length];
    };
    window.getSelection()!.setBaseAndExtent(...place(start, length > 0), ...place(start + length, false));
  }, { from, length, nth });
}

/** Leave the paragraph, then read it as saved: `-[ ]` and `+[ ]` are tracked changes and `**` is bold. */
async function saved(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    (document.activeElement as HTMLElement | null)?.blur();
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const id = Object.keys(session.project().anchorIndex).find((anchor) => anchor.startsWith('p:body:'))!;
      const root = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').documentElement;
      const show = (el: Element): string => {
        const inner = Array.from(el.children).map(show).join('');
        switch (el.localName) {
          case 't': case 'delText': return el.textContent ?? '';
          case 'instrText': case 'pPr': case 'rPr': return '';
          case 'r': return inner && el.querySelector(':scope > rPr > b') ? `**${inner}**` : inner;
          case 'ins': case 'del': return `${el.localName === 'ins' ? '+' : '-'}[${inner}]`;
          default: return inner;
        }
      };
      // Runs alike beside each other read as one.
      return { text: show(root).replace(/\*\*\*\*/g, '').replace(/\]\+\[/g, ''), failures: w.failures.length };
    } finally {
      session.close();
    }
  });
}

const rows: [string, string, boolean, string][] = [
  ['both words plain, tracked', 'Hoist the red red pennant.', true, 'Hoist the -[red ]red pennant.'],
  ['the first word bold, tracked', 'Hoist the **red **red pennant.', true, 'Hoist the -[**red **]red pennant.'],
  ['the first word bold', 'Hoist the **red **red pennant.', false, 'Hoist the red pennant.'],
  ['the second word and the rest bold', 'Hoist the red **red pennant.**', false, 'Hoist the **red pennant.**'],
  ['before a field edited as one unit, tracked', 'Hoist the red red pennant {}.', true, 'Hoist the -[red ]red pennant 1Yes.'],
  ['after a field edited as one unit, tracked', 'Hoist {} the red red pennant.', true, 'Hoist 1Yes the -[red ]red pennant.'],
];

for (const key of ['Delete', 'Backspace', 'Control+x']) {
  test.describe(`${key} over the first of two equal words removes that word`, () => {
    for (const [name, content, tracked, expected] of rows) {
      test(name, async ({ page }) => {
        await open(page, content, tracked);
        await select(page, 'red ', 4);
        await page.keyboard.press(key);
        expect(await saved(page)).toEqual({ text: expected, failures: 0 });
      });
    }
  });
}

test.describe('the word deleted is the one removed when more is edited before the paragraph is saved', () => {
  const bold = 'Hoist the **red **red pennant at dawn.';
  const remove = async (page: Page, word: string, nth = 0) => {
    await select(page, word, word.length, nth);
    await page.keyboard.press('Delete');
  };

  test('pressing Delete or Backspace for each of its letters', async ({ page }) => {
    for (const [at, key] of [[0, 'Delete'], [4, 'Backspace']] as const) {
      await open(page, bold, true);
      await select(page, 'red ', 0);
      for (let i = 0; i < at; i++) await page.keyboard.press('ArrowRight');
      for (let i = 0; i < 4; i++) await page.keyboard.press(key);
      expect(await saved(page)).toEqual({ text: 'Hoist the -[**red **]red pennant at dawn.', failures: 0 });
    }
  });

  for (const [where, at] of [['after', 'dawn'], ['before', 'the']]) {
    test(`typing ${where} it, then deleting it, or the other way round`, async ({ page }) => {
      const expected = 'Hoist the red pennant at dawn.'.replace(at, `z${at}`);
      const type = async () => { await select(page, at, 0); await page.keyboard.type('z'); };
      const first = () => remove(page, 'red ');
      for (const steps of [[type, first], [first, type]]) {
        await open(page, bold, false);
        for (const step of steps) await step();
        expect(await saved(page)).toEqual({ text: expected, failures: 0 });
      }
    });
  }

  test('deleting the first of each of two such pairs, in either order', async ({ page }) => {
    for (const words of [['the ', 'red '], ['red ', 'the ']]) {
      await open(page, 'Hoist the the red red pennant.', true);
      for (const word of words) await remove(page, word);
      expect(await saved(page)).toEqual({ text: 'Hoist -[the ]the -[red ]red pennant.', failures: 0 });
    }
  });

  test('typing a whole word beside the one that stayed', async ({ page }) => {
    await open(page, bold, false);
    await remove(page, 'red ');
    await select(page, 'pennant', 0);
    await page.keyboard.type('dark ');
    expect(await saved(page)).toEqual({ text: 'Hoist the red dark pennant at dawn.', failures: 0 });
  });

  test('typing into the word, then deleting it', async ({ page }) => {
    await open(page, bold, true);
    await select(page, 'ed ', 0);
    await page.keyboard.type('x');
    await remove(page, 'rxed ');
    expect(await saved(page)).toEqual({ text: 'Hoist the -[**red **]red pennant at dawn.', failures: 0 });
  });

  for (const back of ['undoing that from the browser menu', 'typing it again'])
    test(`deleting the first, ${back}, then deleting the second`, async ({ page }) => {
      await open(page, bold, true);
      await remove(page, 'red ');
      if (back === 'typing it again') await page.keyboard.type('red ');
      else await page.evaluate(() => document.execCommand('undo'));
      await remove(page, 'red ', 1);
      expect(await saved(page)).toEqual({ text: 'Hoist the **red **-[red ]pennant at dawn.', failures: 0 });
    });

  test('deleting a field first, then the word after it', async ({ page }) => {
    await open(page, 'Hoist {}**red **red pennant.', true);
    await page.evaluate(() => {
      const range = document.createRange();
      range.selectNode((window as any).block.querySelector('[contenteditable="false"]'));
      (window as any).block.focus();
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.press('Delete');
    await remove(page, 'red ');
    // The field's own marks and code are deleted too, and show as nothing.
    expect((await saved(page)).text.replace(/-\[\]/g, '')).toEqual('Hoist -[1]-[Yes]-[**red **]red pennant.');
  });

  test('deleting only a field that reads as the words after it do', async ({ page }) => {
    for (const how of ['selected', 'beside the caret']) {
      await open(page, 'Hoist {red }**red **red red pennant.', true);
      await page.evaluate((how) => {
        const range = document.createRange();
        range.selectNode((window as any).block.querySelector('[contenteditable="false"]'));
        if (how !== 'selected') range.collapse(true);
        (window as any).block.focus();
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      }, how);
      await page.keyboard.press('Delete');
      expect((await saved(page)).text.replace(/-\[\]/g, '')).toEqual('Hoist -[red ]-[red ]**red **red red pennant.');
    }
  });

  test('deleting the second, typing it again, then deleting the first', async ({ page }) => {
    await open(page, 'Hoist the red red pennant.', true);
    await remove(page, 'red ', 1);
    await page.keyboard.type('red ');
    await remove(page, 'red ');
    expect(await saved(page)).toEqual({ text: 'Hoist the -[red ]red pennant.', failures: 0 });
  });

  test('deleting the second and typing it before the first, then deleting the first after leaving the paragraph', async ({ page }) => {
    await open(page, 'Hoist the red red pennant.', true);
    await remove(page, 'red ', 1);
    await select(page, 'red ', 0);
    await page.keyboard.type('red ');
    await page.evaluate(() => (window as any).block.blur());
    await remove(page, 'red ');
    expect(await saved(page)).toEqual({ text: 'Hoist the -[red ]red pennant.', failures: 0 });
  });

  test('cancelling a composition over a field first, then editing elsewhere', async ({ page }) => {
    const cdp = await page.context().newCDPSession(page);
    // The second field reads as the words after it do. (The page shows only its last `red `.)
    for (const [content, edit, expected] of [
      ['Hoist {} **red **red pennant.', () => remove(page, 'red ', 1), 'Hoist 1Yes **red **-[red ]pennant.'],
      ['Hoist {red }**red **red red pennant.', () => remove(page, 'red ', 2), 'Hoist red red **red **-[red ]red pennant.'],
      ['Hoist {red }**red **red red pennant.', async () => { await select(page, 'pennant', 0); await page.keyboard.type('z'); },
        'Hoist red red **red **red red +[z]pennant.'],
      // Text typed before, and then composed over with the field and both words.
      ['Hoist z{} **red **red pennant.', () => remove(page, 'red '), 'Hoist +[y]z1Yes -[**red **]red pennant.'],
    ] as const) {
      await open(page, content, true);
      const typed = content.includes('z{');
      if (typed) { await select(page, 'z', 0); await page.keyboard.type('y'); }
      await page.evaluate((typed) => {
        const w = window as any;
        w.block.focus();
        const range = document.createRange();
        range.selectNode(w.block.querySelector('[contenteditable="false"]'));
        if (typed) {
          const nodes: Text[] = [];
          const walker = document.createTreeWalker(w.block, NodeFilter.SHOW_TEXT);
          for (let node = walker.nextNode(); node; node = walker.nextNode()) nodes.push(node as Text);
          const first = nodes.find((node) => node.data.includes('y'))!, last = nodes.find((node) => node.data.includes('pennant'))!;
          range.setStart(first, first.data.indexOf('y'));
          range.setEnd(last, last.data.indexOf('pennant'));
        }
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      }, typed);
      await cdp.send('Input.imeSetComposition', { text: 'ni', selectionStart: 2, selectionEnd: 2 });
      await cdp.send('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 });
      await edit();
      expect.soft(await saved(page)).toEqual({ text: expected, failures: 0 });
    }
  });

  test('control: a word deleted and typed again is no change, and what is typed elsewhere is the only one', async ({ page }) => {
    await open(page, 'Hoist the red **red** pennant.', true);
    await select(page, 'red ', 4);
    await page.keyboard.press('Delete');
    await page.keyboard.type('red ');
    await select(page, 'pennant', 0);
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ text: 'Hoist the red **red** +[z]pennant.', failures: 0 });
  });
});

// In a link the session takes no plain insertion, so the character beside it is replaced with it: a whole one.
test('typing before and after an emoji in a link keeps both', async ({ page }) => {
  await open(page, 'See <A😀B> now.', false);
  await select(page, '😀', 0);
  await page.keyboard.type('x');
  await select(page, 'B', 0);
  await page.keyboard.type('y');
  expect(await saved(page)).toEqual({ text: 'See Ax😀yB now.', failures: 0 });
});
