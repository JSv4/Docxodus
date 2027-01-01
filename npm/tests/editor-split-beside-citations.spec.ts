import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// A note citation takes no room in a paragraph's text, so the offset beside it names both of its sides (issue #1958):
// - Enter right after a citation, at a paragraph's end or within it, took the citation into the new paragraph, before the
//   text typed there, and a tracked deletion the same;
// - in a paragraph whose only content is a citation, text typed after it was refused and lost: the citation's link to
//   its note was taken for a link of the document's, so the placeholder space the page draws was sent as text;
// - Enter, or a paste of several lines, over a selection that starts right after a citation did as the first.

const REV = 'w:author="Counsel A" w:date="2026-05-01T09:00:00Z"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const citation = (id = 1) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const deleted = (text: string) => `<w:del w:id="9" ${REV}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const p = (content: string) => `<w:p>${content}</w:p>`;

/** A document whose body is `body` followed by `After`, with two footnotes. */
function docx(body: string): Uint8Array {
  const override = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const note = (id: number) => `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r>${run(` Note ${id}.`)}</w:p></w:footnote>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + override('document', 'document.main') + override('styles', 'styles') + override('footnotes', 'footnotes') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + rel('rStyles', 'styles', 'styles.xml') + rel('rNotes', 'footnotes', 'footnotes.xml') + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${body}${p(run('After'))}<w:sectPr/></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + note(1) + note(2) + '</w:footnotes>',
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

/** Open `body` (page view with `paginated`, tracked changes shown and recorded with `tracked`) and put the caret in its
 *  first block: `at` characters into the first text node holding `node`, or with `node` empty, at the block's end. */
async function open(page: Page, body: string, node: string, at: number, options: { tracked?: boolean; paginated?: boolean } = {}) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, tracked, paginated }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { paginated, ...(tracked ? { trackedChanges: 1 } : {}), onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
  }, { bytes: Array.from(docx(body)), tracked: !!options.tracked, paginated: !!options.paginated });
  await caret(page, 0, node, at);
}

/** Put the caret in block `index`: `at` characters into its first text node holding `node`, or with `node` empty, at its
 *  end. */
async function caret(page: Page, index: number, node: string, at: number) {
  await page.evaluate(({ index, node, at }) => {
    const block: HTMLElement = (window as any).blocks()[index];
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n && node; n = walker.nextNode()) {
      const found = (n.textContent ?? '').indexOf(node);
      if (found < 0) continue;
      range.setStart(n, found + at);
      range.collapse(true);
      break;
    }
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { index, node, at });
  await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
}

/** Blur, then read each saved body paragraph: its text, with `+[…]` inserted text, `-[…]` deleted text, `[n]` a note
 *  citation and `|` a line break; and the number of edits refused. */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const ids = Object.keys(session.project().anchorIndex).filter((anchor) => /^(p|li):body:/.test(anchor));
      const paragraphs = ids.map((id) => {
        const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
        let out = '';
        const walk = (el: Element) => {
          for (const child of Array.from(el.children)) {
            if (child.namespaceURI !== W) continue;
            const name = child.localName;
            if (name === 'pPr' || name === 'rPr') continue;
            if (name === 'ins' || name === 'del') { out += name === 'ins' ? '+[' : '-['; walk(child); out += ']'; }
            else if (name === 't' || name === 'delText') out += child.textContent ?? '';
            else if (name === 'br') out += '|';
            else if (name === 'footnoteReference') out += `[${child.getAttributeNS(W, 'id')}]`;
            else walk(child);
          }
        };
        walk(doc.documentElement);
        return out;
      });
      return { paragraphs, failures: w.failures.length };
    } finally {
      session.close();
    }
  });
}

test.describe('Enter beside a note citation', () => {
  test('at the end of a paragraph ending with a citation, the citation stays, and text typed next starts the new paragraph', async ({ page }) => {
    await open(page, p(run('Keep this.') + citation()), '', 0);
    await page.keyboard.press('Enter');
    await page.keyboard.type('New');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this.[1]', 'New', 'After'], failures: 0 });
  });

  test('right after a citation within a paragraph, the citation stays with the text before it', async ({ page }) => {
    await open(page, p(run('Keep this') + citation() + run(' rest')), ' rest', 0);
    await page.keyboard.press('Enter');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this[1]', 'z rest', 'After'], failures: 0 });
  });

  test('control: right before a citation, the citation goes into the new paragraph, after the text typed there', async ({ page }) => {
    await open(page, p(run('Keep this') + citation() + run(' rest')), 'Keep this', 'Keep this'.length);
    await page.keyboard.press('Enter');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this', 'z[1] rest', 'After'], failures: 0 });
  });

  test('after two citations, both stay', async ({ page }) => {
    await open(page, p(run('Lead') + citation(1) + citation(2) + run(' rest')), ' rest', 0);
    await page.keyboard.press('Enter');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Lead[1][2]', 'z rest', 'After'], failures: 0 });
  });

  test('between two citations, both stay with the text before them', async ({ page }) => {
    // A paragraph mark cannot go between two citations at one offset: each stays with the text it follows.
    await open(page, p(run('Lead') + citation(1) + citation(2) + run(' rest')), ' rest', 0);
    await page.evaluate(() => {
      const second = document.querySelectorAll('a.footnote-ref')[1];
      const range = document.createRange();
      range.setStartBefore(second);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.press('Enter');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Lead[1][2]', 'z rest', 'After'], failures: 0 });
  });

  test('at the end of a paragraph ending with a tracked deletion, the deletion stays', async ({ page }) => {
    await open(page, p(run('Keep this') + deleted(' tail')), '', 0, { tracked: true });
    await page.keyboard.press('Enter');
    await page.keyboard.type('x');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this-[ tail]', '+[x]', 'After'], failures: 0 });
  });

  test('the session\'s splitParagraph keeps the citation with the after side, and moves it without one', async ({ page }) => {
    await open(page, p(run('Keep this.') + citation()), '', 0);
    const halves = await page.evaluate(() => {
      const w = window as any;
      return [undefined, 'after'].map((side) => {
        const session = w.Docxodus.openTypedSession(w.editor.save());
        try {
          const id = Object.keys(session.project().anchorIndex).find((anchor: string) => anchor.startsWith('p:body:'))!;
          const split = session.splitParagraph(id, 10, side);
          const second = split.created[0].id;
          return [session.raw.getXml(id).includes('footnoteReference'), session.raw.getXml(second).includes('footnoteReference')];
        } finally {
          session.close();
        }
      });
    });
    expect(halves).toEqual([[false, true], [true, false]]);
  });
});

test.describe('replacing a selection that starts beside a note citation', () => {
  /** Select from the caret `open` placed to `at` characters into the text of block `index` holding `node`. */
  async function selectTo(page: Page, index: number, node: string, at: number) {
    await page.evaluate(({ index, node, at }) => {
      const walker = document.createTreeWalker((window as any).blocks()[index], NodeFilter.SHOW_TEXT);
      let text = walker.nextNode();
      while (text && !text.textContent!.includes(node)) text = walker.nextNode();
      window.getSelection()!.extend(text!, text!.textContent!.indexOf(node) + at);
    }, { index, node, at });
    await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
  }
  const paste = (text: string) => (page: Page) => page.evaluate((text) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain', text);
    document.activeElement!.dispatchEvent(new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }));
  }, text);
  const enter = (page: Page) => page.keyboard.press('Enter');
  const type = (page: Page) => page.keyboard.type('XY');
  const then = (...keys: string[]) => async (page: Page) => { for (const key of keys) await page.keyboard.press(key); };
  const citing = p(run('Keep') + citation() + run(' rest')) + p(run('Second para'));
  const ending = p(run('Keep') + citation()) + p(run('Second para'));

  // Each row: the body, the text the selection starts before ('' the first paragraph's end), what replaces the
  // selection up to what follows "Second " in the paragraph `last` (1 unless given), and what is saved.
  for (const [name, body, from, replace, expected, last = 1] of [
    ['Enter, after a citation ending the paragraph', ending, '', enter, ['Keep[1]', 'para']],
    ['Enter, after a citation within the paragraph', citing, ' rest', enter, ['Keep[1]', 'para']],
    ['typing, after the citation', ending, '', type, ['Keep[1]XYpara']],
    ['pasting two lines, after the citation', ending, '', paste('one\ntwo'), ['Keep[1]one', 'twopara']],
    ['pasting two lines, before a citation that starts the text after the selection', p(run('Keep') + citation() + run(' rest'))
      + p(run('Second ') + citation(2) + run('para')), ' rest', paste('one\ntwo'), ['Keep[1]one', 'two[2]para']],
    // What starts the text after the selection stays with it, a citation or a picture alike, and the caret is before it.
    ['Enter, before a citation that starts the text after the selection', p(run('Keep') + citation())
      + p(run('Second ') + citation(2) + run('para')), '', then('Enter', 'X'), ['Keep[1]', 'X[2]para']],
    ['pasting an empty line and a line, over an empty paragraph', p(run('Keep') + citation()) + p('')
      + p(run('Second ') + citation(2) + run('para')), '', paste('\nfoo'), ['Keep[1]', 'foo[2]para'], 2],
    ['Delete and typing, after the citation', citing, ' rest', then('Delete', 'X', 'Y'), ['Keep[1]XYpara']],
    // Beside a deletion the first line passes no citation (#1940); it stays in the paragraph, and the lines in their order.
    ['pasting three lines, after a tracked deletion and a citation', p(run('Keep') + deleted('gone') + citation())
      + p(run('Second para')), '', paste('one\ntwo\nthree'), ['Keep-[gone]one[1]', 'two', 'threepara']],
  ] as [string, string, string, (page: Page) => Promise<unknown>, string[], number?][]) {
    test(`across paragraphs, ${name}`, async ({ page }) => {
      await open(page, body, from, 0);
      await selectTo(page, last, 'Second ', 7);
      await replace(page);
      expect(await saved(page)).toEqual({ paragraphs: [...expected, 'After'], failures: 0 });
    });
  }

  test('deleting the words after a citation and coming back, text typed there is saved after it', async ({ page }) => {
    // The deletion leaves the emptied run after the citation, which shows nothing.
    await open(page, citing, ' rest', 0);
    await selectTo(page, 0, ' rest', 5);
    await page.keyboard.press('Delete');
    await caret(page, 1, '', 0);
    await caret(page, 0, '', 0);
    await type(page);
    expect(await saved(page)).toEqual({ paragraphs: ['Keep[1]XY', 'Second para', 'After'], failures: 0 });
  });

  test('Enter within a paragraph, after a citation, keeps the citation in it', async ({ page }) => {
    await open(page, citing, ' rest', 0);
    await selectTo(page, 0, ' rest', 5);
    await enter(page);
    expect(await saved(page)).toEqual({ paragraphs: ['Keep[1]', '', 'Second para', 'After'], failures: 0 });
  });

  // Enter over text selected within one paragraph deletes it and splits the paragraph there, as in Word; it kept the text,
  // at the start of the new paragraph (issue #2004). Each row: the body, the text selected, what is saved once `z` is
  // typed after Enter, and how the document is opened. A `*` in the body is a field's result.
  const field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>'
    + `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('*')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  // A field whose code holds another field: the editor deletes or keeps it whole.
  const unit = field.replace(' DATE </w:instrText></w:r>', ' IF </w:instrText></w:r>' + field.replace(' DATE ', ' MERGEFIELD Flag ').replace('*', '1')
    + '<w:r><w:instrText xml:space="preserve"> = 1 "Yes" "No" </w:instrText></w:r>').replace('>*<', '>Yes<');
  const flag = p(run('Hoist the pennant at dawn.'));
  const bordered = '<w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr></w:pPr>';
  const row = (content: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${content}</w:tc></w:tr></w:tbl>`;
  for (const [name, body, [from, to], expected, options = {}] of [
    ['a word', flag, ['pennant', 'pennant'], ['Hoist the ', 'z at dawn.']],
    ['a word, in page view', flag, ['pennant', 'pennant'], ['Hoist the ', 'z at dawn.'], { paginated: true }],
    ['the paragraph\'s start', flag, ['Hoist', 'the '], ['', 'zpennant at dawn.']],
    ['the paragraph\'s end', flag, [' at', 'dawn.'], ['Hoist the pennant', 'z']],
    ['the whole paragraph', flag, ['Hoist', 'dawn.'], ['', 'z']],
    ['text across runs and a field', p(run('Hoist the ') + field + run(' pennant at dawn.')), ['the ', 'pennant'], ['Hoist ', 'z at dawn.']],
    ['a word before a citation', p(run('Hoist the pennant') + citation() + run(' at dawn.')), ['pennant', 'pennant'], ['Hoist the ', 'z[1] at dawn.']],
    // The session keeps a citation deleted with the text around it, as after Delete.
    ['text holding a citation', p(run('Hoist the pennant') + citation() + run(' at dawn.')), ['pennant', ' at'], ['Hoist the [1]', 'z dawn.']],
    ['a word in a bordered paragraph', p(bordered + run('Hoist the pennant at dawn.')), ['pennant', 'pennant'], ['Hoist the ', 'z at dawn.']],
    ['a word in a table cell', row(flag), ['pennant', 'pennant'], ['Hoist the ', 'z at dawn.']],
    // The deleted word stays where it was typed, at the end of the first paragraph, and what follows it starts the new one.
    ['a word, tracked', flag, ['pennant', 'pennant'], ['Hoist the -[pennant]', '+[z] at dawn.'], { tracked: true }],
    // The text selected is what is deleted, where the same text stands beside it.
    ['the first of two equal words, tracked', p(run('Hoist the red red pennant.')), ['red', 'the red '], ['Hoist the -[red ]', '+[z]red pennant.'], { tracked: true }],
    ['the first of two equal words before a field edited as one unit, tracked', p(run('Hoist the red red pennant ') + unit + run('.')),
      ['red', 'the red '], ['Hoist the -[red ]', '+[z]red pennant 1Yes.'], { tracked: true }],
    ['the first of two equal words after a field edited as one unit, tracked', p(run('Hoist ') + unit + run(' the red red pennant.')),
      ['red', 'the red '], ['Hoist 1Yes the -[red ]', '+[z]red pennant.'], { tracked: true }],
    ['a word and the space before it, tracked', flag, [' pennant', 'pennant'], ['Hoist the-[ pennant]', '+[z] at dawn.'], { tracked: true }],
    ['the whole paragraph, tracked', flag, ['Hoist', 'dawn.'], ['-[Hoist the pennant at dawn.]', '+[z]'], { tracked: true }],
    // The citation starts the new paragraph. The deleted word shares its offset, so it goes with it, and the text typed there
    // goes past both (#1940).
    ['a word before a citation, tracked', p(run('Hoist the pennant') + citation() + run(' at dawn.')), ['pennant', 'pennant'],
      ['Hoist the ', '-[pennant][1]+[z] at dawn.'], { tracked: true }],
  ] as [string, string, [string, string], string[], { tracked?: boolean; paginated?: boolean }?][]) {
    test(`Enter over ${name}, then one undo`, async ({ page }) => {
      await open(page, body, from, 0, options);
      const before = await saved(page);
      await caret(page, 0, from, 0);
      await selectTo(page, 0, to, to.length);
      await enter(page);
      await page.keyboard.press('Control+z');
      expect(await saved(page)).toEqual(before);

      await caret(page, 0, from, 0);
      await selectTo(page, 0, to, to.length);
      await enter(page);
      await page.keyboard.type('z');
      expect(await saved(page)).toEqual({ paragraphs: [...expected, 'After'], failures: 0 });
    });
  }

  for (const tracked of [false, true]) {
    const suffix = tracked ? ', tracked' : '';
    test(`Enter over a word picked by a double click leaves the spaces beside it, and undo the words typed before it${suffix}`, async ({ page }) => {
      await open(page, flag, '', 0, { tracked });
      await page.keyboard.type(' Salute.');
      const word = await page.evaluate(() => {
        const text = document.createTreeWalker((window as any).blocks()[0], NodeFilter.SHOW_TEXT).nextNode()!;
        const range = document.createRange();
        range.setStart(text, text.textContent!.indexOf('pennant'));
        range.setEnd(text, range.startOffset + 'pennant'.length);
        const { x, y, width, height } = range.getBoundingClientRect();
        return { x: x + width / 2, y: y + height / 2 };
      });
      const typed = tracked ? '+[ Salute.]' : ' Salute.';
      await page.mouse.dblclick(word.x, word.y);
      await enter(page);
      expect(await saved(page)).toEqual({ paragraphs: [tracked ? 'Hoist the -[pennant]' : 'Hoist the ', ` at dawn.${typed}`, 'After'], failures: 0 });
      await caret(page, 1, '', 0);
      await page.keyboard.press('Control+z');
      expect(await saved(page)).toEqual({ paragraphs: [`Hoist the pennant at dawn.${typed}`, 'After'], failures: 0 });
    });

    test(`Enter over a word in a content control, which the session does not split, keeps the word${suffix}`, async ({ page }) => {
      const control = `<w:sdt><w:sdtPr><w:tag w:val="flag"/></w:sdtPr><w:sdtContent>${run('red pennant now')}</w:sdtContent></w:sdt>`;
      await open(page, p(run('Hoist the ') + control + run(' at dawn.')), 'pennant', 0, { tracked });
      await selectTo(page, 0, 'pennant', 'pennant'.length);
      await enter(page);
      expect(await page.evaluate(() => window.getSelection()!.toString())).toBe('pennant');
      expect(await saved(page)).toEqual({ paragraphs: ['Hoist the red pennant now at dawn.', 'After'], failures: 1 });
    });
  }
});

test.describe('typing into a paragraph whose only content is a note citation', () => {
  for (const [name, body, options, expected] of [
    ['continuous view', p(citation()), {}, '[1]X'],
    ['tracked view', p(citation()), { tracked: true }, '[1]+[X]'],
  ] as const) {
    test(`${name}: the text is saved after the citation`, async ({ page }) => {
      await open(page, body, '', 0, options);
      await page.keyboard.type('X');
      expect(await saved(page)).toEqual({ paragraphs: [expected, 'After'], failures: 0 });
    });
  }

  for (const [name, options] of [['continuous view', {}], ['page view', { paginated: true }]] as const) {
    test(`${name}: after deleting the word before the citation and coming back, the text is saved after it`, async ({ page }) => {
      // The deletion leaves the emptied run before the citation, which shows nothing.
      await open(page, p(run('Word') + citation()), 'Word', 4, options);
      for (let i = 0; i < 4; i++) await page.keyboard.press('Backspace');
      await caret(page, 1, '', 0);
      await caret(page, 0, '', 0);
      await page.keyboard.type('X');
      expect(await saved(page)).toEqual({ paragraphs: ['[1]X', 'After'], failures: 0 });
    });
  }

  // Beside a tracked deletion or a second citation at one offset, an insertion's side cannot name a place among them, so
  // it passes no citation (#1940): these rows check only that the text is kept, where it was refused and lost.
  for (const [name, body, options, word] of [
    ['two citations', p(citation(1) + citation(2)), {}, false],
    ['tracked view, after deleting the word before the citation', p(run('Word') + citation()), { tracked: true }, true],
  ] as const) {
    test(`${name}: the text typed is kept`, async ({ page }) => {
      await open(page, body, word ? 'Word' : '', word ? 4 : 0, options);
      if (word) {
        for (let i = 0; i < 4; i++) await page.keyboard.press('Backspace');
        await caret(page, 1, '', 0);
        await caret(page, 0, '', 0);
      }
      await page.keyboard.type('X');
      const result = await saved(page);
      expect(result.failures).toBe(0);
      expect(result.paragraphs[0]).toContain('X');
      expect(result.paragraphs[0]).toContain('[1]');
    });
  }

  test('Bold on a word typed after the citation formats that word', async ({ page }) => {
    // The span path sent the placeholder as text, and its fallback, with no text held to anchor on, sent "seeundefined".
    await open(page, p(citation()), '', 0);
    await page.keyboard.type('see');
    for (let i = 0; i < 3; i++) await page.keyboard.press('Shift+ArrowLeft');
    await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
    await page.keyboard.press('Control+b');
    expect(await saved(page)).toEqual({ paragraphs: ['[1]see', 'After'], failures: 0 });
    const bold = await page.evaluate(() => {
      const w = window as any;
      const session = w.Docxodus.openTypedSession(w.editor.save());
      try {
        const id = Object.keys(session.project().anchorIndex).find((anchor: string) => anchor.startsWith('p:body:'))!;
        const doc = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml');
        const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        return Array.from(doc.getElementsByTagNameNS(W, 'r'))
          .filter((r) => (r.textContent ?? '').includes('see'))
          .every((r) => r.getElementsByTagNameNS(W, 'b').length > 0);
      } finally {
        session.close();
      }
    });
    expect(bold).toBe(true);
  });

  test('a line break typed after the citation is saved after it', async ({ page }) => {
    await open(page, p(citation()), '', 0);
    await page.keyboard.type('X');
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type('Y');
    expect(await saved(page)).toEqual({ paragraphs: ['[1]X|Y', 'After'], failures: 0 });
  });
});
