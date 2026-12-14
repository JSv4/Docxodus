import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// Some content takes no room in a paragraph's text and holds no caret: a tracked deletion shown inline, a picture, a
// field that shows nothing, a note citation. One offset in the text names every side of it, so a caret beside it could
// come back on the wrong side, and typed text could be saved on the wrong side (issue #1940):
// - Enter just before a note citation left the caret after it on the new line;
// - text typed right after a citation was saved before it;
// - after a format with a collapsed caret, a caret right after a tracked deletion came back before it;
// - End before a tab at the end of a line left the caret before the tab's empty box, so text went in before the tab.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REV = 'w:author="Counsel A" w:date="2026-05-01T09:00:00Z"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const deleted = (text: string) => `<w:del w:id="9" ${REV}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const citation = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
const tab = '<w:r><w:tab/></w:r>';
const fieldChar = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
/** An IF field drawn as one atom, showing `flag`. */
const ifField = fieldChar('begin') + '<w:r><w:instrText xml:space="preserve"> IF 1 = 1 "flag" "" </w:instrText></w:r>'
  + fieldChar('separate') + run('flag') + fieldChar('end');
const p = (content: string) => `<w:p>${content}</w:p>`;

/** A document whose body is `body` followed by `After`, with one footnote. */
function docx(body: string): Uint8Array {
  const override = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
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
      + `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${run(' The note.')}</w:p></w:footnote></w:footnotes>`,
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

/** Open `body` (with tracked changes shown when `tracked`) and put the caret in the block holding `text`: `at` characters
 *  into the first text node holding `node`, or with `node` empty, at the block's end. */
async function open(page: Page, body: string, text: string, node: string, at: number, tracked = false) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, tracked, text, node, at }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { ...(tracked ? { trackedChanges: 1 } : {}), onEditFailed: (failure: unknown) => w.failures.push(failure) });
    const block = Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((candidate) => (candidate.textContent ?? '').includes(text))!;
    block.focus();
    const range = document.createRange();
    if (!node) {
      range.selectNodeContents(block);
      range.collapse(false);
    } else {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        const found = (n.textContent ?? '').indexOf(node);
        if (found < 0) continue;
        range.setStart(n, found + at);
        break;
      }
      range.collapse(true);
    }
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { bytes: Array.from(docx(body)), tracked, text, node, at });
  await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
}

/** Blur, then read each saved body paragraph: its text, with `+[…]` inserted text, `-[…]` deleted text, `[1]` the note
 *  citation, `⇥` a tab and `⟦…⟧` around a field (its code left out); and the number of edits refused. */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate((W) => {
    const w = window as any;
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
            if (name === 'pPr' || name === 'rPr' || name === 'instrText') continue;
            if (name === 'ins' || name === 'del') { out += name === 'ins' ? '+[' : '-['; walk(child); out += ']'; }
            else if (name === 't' || name === 'delText') out += child.textContent ?? '';
            else if (name === 'tab') out += '⇥';
            else if (name === 'footnoteReference') out += `[${child.getAttributeNS(W, 'id')}]`;
            else if (name === 'fldChar') {
              const type = child.getAttributeNS(W, 'fldCharType');
              out += type === 'begin' ? '⟦' : type === 'end' ? '⟧' : '';
            } else walk(child);
          }
        };
        walk(doc.documentElement);
        return out;
      });
      return { paragraphs, failures: w.failures.length };
    } finally {
      session.close();
    }
  }, W);
}

test.describe('a note citation', () => {
  const body = p(run('Keep this') + citation + run(' rest'));

  test('Enter just before it, then typing: the text goes before it on the new line', async ({ page }) => {
    await open(page, body, 'Keep', 'Keep this', 'Keep this'.length);
    await page.keyboard.press('Enter');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this', 'z[1] rest', 'After'], failures: 0 });
  });

  test('typing right after it saves the text after it', async ({ page }) => {
    await open(page, body, 'Keep', ' rest', 0);
    await page.keyboard.type('X');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this[1]X rest', 'After'], failures: 0 });
  });

  test('typing right after it, at the end of the paragraph, saves the text after it', async ({ page }) => {
    await open(page, p(run('Keep this') + citation), 'Keep', '', 0);
    await page.keyboard.type('X');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this[1]X', 'After'], failures: 0 });
  });

  test('control: typing right before it saves the text before it', async ({ page }) => {
    await open(page, body, 'Keep', 'Keep this', 'Keep this'.length);
    await page.keyboard.type('X');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep thisX[1] rest', 'After'], failures: 0 });
  });

  test('control: typing between a tracked deletion and it saves the text between them', async ({ page }) => {
    await open(page, p(run('Keep') + deleted(' gone') + citation + run(' rest')), 'Keep', 'Keep', 'Keep'.length, true);
    // The caret goes past the deletion, which holds no caret, with the arrow key.
    await page.keyboard.press('ArrowRight');
    await page.keyboard.type('X');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep-[ gone]+[X][1] rest', 'After'], failures: 0 });
  });

  test('with tracking on, text typed right after a note just inserted is saved after its citation', async ({ page }) => {
    // A note inserted with tracking on is cited in a tracked insertion of its own (#1940 review).
    await open(page, p(run('Keep this rest')), 'Keep', 'Keep this', 'Keep this'.length, true);
    await page.evaluate(() => (window as any).editor.insertFootnote('Fresh note.'));
    await page.evaluate(() => {
      const citation = document.querySelector('a.footnote-ref')!;
      (citation.closest('[data-anchor]') as HTMLElement).focus();
      const range = document.createRange();
      range.setStartAfter(citation);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.type('X');
    const result = await saved(page);
    expect(result.failures).toBe(0);
    expect(result.paragraphs[0]).toMatch(/^Keep this\+\[\[\d+\]\]\+\[X\] rest$/);
  });

  test('Ctrl+B with the caret right after it keeps the caret after it', async ({ page }) => {
    await open(page, body, 'Keep', ' rest', 0);
    await page.keyboard.press('Control+b');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this[1]z rest', 'After'], failures: 0 });
  });
});

test.describe('a tracked deletion, after a format with a collapsed caret', () => {
  test('a caret right after a deletion inside the paragraph comes back after it', async ({ page }) => {
    await open(page, p(run('Hello ') + deleted('gone') + run(' world')), 'Hello', ' world', 0, true);
    await page.keyboard.press('Control+b');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Hello -[gone]+[z] world', 'After'], failures: 0 });
  });

  test('a caret right after a deletion that ends the paragraph comes back after it', async ({ page }) => {
    await open(page, p(run('Keep this') + deleted(' tail')), 'Keep', '', 0, true);
    await page.keyboard.press('Control+b');
    await page.keyboard.type('x');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this-[ tail]+[x]', 'After'], failures: 0 });
  });

  test('a caret right after a deletion that holds a note citation comes back after the deletion', async ({ page }) => {
    // The deleted citation is part of its deletion, not an island of its own beside it.
    const deletion = `<w:del w:id="9" ${REV}><w:r><w:delText xml:space="preserve">old</w:delText></w:r>${citation}</w:del>`;
    await open(page, p(run('Hello ') + deletion + run(' world')), 'Hello', ' world', 0, true);
    await page.keyboard.press('Control+b');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Hello -[old[1]]+[z] world', 'After'], failures: 0 });
  });

  test('control: a caret right before the deletion comes back before it', async ({ page }) => {
    await open(page, p(run('Hello ') + deleted('gone') + run(' world')), 'Hello', 'Hello ', 'Hello '.length, true);
    await page.keyboard.press('Control+b');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Hello +[z]-[gone] world', 'After'], failures: 0 });
  });
});

test.describe('End before what holds no caret at the end of a line', () => {
  for (const [name, tail, expected] of [
    ['a tab', '', 'Pennant ⇥z'],
    ['a tab and a field', ifField, 'Pennant ⇥⟦flag⟧z'],
    ['a tab and a note citation', citation, 'Pennant ⇥[1]z'],
  ]) {
    test(`after ${name}, End then typing puts the text at the line's end`, async ({ page }) => {
      await open(page, p(run('Pennant ') + tab + tail), 'Pennant', 'Pennant', 2);
      await page.keyboard.press('End');
      await page.keyboard.type('z');
      expect(await saved(page)).toEqual({ paragraphs: [expected, 'After'], failures: 0 });
    });
  }

  test('in a paragraph holding only a tab, End then typing puts the text after the tab', async ({ page }) => {
    await open(page, p(tab), '', '', 0);
    await page.evaluate(() => {
      // The caret at the paragraph's start, before the tab.
      const block = document.activeElement as HTMLElement;
      const range = document.createRange();
      range.selectNodeContents(block);
      range.collapse(true);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.press('End');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['⇥z', 'After'], failures: 0 });
  });

  test('control: End then typing at a line that ends in a tracked deletion puts the text after the deletion', async ({ page }) => {
    await open(page, p(run('Keep this') + deleted(' tail')), 'Keep', 'Keep', 2, true);
    await page.keyboard.press('End');
    await page.keyboard.type('x');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this-[ tail]+[x]', 'After'], failures: 0 });
  });

  test('End then typing at a line that ends in a note citation puts the text after the citation', async ({ page }) => {
    await open(page, p(run('Keep this') + citation), 'Keep', 'Keep', 2);
    await page.keyboard.press('End');
    await page.keyboard.type('X');
    expect(await saved(page)).toEqual({ paragraphs: ['Keep this[1]X', 'After'], failures: 0 });
  });

  test('with text after the tab, End then typing puts the text after that text', async ({ page }) => {
    await open(page, p(run('Pennant ') + tab + run('blue')), 'Pennant', 'Pennant', 2);
    await page.keyboard.press('End');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Pennant ⇥bluez', 'After'], failures: 0 });
  });

  test('on a wrapped line, End past a tab ends the line where the browser does, so Home goes to its start', async ({ page }) => {
    // The caret is not drawn at the next line's start, where Home, ArrowUp or ArrowDown would act from (#1940 review).
    const clause = 'The Company shall deliver to each Investor the annual financial statements within ninety days after the end '
      + 'of each fiscal year of the Company.';
    await open(page, p(run('1.1') + tab + run(clause)), '1.1', '1.1', 1);
    await page.evaluate(() => { (document.activeElement as HTMLElement).style.width = '300px'; });
    await page.keyboard.press('End');
    await page.keyboard.press('Home');
    await page.keyboard.type('Z');
    expect(await saved(page)).toEqual({ paragraphs: ['Z1.1⇥' + clause, 'After'], failures: 0 });
  });

  test('control: End on the first line of a wrapped paragraph keeps the caret on that line', async ({ page }) => {
    const words = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda omicron sigma upsilon';
    await open(page, p(run(words)), 'alpha', 'alpha', 0);
    const line = await page.evaluate(() => {
      const block = document.activeElement as HTMLElement;
      block.style.width = '160px';
      const top = (node: Node, offset: number) => {
        const range = document.createRange();
        range.setStart(node, offset);
        range.setEnd(node, offset + 1);
        return range.getBoundingClientRect().top;
      };
      const text = Array.from(block.querySelectorAll('span')).map((span) => span.firstChild).find((node) => node?.nodeType === 3)!;
      return top(text, 0);
    });
    await page.keyboard.press('End');
    const caretTop = await page.evaluate(() => {
      const range = window.getSelection()!.getRangeAt(0);
      // The character before the caret is on the caret's line at a line's end.
      const before = document.createRange();
      before.setStart(range.startContainer, Math.max(0, range.startOffset - 1));
      before.setEnd(range.startContainer, range.startOffset);
      return before.getBoundingClientRect().top;
    });
    expect(Math.abs(caretTop - line)).toBeLessThan(2);
  });

  test('control: End on a line that does not end in a tab is the browser\'s', async ({ page }) => {
    await open(page, p(run('Pennant ') + tab + run('blue')) + p(run('Plain line')), 'Plain', 'Plain', 2);
    await page.keyboard.press('End');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['Pennant ⇥blue', 'Plain linez', 'After'], failures: 0 });
  });
});
