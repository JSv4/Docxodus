import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// A paragraph the session holds empty, or one whose last line or only content shows nothing, is drawn with a space the
// session does not hold, so the line has height and the caret has somewhere to stand. The editor told that placeholder
// from the document's own spaces by guessing from whitespace, and guessed wrong when the document's text was itself
// white space, or the user typed spaces beside the placeholder (issue #1940): typing after a lone line break was
// refused, a paragraph of spaces lost them, a bold empty paragraph saved its typed text with a leading space, a list
// item's typed leading spaces moved every later offset, Enter after trailing spaces split after the first, and a space
// typed on an empty last line came back with a second line break.

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (content: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>`;
const listItem = (content: string) => p(content, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
const lineBreak = '<w:r><w:br/></w:r>';
const fieldCharacter = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const fieldCode = (code: string) => `<w:r><w:instrText xml:space="preserve">${code}</w:instrText></w:r>`;
/** `{ IF { MERGEFIELD Flag } = "none" "" "flagged" }`, whose cached result is empty: the paragraph shows the field as one
 *  unit that shows nothing. */
const emptyIfField = fieldCharacter('begin') + fieldCode(' IF ') + fieldCharacter('begin') + fieldCode(' MERGEFIELD Flag ')
  + fieldCharacter('separate') + run('none') + fieldCharacter('end') + fieldCode(' = "none" "" "flagged" ')
  + fieldCharacter('separate') + fieldCharacter('end');

/** A 20 px picture, inline in the text, floating beside it (`wp:anchor`), or placed on the page, which page view moves
 *  out of its paragraph; its image is relationship `rPic`. */
function picture(floating: boolean, placed = false): string {
  const graphic = `<wp:extent cx="254000" cy="254000"/><wp:docPr id="1" name="Picture 1" descr="Mark"/><a:graphic>`
    + `<a:graphicData uri="${PIC_NS}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="mark.png"/><pic:cNvPicPr/></pic:nvPicPr>`
    + '<pic:blipFill><a:blip r:embed="rPic"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm>'
    + '<a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
    + '</pic:pic></a:graphicData></a:graphic>';
  return floating
    ? '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" '
      + 'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
      + (placed
        ? '<wp:positionH relativeFrom="page"><wp:posOffset>3657600</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page">'
          + '<wp:posOffset>2743200</wp:posOffset></wp:positionV>'
        : '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph">'
          + '<wp:posOffset>0</wp:posOffset></wp:positionV>')
      + `${graphic.replace('<wp:docPr', placed ? '<wp:wrapNone/><wp:docPr' : '<wp:wrapSquare wrapText="bothSides"/><wp:docPr')}</wp:anchor></w:drawing></w:r>`
    : `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${graphic}</wp:inline></w:drawing></w:r>`;
}

/** A 1×1 PNG, built here so the fixture needs no file. */
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');

/** A document whose body is `body`, with a styles part, a numbering part defining list 1 (decimal) and the picture. */
function documentWith(body: string): Uint8Array {
  const parts: { name: string; data: Buffer }[] = [
    { name: '[Content_Types].xml', data: xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      + '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>') },
    { name: '_rels/.rels', data: xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rDoc" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`) },
    { name: 'word/_rels/document.xml.rels', data: xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rStyles" Type="${R_NS}/styles" Target="styles.xml"/>`
      + `<Relationship Id="rNum" Type="${R_NS}/numbering" Target="numbering.xml"/>`
      + `<Relationship Id="rPic" Type="${R_NS}/image" Target="media/mark.png"/></Relationships>`) },
    { name: 'word/document.xml', data: xml(`<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" `
      + `xmlns:pic="${PIC_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>`
      + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>') },
    { name: 'word/styles.xml', data: xml(`<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr>`
      + '</w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>') },
    { name: 'word/numbering.xml', data: xml(`<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">`
      + '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
      + '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>') },
    { name: 'word/media/mark.png', data: PNG },
  ];
  return storedZip(parts);
}

async function open(page: Page, body: string, paginated = false) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, paginated }) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [] as unknown[];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { paginated, onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
  }, { bytes: Array.from(documentWith(body)), paginated });
}

/** Put the caret in block `index`: at its end, or `offset` characters into its text node holding `text`. */
async function caret(page: Page, index: number, text?: string, offset = 0) {
  await page.evaluate(({ index, text, offset }) => {
    const block: HTMLElement = (window as any).blocks()[index];
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(false);
    if (text !== undefined) {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      let node = walker.nextNode();
      while (node && !(node.textContent ?? '').includes(text)) node = walker.nextNode();
      if (!node) throw new Error(`no text node holds "${text}"`);
      range.setStart(node, (node.textContent ?? '').indexOf(text) + offset);
      range.collapse(true);
    }
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { index, text, offset });
  await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
}

/** Leave the editor, then read each saved body paragraph: its text (a field's cached results with it), with `|` for a
 *  line break, a tab as `\t`,
 *  `[picture]` for a picture, `**` around bold text and `_` around italic text; and the edits the editor reported
 *  refused. */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  return page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const ids = Object.keys(session.project().anchorIndex).filter((id) => /^(p|li):body:/.test(id));
      const paragraphs = ids.map((id) => {
        let out = '';
        const walk = (el: Element) => {
          for (const child of Array.from(el.children)) {
            if (child.localName === 'drawing') { out += '[picture]'; continue; }
            if (child.namespaceURI !== W || child.localName === 'pPr' || child.localName === 'rPr') continue;
            const bold = child.localName === 'r' && child.getElementsByTagNameNS(W, 'b').length > 0;
            const italic = child.localName === 'r' && child.getElementsByTagNameNS(W, 'i').length > 0;
            out += (bold ? '**' : '') + (italic ? '_' : '');
            if (child.localName === 't') out += child.textContent ?? '';
            else if (child.localName === 'br') out += '|';
            else if (child.localName === 'tab') out += '\t';
            else walk(child);
            out += (italic ? '_' : '') + (bold ? '**' : '');
          }
        };
        walk(new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').documentElement);
        return out.replace(/\*\*\*\*/g, '').replace(/__/g, '');
      });
      return { paragraphs, refused: w.failures.length };
    } finally {
      session.close();
    }
  });
}

test.describe('Placeholder spaces and the document\'s own spaces (issue #1940)', () => {
  test('typing after a paragraph\'s only line break goes in after it', async ({ page }) => {
    await open(page, p(lineBreak) + p(run('After')));
    await caret(page, 0);
    await page.keyboard.type('xy');
    expect(await saved(page)).toEqual({ paragraphs: ['|xy', 'After'], refused: 0 });
  });

  test('control: typing after a line break that ends a paragraph\'s text', async ({ page }) => {
    await open(page, p(run('ab') + lineBreak) + p(run('After')));
    await caret(page, 0);
    await page.keyboard.type('xy');
    expect(await saved(page)).toEqual({ paragraphs: ['ab|xy', 'After'], refused: 0 });
  });

  test('a paragraph of spaces keeps them when text is typed after them', async ({ page }) => {
    await open(page, p(run('Before')) + p(run('   ')) + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('ab');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', '   ab', 'After'], refused: 0 });
  });

  test('Enter at the end of a paragraph of spaces leaves them in it', async ({ page }) => {
    await open(page, p(run('Before')) + p(run('   ')) + p(run('After')));
    await caret(page, 1);
    await page.keyboard.press('Enter');
    await page.keyboard.type('n');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', '   ', 'n', 'After'], refused: 0 });
  });

  test('control: an empty paragraph takes the typed text alone', async ({ page }) => {
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('ab');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'ab', 'After'], refused: 0 });
  });

  for (const [floating, paginated] of [[true, false], [true, true], [false, false]]) {
    test(`a space typed after a paragraph's only picture (${floating ? 'floating' : 'inline, a control'}${paginated ? ', page view' : ''}) is kept`, async ({ page }) => {
      await open(page, p(picture(floating)) + p(run('After')), paginated);
      await caret(page, 0);
      await page.keyboard.type(' caption');
      await page.keyboard.press('Enter');
      await page.keyboard.type('n');
      expect(await saved(page)).toEqual({ paragraphs: ['[picture] caption', 'n', 'After'], refused: 0 });
    });
  }

  test('control: Enter right after typing into an empty paragraph splits after the typed text', async ({ page }) => {
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('abc');
    await page.keyboard.press('Enter');
    await page.keyboard.type('n');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'abc', 'n', 'After'], refused: 0 });
  });

  test('Enter after typing two spaces into an empty paragraph keeps both spaces', async ({ page }) => {
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('ab  ');
    await page.keyboard.press('Enter');
    await page.keyboard.type('n');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'ab  ', 'n', 'After'], refused: 0 });
  });

  test('plain text in an empty paragraph keeps spaces at both ends and before a break', async ({ page }) => {
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('  first ');
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type('second   ');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', '  first |second   ', 'After'], refused: 0 });
  });

  test('control: Bold right after typing into an empty paragraph takes the selected text', async ({ page }) => {
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('abcd');
    await page.keyboard.press('Shift+ArrowLeft');
    await page.keyboard.press('Shift+ArrowLeft');
    await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
    await page.keyboard.press('Control+b');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'ab**cd**', 'After'], refused: 0 });
  });

  test('in page view, a space typed after a paragraph\'s only picture, which the page places outside it, is kept', async ({ page }) => {
    await open(page, p(picture(true, true)) + p(run('After')), true);
    await caret(page, 0);
    await page.keyboard.type(' caption');
    await page.keyboard.press('Enter');
    await page.keyboard.type('n');
    // The text goes in before the picture's anchor, which the page shows elsewhere, as on main: only the text is read.
    const { paragraphs, refused } = await saved(page);
    expect({ paragraphs: paragraphs.map((text) => text.replace('[picture]', '')), refused }).toEqual({ paragraphs: [' caption', 'n', 'After'], refused: 0 });
  });

  // A command run before the typed text is committed measures its offsets as that commit will place the text: beside a
  // picture or a field, by spans of the text, with the spaces typed before it.
  for (const [name, content, paginated, shown] of [
    ['a floating picture', picture(true), false, '[picture]'],
    ['an inline picture', picture(false), false, '[picture]'],
    ['a picture the page places outside the paragraph (page view)', picture(true, true), true, '[picture]'],
    ['a field that shows nothing', emptyIfField, false, 'none'],
  ] as const) {
    test(`Bold on text just typed after a paragraph's only content, ${name}, takes that text`, async ({ page }) => {
      await open(page, p(content) + p(run('After')), paginated);
      await caret(page, 0);
      await page.keyboard.type(' caption');
      for (let i = 0; i < 'caption'.length; i++) await page.keyboard.press('Shift+ArrowLeft');
      await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
      await page.keyboard.press('Control+b');
      // (Page view puts the text before the anchor of a picture it shows elsewhere, as on main: only the text is read.)
      const { paragraphs, refused } = await saved(page);
      const text = paginated ? paragraphs.map((text) => text.replace('[picture]', '')) : paragraphs;
      expect({ paragraphs: text, refused }).toEqual({ paragraphs: [`${paginated ? '' : shown} **caption**`, 'After'], refused: 0 });
    });
  }

  test('Tab after text just typed after a paragraph\'s only picture goes after that text', async ({ page }) => {
    await open(page, p(picture(true)) + p(run('After')));
    await caret(page, 0);
    await page.keyboard.type(' caption');
    await page.keyboard.press('Tab');
    await page.keyboard.type('z');
    expect(await saved(page)).toEqual({ paragraphs: ['[picture] caption\tz', 'After'], refused: 0 });
  });

  // A paragraph committed from its start, the spaces that commit dropped still on the page, takes later edits by spans of
  // the text the session holds.
  test('text typed after a redo with nothing to redo, in an empty paragraph just typed into, goes in after it', async ({ page }) => {
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('ab');
    await page.keyboard.press('Control+y');
    await page.keyboard.type('c');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'abc', 'After'], refused: 0 });
  });

  test('bold text pasted after a redo with nothing to redo, in an empty paragraph just typed into, stays bold', async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('ab');
    await page.keyboard.press('Control+y');
    await page.evaluate(async () => {
      await navigator.clipboard.write([new ClipboardItem({
        'text/html': new Blob(['<b>XY</b>'], { type: 'text/html' }), 'text/plain': new Blob(['XY'], { type: 'text/plain' }),
      })]);
    });
    await page.keyboard.press('Control+V');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'ab**XY**', 'After'], refused: 0 });
  });

  test('text typed at the end of a list item whose first commit kept its trailing spaces goes in after them', async ({ page }) => {
    await open(page, p(run('Before')) + listItem('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('ab  ');
    await caret(page, 2);
    await caret(page, 1);
    await page.keyboard.type('c');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'ab  c', 'After'], refused: 0 });
  });

  test('a space typed before Shift+Enter in an empty paragraph whose mark is italic is kept', async ({ page }) => {
    await open(page, p(run('Before')) + p('', '<w:rPr><w:i/></w:rPr>') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('abc ');
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type('d');
    // (The text typed after the break is not italic: the browser types it outside the italic run, as on main.)
    expect(await saved(page)).toEqual({ paragraphs: ['Before', '_abc _|d', 'After'], refused: 0 });
  });

  test('a space typed at the end of an empty paragraph whose mark is bold stays bold, once', async ({ page }) => {
    await open(page, p(run('Before')) + p('', '<w:rPr><w:b/></w:rPr>') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('abc ');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', '**abc **', 'After'], refused: 0 });
  });

  test('text typed into an empty paragraph whose mark is bold has no leading space', async ({ page }) => {
    await open(page, p(run('Before')) + p('', '<w:rPr><w:b/></w:rPr>') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('abc');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', '**abc**', 'After'], refused: 0 });
  });

  /** An empty list item typed into, left, then given two leading spaces; the caret then after `  ab`. */
  async function respacedItem(page: Page) {
    await open(page, p(run('Before')) + listItem('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('abcd');
    await caret(page, 2);
    await caret(page, 1, 'abcd');
    await page.keyboard.type('  ');
    await caret(page, 1, 'abcd', 2);
  }

  test('Enter in a list item after leading spaces typed into it splits at the caret', async ({ page }) => {
    await respacedItem(page);
    await page.keyboard.press('Enter');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', '  ab', 'cd', 'After'], refused: 0 });
  });

  test('Bold in a list item after leading spaces typed into it takes the selected text', async ({ page }) => {
    await respacedItem(page);
    await page.keyboard.press('Shift+End');
    await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
    await page.keyboard.press('Control+b');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', '  ab**cd**', 'After'], refused: 0 });
  });

  test('Enter after a paragraph\'s trailing spaces leaves all of them before the split', async ({ page }) => {
    await open(page, p(run('Hello   ')) + p(run('After')));
    await caret(page, 0);
    await page.keyboard.press('Enter');
    await page.keyboard.type('n');
    expect(await saved(page)).toEqual({ paragraphs: ['Hello   ', 'n', 'After'], refused: 0 });
  });

  test('a space typed on the new line after Shift+Enter in an empty paragraph is kept, with one line break', async ({ page }) => {
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('abc');
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type(' ');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'abc| ', 'After'], refused: 0 });
  });

  test('control: a letter typed on the new line after Shift+Enter in an empty paragraph', async ({ page }) => {
    await open(page, p(run('Before')) + p('') + p(run('After')));
    await caret(page, 1);
    await page.keyboard.type('abc');
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type('x');
    expect(await saved(page)).toEqual({ paragraphs: ['Before', 'abc|x', 'After'], refused: 0 });
  });
});

for (const space of [' ', '\u00a0']) {
  test(`a paragraph containing one U+${space.charCodeAt(0).toString(16)} keeps it before new text`, async ({ page }) => {
    await open(page, p(run(space)) + p(run('After')));
    await caret(page, 0);
    await page.keyboard.type('ab');
    expect(await saved(page)).toEqual({ paragraphs: [space + 'ab', 'After'], refused: 0 });
  });
}

for (const keepFirst of [false, true]) {
  test(`deleting a pasted picture after a commit without a redraw (keep first: ${keepFirst})`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, p('') + p(run('After')));
    await caret(page, 0);
    await page.keyboard.type('ab');
    await page.keyboard.press('Control+y');
    const img = (alt: string) => `<img src="data:image/png;base64,${PNG.toString('base64')}" alt="${alt}">`;
    await page.evaluate(async (html) => {
      await navigator.clipboard.write([new ClipboardItem({
        'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([''], { type: 'text/plain' }),
      })]);
    }, (keepFirst ? img('first') : '') + img('last'));
    await page.keyboard.press('Control+v');
    await page.keyboard.press('Control+y');
    const last = page.locator('[data-anchor] img[alt="last"]');
    await last.evaluate((image) => {
      const parent = image.parentNode!;
      window.getSelection()!.collapse(parent, Array.prototype.indexOf.call(parent.childNodes, image) + 1);
    });
    await page.keyboard.press('Backspace');
    expect(await saved(page)).toEqual({ paragraphs: [keepFirst ? 'ab[picture]' : 'ab', 'After'], refused: 0 });
    await expect(last).toHaveCount(0);
  });
}
