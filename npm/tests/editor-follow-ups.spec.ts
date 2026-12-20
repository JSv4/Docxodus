import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// Editor follow-ups found while fixing #1940 (issue #1961), each checked on the saved document:
// - a tracked list item's number, drawn inside its revision's chrome, had no separator, so text typed into a new item made
//   with Enter showed before the number, and a copy across blocks left the number out;
// - Enter after a paragraph's only picture moved the picture into the new paragraph, and Enter before it put the caret
//   after it; in page view, text typed into a paragraph whose only content is a picture placed on the page went in before
//   the picture's anchor;
// - a paragraph whose only text is the document's own no-break space was taken for an empty one;
// - ArrowDown skipped a paragraph's last line when that line, after a line break, held a tab: the page drew the tab and the
//   text after it on the line before;
// - in page view, with a header opened in place, Backspace at the start of the first body paragraph tried to join it to
//   the header;
// - a match inside a text box could not be replaced, and text typed after a text box in its paragraph was refused.

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const REV = 'w:author="Counsel A" w:date="2026-05-01T09:00:00Z"';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (content: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>`;
const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const li = (content: string) => p(content, numPr);
const trackedLi = (content: string) => p(`<w:ins w:id="61" ${REV}>${content}</w:ins>`, `${numPr}<w:rPr><w:ins w:id="60" ${REV}/></w:rPr>`);
const citation = (id = 1) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const br = '<w:r><w:br/></w:r>';
const tab = '<w:r><w:tab/></w:r>';

function picture(floating: boolean): string {
  const graphic = `<wp:extent cx="254000" cy="254000"/><wp:docPr id="1" name="Picture 1" descr="Mark"/><a:graphic>`
    + `<a:graphicData uri="${PIC_NS}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="mark.png"/><pic:cNvPicPr/></pic:nvPicPr>`
    + '<pic:blipFill><a:blip r:embed="rPic"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm>'
    + '<a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
    + '</pic:pic></a:graphicData></a:graphic>';
  return floating
    ? '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" '
      + 'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
      + '<wp:positionH relativeFrom="page"><wp:posOffset>3657600</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page">'
      + '<wp:posOffset>2743200</wp:posOffset></wp:positionV>'
      + `${graphic.replace('<wp:docPr', '<wp:wrapNone/><wp:docPr')}</wp:anchor></w:drawing></w:r>`
    : `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${graphic}</wp:inline></w:drawing></w:r>`;
}

const textBox = (text: string) => '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" '
  + 'relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
  + '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph">'
  + '<wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="2540000" cy="508000"/><wp:wrapSquare wrapText="bothSides"/>'
  + '<wp:docPr id="7" name="Text Box 7"/><a:graphic><a:graphicData uri="' + WPS_NS + '"><wps:wsp><wps:cNvSpPr txBox="1"/>'
  + '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
  + `<wps:txbx><w:txbxContent><w:p>${run(text)}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>`
  + '</wp:anchor></w:drawing></w:r>';

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');

/** A document whose body is `body`, with styles, numbering (list 1, decimal), two footnotes, a picture and, given
 *  `header`, a default header holding that text. */
function docx(body: string, header?: string): Uint8Array {
  const ct = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const note = (id: number, text: string) => `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r>${run(text)}</w:p></w:footnote>`;
  const parts: { name: string; data: Buffer }[] = [
    { name: '[Content_Types].xml', data: xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
      + ct('document', 'document.main') + ct('styles', 'styles') + ct('numbering', 'numbering') + ct('footnotes', 'footnotes')
      + (header ? ct('header1', 'header') : '') + '</Types>') },
    { name: '_rels/.rels', data: xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`) },
    { name: 'word/_rels/document.xml.rels', data: xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + rel('rStyles', 'styles', 'styles.xml') + rel('rNum', 'numbering', 'numbering.xml') + rel('rNotes', 'footnotes', 'footnotes.xml')
      + rel('rPic', 'image', 'media/mark.png') + (header ? rel('rHdr', 'header', 'header1.xml') : '') + '</Relationships>') },
    { name: 'word/document.xml', data: xml(`<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" `
      + `xmlns:pic="${PIC_NS}" xmlns:wps="${WPS_NS}"><w:body>${body}<w:sectPr>`
      + (header ? '<w:headerReference w:type="default" r:id="rHdr"/>' : '')
      + '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>'
      + '</w:sectPr></w:body></w:document>') },
    { name: 'word/styles.xml', data: xml(`<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr>`
      + '</w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>') },
    { name: 'word/numbering.xml', data: xml(`<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">`
      + '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
      + '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>') },
    { name: 'word/footnotes.xml', data: xml(`<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + note(1, ' First note.') + note(2, ' Second note.') + '</w:footnotes>') },
    { name: 'word/media/mark.png', data: PNG },
  ];
  if (header) parts.push({ name: 'word/header1.xml', data: xml(`<w:hdr xmlns:w="${W_NS}"><w:p>${run(header)}</w:p></w:hdr>`) });
  return storedZip(parts);
}

type Options = { paginated?: boolean; tracked?: boolean; header?: string };

async function open(page: Page, body: string, options: Options = {}) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, paginated, tracked, hf }) => {
    const w = window as any;
    const container = document.createElement('div');
    container.id = 'host';
    document.body.appendChild(container);
    w.failures = [] as unknown[];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(bytes), w.Docxodus,
      { paginated, ...(hf ? { headerFooter: true } : {}), ...(tracked ? { trackedChanges: 1 } : {}),
        onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.blocks = () => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .filter((block) => !block.closest('[data-hf-band], .page-header, .page-footer'));
  }, { bytes: Array.from(docx(body, options.header)), paginated: !!options.paginated, tracked: !!options.tracked, hf: !!options.header });
}

/** Caret in body block `index`: at its end, `offset` into the text node holding `text`, or (text '') at its start. */
async function caret(page: Page, index: number, text?: string, offset = 0) {
  await page.evaluate(({ index, text, offset }) => {
    const block: HTMLElement = (window as any).blocks()[index];
    block.focus();
    const range = document.createRange();
    range.selectNodeContents(block);
    range.collapse(text === '');
    if (text) {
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

/** Blur, then each saved body paragraph's text: `+[…]` inserted, `[n]` a citation, `⇥` a tab, `|` a break, `[picture]`,
 *  `[box:…]` a text box and its text; and the number of edits the editor reported refused. A text box's own paragraphs
 *  are left out. */
async function saved(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await page.evaluate(() => new Promise((done) => setTimeout(done, 0)));
  return page.evaluate(() => {
    const w = window as any;
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const ids = Object.keys(session.project().anchorIndex).filter((anchor) => /^(p|li|h):body:/.test(anchor));
      const docs = ids.map((id) => new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml'));
      const paragraphs = docs.filter((doc) => !doc.documentElement.parentNode || true).map((doc) => {
        let out = '';
        const walk = (el: Element) => {
          for (const child of Array.from(el.children)) {
            const name = child.localName;
            if (name === 'drawing') {
              const box = child.getElementsByTagNameNS(W, 'txbxContent')[0];
              out += box ? `[box:${(box.textContent ?? '').trim()}]` : '[picture]';
              continue;
            }
            if (child.namespaceURI !== W || name === 'pPr' || name === 'rPr') continue;
            if (name === 'ins') { out += '+['; walk(child); out += ']'; }
            else if (name === 't') out += child.textContent ?? '';
            else if (name === 'tab') out += '⇥';
            else if (name === 'br') out += '|';
            else if (name === 'footnoteReference') out += `[${child.getAttributeNS(W, 'id')}]`;
            else walk(child);
          }
        };
        walk(doc.documentElement);
        return out;
      });
      const boxed = new Set(docs.flatMap((doc) => Array.from(doc.getElementsByTagNameNS(W, 'txbxContent'))
        .map((box) => (box.textContent ?? '').trim())));
      return { paragraphs: paragraphs.filter((text) => !boxed.has(text)), failures: (w.failures as any[]).length };
    } finally {
      session.close();
    }
  });
}

test.describe('a tracked list item\'s number', () => {
  test('a new item made with tracked Enter shows the text typed into it after its number', async ({ page }) => {
    await open(page, li(run('Item')) + p(run('After')), { tracked: true });
    await caret(page, 0);
    await page.keyboard.press('Enter');
    await page.keyboard.type('nn');
    const shown = await page.evaluate(() => (window as any).blocks()[1].textContent as string);
    expect(shown.indexOf('nn')).toBeGreaterThan(shown.indexOf('2.'));
    expect(shown.indexOf('2.')).toBeGreaterThanOrEqual(0);
    expect(await saved(page)).toEqual({ paragraphs: ['Item', '+[nn]', 'After'], failures: 0 });
  });

  test('an item added with tracking on has the separator after its number', async ({ page }) => {
    await open(page, li(run('Item')) + trackedLi(run('New')) + p(run('After')), { tracked: true });
    const separated = await page.evaluate(() => (window as any).blocks().slice(0, 2).map((block: HTMLElement) => {
      const separator = block.querySelector('[data-editor-list-separator]');
      // The separator comes after every piece of the number, the text after it.
      const text = Array.from(block.querySelectorAll('span:not([data-list-marker])')).find((span) => /Item|New/.test(span.textContent ?? ''));
      return !!separator && !!text && !!(separator.compareDocumentPosition(text) & Node.DOCUMENT_POSITION_FOLLOWING);
    }));
    expect(separated).toEqual([true, true]);
  });

  for (const [name, second, expected] of [
    ['a tracked one', trackedLi(run('New')), '1.\tItem\n2.\tNew'],
    ['an untracked one (a control)', li(run('Plain')), '1.\tItem\n2.\tPlain'],
  ] as const) {
    test(`a copy across an item and ${name} keeps both numbers and their tabs`, async ({ page }) => {
      await open(page, li(run('Item')) + second + p(run('After')), { tracked: true });
      const text = await page.evaluate(() => {
        const [first, next] = (window as any).blocks() as HTMLElement[];
        const textNodes = (block: HTMLElement) => {
          const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
          const nodes: Text[] = [];
          for (let n = walker.nextNode(); n; n = walker.nextNode())
            if ((n.textContent ?? '').trim() && !n.parentElement!.closest('[data-list-marker]')) nodes.push(n as Text);
          return nodes;
        };
        const start = textNodes(first)[0];
        const end = textNodes(next).pop()!;
        first.focus();
        const range = document.createRange();
        range.setStart(start, 0);
        range.setEnd(end, end.data.length);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
        const data = new DataTransfer();
        first.dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true }));
        return data.getData('text/plain');
      });
      expect(text).toBe(expected);
    });
  }
});

test.describe('a paragraph whose only content is a picture', () => {
  for (const [name, floating, paginated] of [
    ['an inline picture', false, false],
    ['an inline picture, in page view', false, true],
    ['a picture placed on the page', true, false],
    ['a picture placed on the page, in page view', true, true],
  ] as const) {
    test(`Enter after ${name}, then typing: the picture stays, and the text starts the new paragraph`, async ({ page }) => {
      await open(page, p(picture(floating)) + p(run('After')), { paginated });
      await caret(page, 0);
      await page.keyboard.press('Enter');
      await page.keyboard.type('n');
      expect(await saved(page)).toEqual({ paragraphs: ['[picture]', 'n', 'After'], failures: 0 });
    });
  }

  test('Enter before an inline picture, then typing: the picture goes down, after the text typed', async ({ page }) => {
    await open(page, p(picture(false)) + p(run('After')));
    await caret(page, 0, '');
    await page.keyboard.press('Enter');
    await page.keyboard.type('n');
    expect(await saved(page)).toEqual({ paragraphs: ['', 'n[picture]', 'After'], failures: 0 });
  });

  test('control: Enter at the end of a paragraph holding a picture and text', async ({ page }) => {
    await open(page, p(picture(false) + run('x')) + p(run('After')));
    await caret(page, 0);
    await page.keyboard.press('Enter');
    await page.keyboard.type('n');
    expect(await saved(page)).toEqual({ paragraphs: ['[picture]x', 'n', 'After'], failures: 0 });
  });

  for (const paginated of [true, false]) {
    test(`text typed into one whose picture is placed on the page goes after the picture${paginated ? ', in page view' : ' (a control)'}`, async ({ page }) => {
      await open(page, p(picture(true)) + p(run('After')), { paginated });
      await caret(page, 0);
      await page.keyboard.type('ab');
      expect(await saved(page)).toEqual({ paragraphs: ['[picture]ab', 'After'], failures: 0 });
    });
  }
});

test('text typed before a paragraph\'s only text, the document\'s own no-break space, goes before it', async ({ page }) => {
  await open(page, p(run(' ')) + p(run('After')));
  await caret(page, 0, '');
  await page.keyboard.type('ab');
  expect(await saved(page)).toEqual({ paragraphs: ['ab ', 'After'], failures: 0 });
});

test.describe('ArrowDown into a paragraph\'s last line that holds a tab after a line break', () => {
  for (const [name, body] of [
    ['a tab', p(run('Line one') + br + tab + run('two'))],
    ['a control: no tab', p(run('Line one') + br + run('two'))],
  ] as const) {
    test(`with ${name}, the caret goes to that line`, async ({ page }) => {
      await open(page, body + p(run('Next')));
      await caret(page, 0, 'Line one', 2);
      await page.keyboard.press('ArrowDown');
      await page.keyboard.type('Z');
      const { paragraphs, failures } = await saved(page);
      expect(failures).toBe(0);
      expect(paragraphs[0]).toContain('Z');
      expect(paragraphs[1]).toBe('Next');
    });
  }
});

test('in page view, Backspace at the start of the first body paragraph, with the header opened in place, does nothing', async ({ page }) => {
  await open(page, p(run('First body')) + p(run('Second')), { paginated: true, header: 'Head text' });
  await page.evaluate(() => {
    const area = document.querySelector<HTMLElement>('#host .page-header')!;
    const r = area.getBoundingClientRect();
    area.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, clientX: r.left + 5, clientY: r.top + r.height / 2 }));
  });
  await page.evaluate(() => new Promise((done) => setTimeout(done, 50)));
  expect(await page.evaluate(() => !!document.querySelector('#host .page-header [data-anchor][contenteditable="true"]'))).toBe(true);
  await caret(page, 0, '');
  await page.keyboard.press('Backspace');
  await page.keyboard.type('Q');
  expect(await saved(page)).toEqual({ paragraphs: ['QFirst body', 'Second'], failures: 0 });
});

test.describe('a text box in a paragraph', () => {
  test('a match inside it is replaced', async ({ page }) => {
    await open(page, p(run('Lead ') + textBox('Boxed words')) + p(run('After')));
    const replaced = await page.evaluate(() => {
      const w = window as any;
      const [match] = w.editor.find('Boxed');
      return w.editor.replaceMatch(match, 'Framed', { focus: false });
    });
    expect(replaced).toBe(true);
    expect(await saved(page)).toEqual({ paragraphs: ['Lead [box:Framed words]', 'After'], failures: 0 });
  });

  test('Replace All replaces the matches in it and in the paragraph that draws it', async ({ page }) => {
    await open(page, p(run('Word ') + textBox('Word Word')) + p(run('After')));
    const count = await page.evaluate(() => (window as any).editor.replaceAll('Word', 'X', { focus: false }));
    expect(count).toBe(3);
    expect(await saved(page)).toEqual({ paragraphs: ['X [box:X X]', 'After'], failures: 0 });
  });

  test('text typed after it in its paragraph is saved there', async ({ page }) => {
    await open(page, p(run('Lead ') + textBox('Boxed') + run(' tail')) + p(run('After')));
    await caret(page, 0);
    await page.keyboard.type('Z');
    expect(await saved(page)).toEqual({ paragraphs: ['Lead [box:Boxed] tailZ', 'After'], failures: 0 });
  });
});
