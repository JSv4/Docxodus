import { test, expect, Page } from '@playwright/test';

async function waitForDocxodus(page: Page) {
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
}

// Structural ops reconcile the DOM incrementally (unit-sequence diff + batch block
// render) instead of remounting the whole document. These tests pin:
//   1. node identity — untouched blocks keep their DOM nodes across structural ops;
//   2. remount equivalence — the reconciled DOM matches what a full remount builds;
//   3. footnote chrome — markers/li values renumber correctly after note inserts;
//   4. container substitution — a row insert repaints the table (its unid is stable
//      but its content signature moved) without touching the rest of the document.
test.describe('DocxEditor — incremental structural reconcile', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/test-harness.html');
    await waitForDocxodus(page);
  });

  /** Fresh editor over a blank doc; types `names` as successive paragraphs. */
  async function buildParagraphs(page: Page, names: string[]) {
    await page.evaluate(() => {
      const D = (window as any).Docxodus;
      const container = document.createElement('div');
      container.id = 'reconcile-host';
      document.body.appendChild(container);
      const editor = D.DocxEditor.open(container, D.DocxSessionBridge.CreateBlankDocx(), D, {});
      (window as any).__rec = { editor, container };
      const first = container.querySelector('p[data-anchor][contenteditable="true"]') as HTMLElement;
      first.focus();
    });
    for (let i = 0; i < names.length; i++) {
      if (i > 0) await page.keyboard.press('Enter');
      await page.keyboard.type(names[i]);
    }
    await page.evaluate(() => (document.activeElement as HTMLElement)?.blur());
    // Full paint so every unit carries its content-signature stamp. Typing swaps
    // blocks with fresh (unstamped) nodes; unstamped units legitimately re-render on
    // the next reconcile, which would confuse the node-identity assertions below.
    await page.evaluate(() => (window as any).__rec.editor['remount']());
  }

  const focusBlock = (page: Page, index: number, atEnd = true) =>
    page.evaluate(({ index, atEnd }) => {
      const { editor } = (window as any).__rec;
      const blocks = editor['editableList']() as HTMLElement[];
      const el = blocks[index];
      el.focus();
      const sel = window.getSelection()!;
      const r = document.createRange();
      r.selectNodeContents(el);
      r.collapse(!atEnd);
      sel.removeAllRanges();
      sel.addRange(r);
    }, { index, atEnd });

  /** Serialize the body edit root minus editor-added attributes (whose insertion
   *  order differs between mount-time stamping and reconcile-time construction). */
  const normalizedBody = (page: Page) =>
    page.evaluate(() => {
      const { editor } = (window as any).__rec;
      const clone = (editor['editRoot'] as HTMLElement).cloneNode(true) as HTMLElement;
      clone.querySelectorAll('style').forEach((s) => s.remove());
      for (const el of Array.from(clone.querySelectorAll('*'))) {
        el.removeAttribute('data-committed-text');
        el.removeAttribute('contenteditable');
        el.removeAttribute('data-render-sig');
        el.removeAttribute('data-note-anchor');
      }
      return clone.innerHTML;
    });

  test('insertTable reconciles: untouched blocks keep their DOM nodes', async ({ page }) => {
    await buildParagraphs(page, ['AAA', 'BBB', 'CCC', 'DDD']);
    await page.evaluate(() => {
      const { editor } = (window as any).__rec;
      const blocks = editor['editableList']() as HTMLElement[];
      (blocks[3] as any).__sentinel = 'survivor';
    });
    await focusBlock(page, 1);
    await page.evaluate(() => (window as any).__rec.editor.insertTable(2, 2));

    const r = await page.evaluate(() => {
      const { editor, container } = (window as any).__rec;
      const blocks = editor['editableList']() as HTMLElement[];
      return {
        survived: blocks.some((b: any) => b.__sentinel === 'survivor'),
        hasTable: !!container.querySelector('table[data-anchor]'),
        tableSigStamped: !!container.querySelector('table[data-render-sig]'),
        cellEditable: !!container.querySelector('table td p[contenteditable="true"]'),
      };
    });
    expect(r.survived).toBe(true); // a remount would have rebuilt every node
    expect(r.hasTable).toBe(true);
    expect(r.tableSigStamped).toBe(true);
    expect(r.cellEditable).toBe(true);
  });

  test('undo reconciles to a DOM equivalent to a full remount', async ({ page }) => {
    await buildParagraphs(page, ['AAA', 'BBB', 'CCC']);
    await focusBlock(page, 1);
    await page.evaluate(() => (window as any).__rec.editor.insertTable(2, 2));
    await page.evaluate(() => (window as any).__rec.editor.undo());
    const afterReconcile = await normalizedBody(page);
    expect(afterReconcile).not.toContain('<table'); // undo actually removed it
    await page.evaluate(() => (window as any).__rec.editor['remount']());
    const afterRemount = await normalizedBody(page);
    expect(afterReconcile).toBe(afterRemount);
  });

  // Typing in a table cell commits the cell's paragraph alone: the table's content signature still
  // describes the cell before it. Undo gives the session that content back, so the diff matched the stale signature and
  // the typing stayed on the page.
  test('undo of typing in a stamped table cell repaints the cell', async ({ page }) => {
    await buildParagraphs(page, ['AAA', 'BBB']);
    await focusBlock(page, 0);
    await page.evaluate(() => (window as any).__rec.editor.insertTable(2, 2));
    await page.evaluate(() => (window as any).__rec.editor['remount']()); // every unit stamped
    expect(await page.evaluate(() => !!(window as any).__rec.container.querySelector('table[data-render-sig]'))).toBe(true);
    await page.evaluate(() => {
      const cell = (window as any).__rec.container.querySelector('table td p[contenteditable="true"]') as HTMLElement;
      cell.focus();
      cell.textContent = 'Typed in a cell';
      cell.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
      cell.blur();
    });
    const cellText = () => page.evaluate(() =>
      ((window as any).__rec.container.querySelector('table td p[contenteditable="true"]') as HTMLElement).textContent);
    expect(await cellText()).toBe('Typed in a cell');
    await page.evaluate(() => (window as any).__rec.editor.undo());
    expect((await cellText())?.trim()).toBe(''); // (an empty cell shows its placeholder space)
  });

  /** A stamped 2x2 table; `first` typed in its first cell, then a click on the second cell (committing the first). */
  async function typeInFirstCellThenClickSecond(page: Page, first: string) {
    await buildParagraphs(page, ['AAA', 'BBB']);
    await focusBlock(page, 0);
    await page.evaluate(() => (window as any).__rec.editor.insertTable(2, 2));
    await page.evaluate(() => (window as any).__rec.editor['remount']());
    const cell = (i: number) => page.locator('#reconcile-host table td p[contenteditable="true"]').nth(i);
    await cell(0).click();
    await page.keyboard.type(first);
    await cell(1).click();
  }
  const firstTwoCells = (page: Page) =>
    page.evaluate(() =>
      Array.from((window as any).__rec.container.querySelectorAll('table td p[contenteditable="true"]') as NodeListOf<HTMLElement>)
        .slice(0, 2)
        .map((p) => (p.textContent ?? '').trim()));

  // Committing the first cell clears the table's signature, so the next undo re-renders the whole table from the session:
  // typing still pending in the second cell has to reach the session first, or the repaint drops it from the page.
  test('Ctrl+Z in a table cell undoes its pending typing first, then the other cell, and Ctrl+Y redoes both', async ({ page }) => {
    await typeInFirstCellThenClickSecond(page, 'one');
    await page.keyboard.type('two');
    await page.keyboard.press('Control+z');
    expect(await firstTwoCells(page)).toEqual(['one', '']);
    await page.keyboard.press('Control+z'); // the caret is still in a cell of the re-rendered table
    expect(await firstTwoCells(page)).toEqual(['', '']);
    await page.keyboard.press('Control+y');
    await page.keyboard.press('Control+y');
    expect(await firstTwoCells(page)).toEqual(['one', 'two']);
  });

  // Undo commits the pending typing and then reverses it: the paragraph's stamped signature described it before the typing,
  // so it must not survive that commit, or the repaint would match it and leave the typing on screen.
  test('Ctrl+Z with pending typing in a stamped paragraph takes the typing off the page', async ({ page }) => {
    await buildParagraphs(page, ['AAA', 'BBB']);
    await focusBlock(page, 1);
    await page.keyboard.type(' more');
    await page.keyboard.press('Control+z');
    expect(await page.evaluate(() =>
      ((window as any).__rec.editor['editableList']() as HTMLElement[]).map((p) => (p.textContent ?? '').trim())))
      .toEqual(['AAA', 'BBB']);
  });

  // The undo takes away the paragraph the Enter made, with the caret in it: the caret and the ribbon go back to the end of
  // the paragraph it split (and the header/footer bands keep following that paragraph's section).
  test('Ctrl+Z after Enter puts the caret and the ribbon back at the end of the paragraph it split', async ({ page }) => {
    await buildParagraphs(page, ['AAA', 'BBB']);
    await focusBlock(page, 0);
    await page.keyboard.press('Enter');
    await page.keyboard.press('Control+z');
    expect(await page.evaluate(() => {
      const { editor } = (window as any).__rec;
      return editor['activeBlock'] === editor['editableList']()[0];
    })).toBe(true);
    await page.keyboard.type('x');
    expect(await page.evaluate(() =>
      ((window as any).__rec.editor['editableList']() as HTMLElement[]).map((p) => (p.textContent ?? '').trim())))
      .toEqual(['AAAx', 'BBB']);
  });

  /** A page-view editor over a blank document with `names` typed as successive paragraphs. */
  async function buildPageView(page: Page, names: string[]) {
    await page.evaluate(() => {
      const D = (window as any).Docxodus;
      const container = document.createElement('div');
      container.id = 'reconcile-host';
      document.body.appendChild(container);
      const editor = D.DocxEditor.open(container, D.DocxSessionBridge.CreateBlankDocx(), D, { paginated: true });
      (window as any).__rec = { editor, container };
    });
    await page.locator('#reconcile-host p[data-anchor][contenteditable="true"]').first().click();
    for (let i = 0; i < names.length; i++) {
      if (i > 0) await page.keyboard.press('Enter');
      await page.keyboard.type(names[i]);
    }
  }
  const blockTexts = (page: Page) =>
    page.evaluate(() => ((window as any).__rec.editor['editableList']() as HTMLElement[]).map((p) => (p.textContent ?? '').trim()));
  const caretBlock = (page: Page) =>
    page.evaluate(() => ((window as any).__rec.editor['editableList']() as HTMLElement[]).indexOf(document.activeElement as HTMLElement));

  // Page view repaints an undo with a full remount, which rebuilds every block: the caret goes back to the paragraph it was
  // in, or, when the undo took that paragraph away, to the end of the paragraph before it, as Word does.
  test('page view: Ctrl+Z keeps the caret in its paragraph, and an undone Enter puts it back where the Enter was', async ({ page }) => {
    await buildPageView(page, ['one', 'two']);
    await page.keyboard.press('Control+z');
    expect(await blockTexts(page)).toEqual(['one', '']);
    expect(await caretBlock(page)).toBe(1);
    await page.keyboard.press('Control+z');
    expect(await blockTexts(page)).toEqual(['one']);
    await page.keyboard.type('x');
    expect(await blockTexts(page)).toEqual(['onex']);
  });

  test('page view: an undo that takes away a paragraph above the caret leaves the caret in its own paragraph', async ({ page }) => {
    await buildPageView(page, ['AAA', 'BBB', 'CCC']);
    await focusBlock(page, 0);
    await page.keyboard.press('Enter');
    await page.locator('#reconcile-host p[data-anchor][contenteditable="true"]').nth(2).click(); // BBB
    await page.keyboard.press('End');
    await page.keyboard.press('Control+z');
    expect(await blockTexts(page)).toEqual(['AAA', 'BBB', 'CCC']);
    expect(await caretBlock(page)).toBe(1);
    await page.keyboard.type('x');
    expect(await blockTexts(page)).toEqual(['AAA', 'BBBx', 'CCC']);
  });

  /** A stamped 2x2 table whose first cell holds "Hello world", with the caret placed in that cell at `start`..`end`. */
  async function stampedCellSelection(page: Page, options: object, start: number, end: number) {
    await buildParagraphs(page, ['AAA']);
    await focusBlock(page, 0);
    await page.evaluate((o) => (window as any).__rec.editor.insertTable(2, 2, { ...o, cellContents: ['Hello world', 'B', 'C', 'D'] }), options);
    await page.evaluate(() => (window as any).__rec.editor['remount']());
    await page.evaluate(({ start, end }) => {
      const p = (window as any).__rec.container.querySelector('table td p[contenteditable="true"]') as HTMLElement;
      p.focus();
      const text = document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode()!;
      const r = document.createRange();
      r.setStart(text, start);
      r.setEnd(text, end);
      getSelection()!.removeAllRanges();
      getSelection()!.addRange(r);
    }, { start, end });
  }
  /** The body as painted, then as a full remount from the session paints it (less the attributes only one of the two
   *  render paths writes). */
  const paintedThenSession = async (page: Page) => {
    const body = async () =>
      (await normalizedBody(page)).replace(/ (data-source-anchor-id="[^"]*"|xmlns="http:\/\/www\.w3\.org\/1999\/xhtml")/g, '');
    const painted = await body();
    await page.evaluate(() => (window as any).__rec.editor['remount']());
    return [painted, await body()];
  };

  // Enter or a format in a cell re-renders that cell's paragraph alone, so the table's signature still describes the cell
  // before it: the undo's repaint must not take the table for unchanged.
  test('Ctrl+Z after Enter in a table cell joins the cell on screen', async ({ page }) => {
    await stampedCellSelection(page, { borderless: true }, 5, 5);
    await page.keyboard.press('Enter');
    await page.keyboard.press('Control+z');
    const [painted, session] = await paintedThenSession(page);
    expect(painted).toBe(session);
  });

  test('Ctrl+Z after Ctrl+B in a table cell takes the bold off the screen', async ({ page }) => {
    await stampedCellSelection(page, {}, 0, 5);
    await page.keyboard.press('Control+b');
    await page.keyboard.press('Control+z');
    const [painted, session] = await paintedThenSession(page);
    expect(painted).toBe(session);
  });

  // The undo re-renders the table around the active cell; the ribbon keeps its focus, and its next command acts on the
  // cell on screen.
  test('a ribbon command after an undo that re-rendered the active cell\'s table formats the cell on screen', async ({ page }) => {
    await typeInFirstCellThenClickSecond(page, 'one');
    const focusAfterUndo = await page.evaluate(() => {
      const button = document.createElement('button');
      button.id = 'ribbon-stand-in';
      document.body.appendChild(button);
      button.focus();
      (window as any).__rec.editor.undo();
      return document.activeElement?.id;
    });
    expect(focusAfterUndo).toBe('ribbon-stand-in');
    expect(await firstTwoCells(page)).toEqual(['', '']);
    await page.evaluate(() => (window as any).__rec.editor.setAlignment('center'));
    expect(await page.evaluate(() => {
      const cells = (window as any).__rec.container.querySelectorAll('table td p[contenteditable="true"]');
      return getComputedStyle(cells[1]).textAlign;
    })).toBe('center');
  });

  test('redo restores the table incrementally', async ({ page }) => {
    await buildParagraphs(page, ['AAA', 'BBB']);
    await focusBlock(page, 0);
    await page.evaluate(() => (window as any).__rec.editor.insertTable(2, 3));
    await page.evaluate(() => (window as any).__rec.editor.undo());
    await page.evaluate(() => {
      const { editor } = (window as any).__rec;
      const blocks = editor['editableList']() as HTMLElement[];
      (blocks[0] as any).__sentinel = 'redo-survivor';
      editor.redo();
    });
    const r = await page.evaluate(() => {
      const { editor, container } = (window as any).__rec;
      const blocks = editor['editableList']() as HTMLElement[];
      return {
        survived: blocks.some((b: any) => b.__sentinel === 'redo-survivor'),
        cols: container.querySelectorAll('table tr:first-child td').length,
      };
    });
    expect(r.survived).toBe(true);
    expect(r.cols).toBe(3);
  });

  test('insertTableRow substitutes the table in place (sig change), sparing the rest', async ({ page }) => {
    await buildParagraphs(page, ['AAA', 'BBB']);
    await focusBlock(page, 0);
    await page.evaluate(() => (window as any).__rec.editor.insertTable(2, 2));
    const r = await page.evaluate(() => {
      const { editor, container } = (window as any).__rec;
      const blocks = editor['editableList']() as HTMLElement[];
      const outside = blocks.find((b: HTMLElement) => !b.closest('table'))!;
      (outside as any).__sentinel = 'row-survivor';
      const cellP = container.querySelector('table td p[contenteditable="true"]') as HTMLElement;
      cellP.focus();
      editor.insertTableRow('below');
      return {
        rows: container.querySelectorAll('table tr').length,
        survived: (editor['editableList']() as any[]).some((b) => b.__sentinel === 'row-survivor'),
        newCellsEditable:
          container.querySelectorAll('table td p[contenteditable="true"]').length >= 6,
      };
    });
    expect(r.rows).toBe(3);
    expect(r.survived).toBe(true);
    expect(r.newCellsEditable).toBe(true);
  });

  test('footnote inserts renumber marker chrome across the document', async ({ page }) => {
    await buildParagraphs(page, ['First paragraph.', 'Second paragraph.', 'Third paragraph.']);
    // Cite late → then earlier → then earliest, so ids shift and every insert
    // renumbers the chrome of the notes cited after it.
    await focusBlock(page, 2);
    await page.evaluate(() => (window as any).__rec.editor.insertFootnote('Note C.'));
    await focusBlock(page, 1);
    await page.evaluate(() => (window as any).__rec.editor.insertFootnote('Note B.'));
    await focusBlock(page, 0);
    await page.evaluate(() => (window as any).__rec.editor.insertFootnote('Note A.'));

    const r = await page.evaluate(() => {
      const { editor, container } = (window as any).__rec;
      const D = (window as any).Docxodus;
      const markers = Array.from(
        container.querySelectorAll('a.footnote-ref'),
      ).filter((a: any) => !a.closest('section.footnotes')) as HTMLElement[];
      const lis = Array.from(
        container.querySelectorAll('section.footnotes > ol > li'),
      ) as HTMLElement[];
      const notes = JSON.parse(D.DocxSessionBridge.ListNotes(editor['handle'], false));
      return {
        supTexts: markers.map((m) => m.querySelector('sup')?.textContent),
        hrefs: markers.map((m) => m.getAttribute('href')),
        liIds: lis.map((li) => li.id),
        liValues: lis.map((li) => li.getAttribute('value')),
        liTexts: lis.map((li) => (li.textContent ?? '').trim()),
        engineIds: notes.map((n: any) => n.id),
        backrefs: lis.map((li) => li.querySelector('a[class$="backref"]')?.getAttribute('href')),
      };
    });
    // Document-order markers display 1, 2, 3 …
    expect(r.supTexts).toEqual(['1', '2', '3']);
    expect(r.liValues).toEqual(['1', '2', '3']);
    // … and the notes section lists the notes in citation order.
    expect(r.liTexts[0]).toContain('Note A.');
    expect(r.liTexts[1]).toContain('Note B.');
    expect(r.liTexts[2]).toContain('Note C.');
    // Marker k targets note k (engine ids, ascending per the reference-order law).
    expect(r.hrefs).toEqual(r.engineIds.map((id: string) => `#fn-${id}`));
    expect(r.liIds).toEqual(r.engineIds.map((id: string) => `fn-${id}`));
    expect(r.backrefs).toEqual(r.engineIds.map((id: string) => `#fn-ref-${id}`));
  });

  test('the first footnote creates its section without remounting untouched blocks', async ({ page }) => {
    await buildParagraphs(page, ['Cite here.', 'Untouched survivor.']);
    await page.evaluate(() => {
      const { editor } = (window as any).__rec;
      const blocks = editor['editableList']() as HTMLElement[];
      (blocks[1] as any).__sentinel = 'first-note-survivor';
    });
    await focusBlock(page, 0);
    await page.evaluate(() => (window as any).__rec.editor.insertFootnote('First note.'));

    const r = await page.evaluate(() => {
      const { editor, container } = (window as any).__rec;
      const blocks = editor['editableList']() as HTMLElement[];
      const section = container.querySelector('section.footnotes');
      const li = section?.querySelector('ol > li') as HTMLElement | null;
      return {
        survived: blocks.some((b: any) => b.__sentinel === 'first-note-survivor'),
        fallback: editor.lastReconcileFallback as string | null,
        sections: container.querySelectorAll('section.footnotes').length,
        noteCount: section?.querySelectorAll(':scope > ol > li').length ?? 0,
        noteStamped: li?.hasAttribute('data-note-anchor') ?? false,
        noteEditable: !!li?.querySelector('[data-anchor][contenteditable="true"]'),
        noteText: li?.textContent ?? '',
      };
    });
    expect(r.survived).toBe(true);
    expect(r.fallback).toBeNull();
    expect(r.sections).toBe(1);
    expect(r.noteCount).toBe(1);
    expect(r.noteStamped).toBe(true);
    expect(r.noteEditable).toBe(true);
    expect(r.noteText).toContain('First note.');
  });

  test('reconciled edits survive save/reopen losslessly', async ({ page }) => {
    await buildParagraphs(page, ['AAA', 'BBB', 'CCC']);
    await focusBlock(page, 1);
    await page.evaluate(() => (window as any).__rec.editor.insertTable(2, 2));
    await focusBlock(page, 0);
    await page.evaluate(() => (window as any).__rec.editor.insertFootnote('Round-trip note.'));

    const r = await page.evaluate(() => {
      const D = (window as any).Docxodus;
      const { editor } = (window as any).__rec;
      const bytes = editor.save();
      const host = document.createElement('div');
      document.body.appendChild(host);
      const reopened = D.DocxEditor.open(host, bytes, D, {});
      const out = {
        tables: host.querySelectorAll('table[data-anchor]').length,
        noteLis: host.querySelectorAll('section.footnotes > ol > li').length,
        text: (host.textContent ?? '').replace(/\s+/g, ' '),
      };
      reopened.close();
      return out;
    });
    expect(r.tables).toBe(1);
    expect(r.noteLis).toBe(1);
    expect(r.text).toContain('AAA');
    expect(r.text).toContain('Round-trip note.');
  });
});
