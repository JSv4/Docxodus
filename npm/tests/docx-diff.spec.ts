import { test, expect, Page } from '@playwright/test';
import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';
import { DocxDiffFormattingSource, type DocxDiffSettings } from '../src/types.js';
import { R_NS, storedZip, W_NS, xml } from './docx-zip.js';
import { readZipEntry } from './zip.js';

// Minimal browser/WASM smoke for the DocxDiff (IR diff engine) bridge — the
// Specialized DocxDiff bridge surface for anchor-addressed revisions and edit
// scripts. Mirrors the primary comparison specs in
// docxodus.spec.ts: load the harness, run each of the three entry points
// against two real fixtures, assert the shape the npm wrappers depend on.

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const TEST_FILES_DIR = path.join(__dirname, '../../TestFiles');

function readTestFile(relativePath: string): Uint8Array {
  return new Uint8Array(fs.readFileSync(path.join(TEST_FILES_DIR, relativePath)));
}

async function waitForDocxodus(page: Page) {
  await page.waitForFunction(() => (window as any).DocxodusReady === true, {
    timeout: 30000,
  });
}

test.describe('DocxDiff (IR diff engine) bridge', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/test-harness.html');
    await waitForDocxodus(page);
  });

  test('Compare returns redlined DOCX bytes', async ({ page }) => {
    const left = readTestFile('WC/WC001-Digits.docx');
    const right = readTestFile('WC/WC001-Digits-Mod.docx');

    const result = await page.evaluate(
      ([l, r]) => {
        const res = (window as any).DocxodusTests.docxDiffCompare(
          new Uint8Array(l),
          new Uint8Array(r)
        );
        return res.docxBytes ? { length: res.docxBytes.length } : res;
      },
      [Array.from(left), Array.from(right)]
    );

    expect(result.error).toBeUndefined();
    // A redlined DOCX is a non-trivial zip package.
    expect(result.length).toBeGreaterThan(1000);
  });

  test('the revised document supplies the untracked formatting when asked', async ({ page }) => {
    const document = (words: string, halfPoints: number) => Array.from(storedZip(Object.entries({
      '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
        <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`,
      '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`,
      'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="${R_NS}/styles" Target="styles.xml"/></Relationships>`,
      'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>${words}</w:t></w:r></w:p></w:body></w:document>`,
      'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="${halfPoints}"/></w:rPr></w:rPrDefault>
        <w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    }).map(([name, value]) => ({ name, data: xml(value) }))));

    const defaults = async (settings: DocxDiffSettings) => {
      const bytes = await page.evaluate(([l, r, json]) => Array.from((window as any).DocxodusTests
        .docxDiffCompare(new Uint8Array(l as number[]), new Uint8Array(r as number[]), json).docxBytes as Uint8Array),
      [document('Rent is due monthly.', 24), document('Rent is due weekly.', 20), JSON.stringify(settings)] as const);
      return readZipEntry(Buffer.from(bytes), 'word/styles.xml').split('</w:docDefaults>')[0];
    };

    expect(await defaults({})).toContain('w:val="24"');
    expect(await defaults({ untrackedFormattingSource: DocxDiffFormattingSource.Revised })).toContain('w:val="20"');
  });

  test('GetRevisions returns anchor-addressed revisions', async ({ page }) => {
    const left = readTestFile('WC/WC001-Digits.docx');
    const right = readTestFile('WC/WC001-Digits-Mod.docx');

    const result = await page.evaluate(
      ([l, r]) => {
        return (window as any).DocxodusTests.docxDiffGetRevisions(
          new Uint8Array(l),
          new Uint8Array(r)
        );
      },
      [Array.from(left), Array.from(right)]
    );

    expect(result.error).toBeUndefined();
    expect(Array.isArray(result.revisions)).toBe(true);
    expect(result.revisions.length).toBeGreaterThan(0);

    // The IR engine's differentiator: every revision carries the wire shape the
    // npm wrapper maps, and at least one anchor side is present per revision.
    for (const rev of result.revisions) {
      expect(typeof rev.revisionType).toBe('string');
      expect(rev.leftAnchor != null || rev.rightAnchor != null).toBe(true);
    }
  });

  test('GetEditScriptJson returns parseable diff-as-data', async ({ page }) => {
    const left = readTestFile('WC/WC001-Digits.docx');
    const right = readTestFile('WC/WC001-Digits-Mod.docx');

    const result = await page.evaluate(
      ([l, r]) => {
        return (window as any).DocxodusTests.docxDiffGetEditScript(
          new Uint8Array(l),
          new Uint8Array(r)
        );
      },
      [Array.from(left), Array.from(right)]
    );

    expect(result.error).toBeUndefined();
    expect(typeof result.editScript).toBe('string');
    // The script is machine-readable JSON.
    const parsed = JSON.parse(result.editScript);
    expect(parsed).toBeTruthy();
  });

  test('CompareProductsJson serves every product from one pass (issue #594)', async ({ page }) => {
    const left = readTestFile('WC/WC001-Digits.docx');
    const right = readTestFile('WC/WC001-Digits-Mod.docx');

    const result = await page.evaluate(
      ([l, r]) => {
        const t = (window as any).DocxodusTests;
        const all = t.docxDiffCompareProducts(new Uint8Array(l), new Uint8Array(r));
        const standalone = t.docxDiffGetRevisions(new Uint8Array(l), new Uint8Array(r));
        const only = t.docxDiffCompareProducts(
          new Uint8Array(l), new Uint8Array(r), '', '["revisions"]');
        return { all, standalone, only };
      },
      [Array.from(left), Array.from(right)]
    );

    expect(result.all.error).toBeUndefined();
    const envelope = result.all.envelope;
    // The redline travels base64; a real DOCX package is non-trivial.
    expect(typeof envelope.redlineB64).toBe('string');
    expect(envelope.redlineB64.length).toBeGreaterThan(1000);
    // The revisions are exactly the standalone op's wire shape.
    expect(envelope.revisions).toEqual(result.standalone.revisions);
    expect(envelope.editScript).toBeTruthy();
    expect(envelope.semanticChanges).toBeTruthy();

    // Selection: unrequested keys are omitted entirely.
    const selected = result.only.envelope;
    expect(selected.revisions).toEqual(result.standalone.revisions);
    expect(selected.redlineB64).toBeUndefined();
    expect(selected.editScript).toBeUndefined();
    expect(selected.semanticChanges).toBeUndefined();
  });

  test('CompareBatchJson reads one baseline for many candidates (issue #617)', async ({ page }) => {
    const baseline = readTestFile('WC/WC001-Digits.docx');
    const modified = readTestFile('WC/WC001-Digits-Mod.docx');
    const deleted = readTestFile('WC/WC002-DeleteAtEnd.docx');

    const result = await page.evaluate(
      ([b, m, d]) => {
        const t = (window as any).DocxodusTests;
        const b64 = (bytes: number[]) => btoa(String.fromCharCode(...bytes));
        const batch = t.docxDiffCompareBatch(
          new Uint8Array(b),
          JSON.stringify([
            { name: 'modified', docB64: b64(m) },
            { name: 'junk', docB64: btoa('not a docx') },
            { name: 'deleted', docB64: b64(d) },
          ]),
          '',
          '["revisions"]'
        );
        return {
          batch,
          modified: t.docxDiffGetRevisions(new Uint8Array(b), new Uint8Array(m)),
          deleted: t.docxDiffGetRevisions(new Uint8Array(b), new Uint8Array(d)),
        };
      },
      [Array.from(baseline), Array.from(modified), Array.from(deleted)]
    );

    expect(result.batch.error).toBeUndefined();
    const results = result.batch.envelope.results;
    expect(results.map((r: any) => r.name)).toEqual(['modified', 'junk', 'deleted']);

    // Each candidate's products are exactly what comparing that pair alone produces...
    expect(results[0].revisions).toEqual(result.modified.revisions);
    expect(results[2].revisions).toEqual(result.deleted.revisions);
    // ...unrequested products stay absent...
    expect(results[0].redlineB64).toBeUndefined();
    // ...and one malformed candidate carries its error without costing the others.
    expect(typeof results[1].error).toBe('string');
    expect(results[1].revisions).toBeUndefined();
  });

  test('settings JSON is honored (detectMoves=false still diffs)', async ({ page }) => {
    const left = readTestFile('WC/WC001-Digits.docx');
    const right = readTestFile('WC/WC001-Digits-Mod.docx');

    const result = await page.evaluate(
      ([l, r]) => {
        return (window as any).DocxodusTests.docxDiffGetRevisions(
          new Uint8Array(l),
          new Uint8Array(r),
          JSON.stringify({ detectMoves: false, caseInsensitive: true })
        );
      },
      [Array.from(left), Array.from(right)]
    );

    expect(result.error).toBeUndefined();
    expect(Array.isArray(result.revisions)).toBe(true);
  });

  test('trackBlockFormatChanges=false suppresses block-format markup', async ({ page }) => {
    // A paragraph-property-only change (jc) produces NO w:pPrChange when the opt-out is off.
    const left = readTestFile('WC/WC001-Digits.docx');
    const right = readTestFile('WC/WC001-Digits-Mod.docx');

    const result = await page.evaluate(
      ([l, r]) => {
        return (window as any).DocxodusTests.docxDiffGetRevisions(
          new Uint8Array(l),
          new Uint8Array(r),
          JSON.stringify({ trackBlockFormatChanges: false })
        );
      },
      [Array.from(left), Array.from(right)]
    );

    expect(result.error).toBeUndefined();
    // No block-format (non-Run) FormatChanged revisions when the flag is off.
    const blockFmt = (result.revisions as any[]).filter(
      (rev) => rev.formatChange && rev.formatChange.scope && rev.formatChange.scope !== 'run'
    );
    expect(blockFmt.length).toBe(0);
  });

  // The round-trip contract — NOT a shape/length check. compare(left,right) then
  // accept ≡ right and reject ≡ left at the per-block text level. This rides the
  // full client wire: Compare (bytes out), AcceptRevisions/RejectRevisions (bytes
  // in→out, the new surface), all marshalled JS↔WASM. A wire/type-mapping break in
  // any of those diff paths corrupts the bytes and breaks the text equality below.
  [
    ['digits', 'WC/WC001-Digits.docx', 'WC/WC001-Digits-Mod.docx'],
    ...['customxml', 'hyperlink-control'].map(kind => [kind,
      `InlineCustomXmlDiff/compare-inline-${kind}-left.docx`,
      `InlineCustomXmlDiff/compare-inline-${kind}-right.docx`]),
  ].forEach(([name, leftFile, rightFile]) => test(`accept/reject round-trip: ${name}`, async ({ page }) => {
    const left = readTestFile(leftFile);
    const right = readTestFile(rightFile);

    const result = await page.evaluate(
      ([l, r]) => {
        const T = (window as any).DocxodusTests;
        const text = (bytes: Uint8Array): string | { __err: unknown } => {
          const h = T.convertToHtml(bytes);
          if (h.error) return { __err: h.error };
          return (new DOMParser().parseFromString(h.html, 'text/html').body.textContent ?? '')
            .replace(/\s+/g, ' ')
            .trim();
        };
        const cmp = T.docxDiffCompare(new Uint8Array(l), new Uint8Array(r));
        if (cmp.error) return { stage: 'compare', err: cmp.error };
        const acc = T.docxDiffAcceptRevisions(cmp.docxBytes);
        if (acc.error) return { stage: 'accept', err: acc.error };
        const rej = T.docxDiffRejectRevisions(cmp.docxBytes);
        if (rej.error) return { stage: 'reject', err: rej.error };
        return {
          leftText: text(new Uint8Array(l)),
          rightText: text(new Uint8Array(r)),
          acceptText: text(acc.docxBytes),
          rejectText: text(rej.docxBytes),
        };
      },
      [Array.from(left), Array.from(right)]
    );

    expect((result as any).err, `failed at stage: ${(result as any).stage}`).toBeUndefined();
    const r = result as {
      leftText: string;
      rightText: string;
      acceptText: string;
      rejectText: string;
    };
    expect(r.acceptText).toBe(r.rightText); // accept materializes the revised side
    expect(r.rejectText).toBe(r.leftText); // reject restores the original side
    // and the two sides genuinely differ — so the round-trip can't pass by echoing one input.
    expect(r.rightText).not.toBe(r.leftText);
  }));
});

// Composite N-way consolidate: merge two reviewers' edits against a shared base.
// Uses the same WC fixtures — base is the original, both reviewers edit the same
// modified span (under distinct authors) so the second reviewer overlaps the
// first, exercising the conflict path.
test.describe('DocxDiff consolidate (composite N-way) bridge', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/test-harness.html');
    await waitForDocxodus(page);
  });

  for (const [operation, prefix, finalText] of [
    ['compare', 'TableBoundaryBookmarks/boundary-bookmark-compare-tbl', 'Hazel lower'],
    ['consolidate', 'TableBoundaryBookmarks/boundary-bookmark-consolidate-tr', 'Hazel lower revised'],
    ['consolidate', 'TableBoundaryBookmarks/boundary-bookmark-consolidate-paragraph-control', 'Hazel lower revised'],
    ['compare', 'BookmarkBoundaries/bookmark-boundary-replacement', 'Alder study'],
    ['compare', 'BookmarkBoundaries/bookmark-boundary-insertion-control', 'Alder ridge survey'],
    ['consolidate', 'NoteViews/consolidated-note-prefix', 'Dune citation revised'],
    ['consolidate', 'NoteViews/consolidated-note-suffix-control', 'Dune citation revised'],
    ['consolidate', 'BookmarkReviewers/reviewer-bookmark-paragraph-edited', 'Cedar meadow'],
    ['consolidate', 'BookmarkReviewers/reviewer-bookmark-paragraph-outside-control', 'Willow tail revised'],
    ['consolidate', 'BookmarkReviewers/reviewer-bookmark-sdt-edited', 'Cedar meadow'],
    ['consolidate', 'BookmarkReviewers/reviewer-bookmark-sdt-outside-control', 'Willow tail revised'],
    ['consolidate', 'BookmarkReviewers/reviewer-bookmark-cell-edited', 'Cedar meadow'],
    ['consolidate', 'BookmarkReviewers/reviewer-bookmark-cell-outside-control', 'Willow tail revised'],
    ['consolidate', 'BookmarkReviewers/reviewer-bookmark-move-and-remove', 'Dune clause'],
    ['consolidate', 'BookmarkReviewers/reviewer-bookmark-single-remove-control', 'Dune clause'],
    ['consolidate', 'BookmarkNameConflicts/bookmark-name-block-position', 'Reed tail revised'],
    ['consolidate', 'BookmarkNameConflicts/bookmark-name-mixed-position', 'Reed tail revised'],
    ['consolidate', 'BookmarkNameConflicts/bookmark-name-inline-extent', 'Reed tail revised'],
    ['consolidate', 'BookmarkNameConflicts/bookmark-name-consensus-control', 'Reed tail revised'],
  ]) {
    test(`${operation} resolves ${path.basename(prefix)} structure through accept/reject`, async ({ page }) => {
      const inputs = [0, 1, ...(operation === 'consolidate' ? [2] : [])].map(i => readTestFile(`${prefix}-${i}.docx`));
      const expected = operation === 'compare' ? inputs[1] : readTestFile(`${prefix}-final.docx`);
      const result = await page.evaluate(({ operation, inputs }) => {
        const T = (window as any).DocxodusTests;
        const bytes = inputs.map(input => new Uint8Array(input));
        const result = operation === 'compare'
          ? T.docxDiffCompare(bytes[0], bytes[1])
          : T.docxDiffConsolidate(bytes[0], bytes.slice(1).map((document, i) => ({ author: `Reviewer${i + 1}`, document })));
        if (result.error) throw new Error(JSON.stringify(result.error));
        return [T.docxDiffAcceptRevisions(result.docxBytes), T.docxDiffRejectRevisions(result.docxBytes)].map(resolved => {
          if (resolved.error) throw new Error(JSON.stringify(resolved.error));
          const html = T.convertToHtml(resolved.docxBytes);
          if (html.error) throw new Error(JSON.stringify(html.error));
          return { bytes: Array.from(resolved.docxBytes) as number[], text: new DOMParser().parseFromString(html.html, 'text/html').body.textContent };
        });
      }, { operation, inputs: inputs.map(bytes => Array.from(bytes)) });
      const xml = [...result.map(r => Buffer.from(r.bytes)), Buffer.from(expected), Buffer.from(inputs[0])]
        .map(bytes => {
          const body = readZipEntry(bytes, 'word/document.xml');
          return { body, notes: body.includes('footnoteReference') ? readZipEntry(bytes, 'word/footnotes.xml') : '<notes/>' };
        });
      const views = await page.evaluate(xml => xml.map(({ body, notes }) => {
        const document = new DOMParser().parseFromString(body, 'application/xml');
        const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const names = new Map(Array.from(document.getElementsByTagNameNS(ns, 'bookmarkStart'))
          .map(e => [e.getAttributeNS(ns, 'id'), e.getAttributeNS(ns, 'name')]));
        const definitions = Array.from(new DOMParser().parseFromString(notes, 'application/xml').getElementsByTagNameNS(ns, 'footnote'))
          .filter(e => !e.hasAttributeNS(ns, 'type'));
        const noteIds = new Map(definitions.map(e => [e.getAttributeNS(ns, 'id'), e]));
        if (noteIds.size !== definitions.length) throw new Error('Duplicate footnote ID');
        function walk(e: Element): unknown[] {
          if (e.localName === 't') return [e.textContent];
          if (e.localName === 'footnoteReference') {
            const note = noteIds.get(e.getAttributeNS(ns, 'id'));
            if (!note) throw new Error('Unresolved footnote');
            return [['footnote', walk(note)]];
          }
          if (e.localName === 'bookmarkStart' || e.localName === 'bookmarkEnd')
            return [[e.localName, names.get(e.getAttributeNS(ns, 'id'))]];
          // Run boundaries can change during revision resolution; only markers and block boundaries
          // separate text in this structural projection.
          const children: unknown[] = [];
          for (const child of Array.from(e.children).flatMap(walk)) {
            const previous = children[children.length - 1];
            if (typeof child === 'string' && typeof previous === 'string')
              children[children.length - 1] = previous + child;
            else children.push(child);
          }
          return ['tbl', 'tr', 'tc', 'p'].includes(e.localName) ? [[e.localName, children]] : children;
        }
        return { body: walk(document.documentElement), notes: definitions.map(walk)
          .sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b))) };
      }), xml);
      expect(views[0]).toEqual(views[2]);
      expect(views[1]).toEqual(views[3]);
      expect(views[2]).not.toEqual(views[3]);
      expect(result[0].text).toContain(finalText);
      expect(result[1].text).not.toContain('revised');
    });
  }

  for (const kind of ['result-edit', 'prefix-delete', 'bookmark-added', 'plain-control']) {
    test(`consolidated field ${kind} preserves both resolved views`, async ({ page }) => {
      const fixture = (role: string) => readTestFile(`ConsolidatedFields/consolidated-field-${kind}-${role}.docx`);
      const inputs = ['0', '1', '2'].map(role => Array.from(fixture(role)));
      const resolved = await page.evaluate(inputs => {
        const T = (window as any).DocxodusTests;
        const documents = inputs.map(bytes => new Uint8Array(bytes));
        const redline = T.docxDiffConsolidate(documents[0], documents.slice(1).map((document, i) =>
          ({ document, author: `Reviewer${i + 1}` })));
        if (redline.error) throw new Error(JSON.stringify(redline.error));
        return [T.docxDiffAcceptRevisions(redline.docxBytes), T.docxDiffRejectRevisions(redline.docxBytes)].map(view => {
          if (view.error) throw new Error(JSON.stringify(view.error));
          return Array.from(view.docxBytes) as number[];
        });
      }, inputs);
      const xml = [...resolved.map(bytes => Buffer.from(bytes)), fixture('final'), fixture('original')]
        .map(bytes => readZipEntry(Buffer.from(bytes), 'word/document.xml'));
      const shapes = await page.evaluate(xml => xml.map(text => {
        const doc = new DOMParser().parseFromString(text, 'application/xml');
        const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const names = new Map(Array.from(doc.getElementsByTagNameNS(ns, 'bookmarkStart')).map(e =>
          [e.getAttributeNS(ns, 'id'), e.getAttributeNS(ns, 'name')]));
        return Array.from(doc.getElementsByTagName('*')).map(e => {
          switch (e.localName) {
            case 'p': return '¶';
            case 't': return e.textContent;
            case 'fldChar': return `{${e.getAttributeNS(ns, 'fldCharType')}}`;
            case 'instrText': return `<${e.textContent}>`;
            case 'bookmarkStart': case 'bookmarkEnd':
              return `[${e.localName}:${names.get(e.getAttributeNS(ns, 'id'))}]`;
            default: return '';
          }
        }).join('');
      }), xml);
      expect(shapes[0]).toBe(shapes[2]);
      expect(shapes[1]).toBe(shapes[3]);
      expect(shapes[2]).not.toBe(shapes[3]);
    });
  }


  test('GetConflicts reports overlapping reviewer edits', async ({ page }) => {
    // Two reviewers edit the SAME word differently ("quick" -> "SLOW" vs "FAST"),
    // which is a genuine cross-reviewer token-overlap conflict. (Two reviewers making
    // the IDENTICAL edit would be a consensus, not a conflict, and yield zero.)
    const base = readTestFile('RC/RC100-Conflict-Base.docx');
    const alice = readTestFile('RC/RC100-Conflict-Alice.docx');
    const bob = readTestFile('RC/RC100-Conflict-Bob.docx');

    const result = await page.evaluate(
      ([b, a, f]) => {
        return (window as any).DocxodusTests.docxDiffGetConflicts(
          new Uint8Array(b),
          [
            { author: 'Alice', document: new Uint8Array(a) },
            { author: 'Bob', document: new Uint8Array(f) },
          ]
        );
      },
      [Array.from(base), Array.from(alice), Array.from(bob)]
    );

    expect(result.error).toBeUndefined();
    expect(Array.isArray(result.conflicts)).toBe(true);
    // The overlapping edit on the same word produces at least one conflict, each
    // with its competing per-author variants.
    expect(result.conflicts.length).toBeGreaterThan(0);
    for (const c of result.conflicts) {
      expect(typeof c.baseAnchor).toBe('string');
      expect(Array.isArray(c.competitors)).toBe(true);
      expect(c.competitors.length).toBeGreaterThan(0);
    }
  });

  test('GetConsolidatedRevisions returns multi-author revisions', async ({ page }) => {
    const base = readTestFile('WC/WC001-Digits.docx');
    const rev = readTestFile('WC/WC001-Digits-Mod.docx');

    const result = await page.evaluate(
      ([b, r]) => {
        return (window as any).DocxodusTests.docxDiffGetConsolidatedRevisions(
          new Uint8Array(b),
          [
            { author: 'Alice', document: new Uint8Array(r) },
            { author: 'Bob', document: new Uint8Array(r) },
          ]
        );
      },
      [Array.from(base), Array.from(rev)]
    );

    expect(result.error).toBeUndefined();
    expect(Array.isArray(result.revisions)).toBe(true);
    expect(result.revisions.length).toBeGreaterThan(0);
    for (const rv of result.revisions) {
      expect(typeof rv.revisionType).toBe('string');
      expect(typeof rv.author).toBe('string');
    }
  });
});
