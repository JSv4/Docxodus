import { test, expect, Page } from '@playwright/test';
import type { CreateDocxOptions, DocumentContent } from '../src/core.js';
import type { WorkerDocxodus } from '../src/worker-proxy.js';

// Creating a document from scratch (issue #2044) through the shipped package: the CDN bundle, which
// re-exports the whole API, and the worker.

/** A 4x2 PNG. */
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGP4n+YCRwzIHACymg1JF6AQXwAAAABJRU5ErkJggg==';

const content: DocumentContent = [
  { type: 'paragraph', text: 'Services Agreement', styleId: 'Title', alignment: 'center' },
  '# Terms\n\nPayment is due in **30 days**.',
  { type: 'heading', level: 2, text: 'Fees', bookmark: 'fees' },
  { type: 'table', headerRows: 1, rows: [['Service', 'Fee'], ['Review', 5000], [{ content: '**Total**', fill: 'DDEBF7' }, null]] },
  { type: 'list', format: 'decimal', items: ['one', { text: 'two', items: ['nested'], itemsFormat: 'lowerLetterParenthesis' }] },
  {
    type: 'paragraph',
    text: ['See ', { type: 'crossReference', bookmark: 'fees' }, { type: 'footnote', text: 'As amended.' },
      ' or ', { text: 'call us', italic: true, color: '#C00000' }, '.'],
  },
  { type: 'section', page: { landscape: true }, header: 'Exhibit A' },
  'Exhibit text.',
];

const options: CreateDocxOptions = {
  title: 'Services Agreement',
  page: { size: 'a4' },
  footer: 'Page {page} of {pages}',
  styles: { Heading1: { color: '000000' } },
};

/** A page with the package initialized, as `window.api`. (test-harness.html boots a runtime of its own, and
 *  a page can hold only one.) */
async function open(page: Page) {
  await page.goto('/worker-test-harness.html');
  await page.evaluate(async () => {
    const api = await import('/embed.bundle.js' as string);
    await api.initialize('/');
    (window as any).api = api;
  });
}

test('createDocx builds a document that renders and reopens', async ({ page }) => {
  await open(page);

  const result = await page.evaluate(async ({ content, options, png }) => {
    const { createDocx, openDocxSession, convertDocxToHtml } = (window as any).api;
    const picture = Uint8Array.from(atob(png), (c) => c.charCodeAt(0));
    const docx: Uint8Array = createDocx([...content, { type: 'image', image: picture, altText: 'Logo' }], options);
    const session = openDocxSession(docx);
    try {
      return {
        signature: String.fromCharCode(docx[0], docx[1]),
        markdown: session.project().markdown.replace(/\{#[^}]*\}\s?/g, ''),
        images: session.listImages().map((image: any) => [image.intrinsicWidthPixels, image.altText]),
        report: session.verifyDeliverable().decision,
        html: await convertDocxToHtml(docx, { renderHeadersAndFooters: true }),
      };
    } finally {
      session.close();
    }
  }, { content, options, png: PNG });

  expect(result.signature).toBe('PK');
  expect(result.report).toBe('passed');
  expect(result.markdown).toContain('# Terms\n\nPayment is due in **30 days**.');
  expect(result.markdown).toContain('| Review | 5000 |');
  expect(result.markdown).toContain('See Fees');
  expect(result.images).toEqual([[4, 'Logo']]);
  await page.setContent(result.html);
  await expect(page.locator('h1', { hasText: 'Terms' })).toBeVisible();
  await expect(page.locator('td span', { hasText: /^Service$/ }).first()).toHaveCSS('font-weight', '700');
});

test('a blank document takes content, and a part that cannot be built is refused whole', async ({ page }) => {
  await open(page);

  const result = await page.evaluate(() => {
    const { createBlankDocx, createDocx, openDocxSession } = (window as any).api;
    const broken = ['ok', { type: 'table', rows: [['a', 'b'], ['c']] }];
    let thrown = '';
    try { createDocx(broken); } catch (error) { thrown = String(error); }

    const session = openDocxSession(createBlankDocx());
    try {
      const appended = session.appendContent('# Heading\n\nA paragraph.');
      const inserted = session.insertContent(appended.created[1].id, 'before', { type: 'paragraph', text: 'Between', bold: true });
      const refused = session.appendContent(broken);
      const saved = session.save();
      const reopened = openDocxSession(saved);
      const markdown = reopened.project().markdown.replace(/\{#[^}]*\}\s?/g, '');
      reopened.close();
      return { thrown, appended, inserted, refused, markdown };
    } finally {
      session.close();
    }
  });

  expect(result.thrown).toContain('content[1].rows[1]: the row fills 1 columns');
  expect(result.appended.created.map((anchor: any) => anchor.kind)).toEqual(['h', 'p']);
  expect(result.inserted.success).toBe(true);
  expect(result.refused).toMatchObject({ success: false, error: { code: 'invalid_content' } });
  expect(result.markdown).toBe('# Document\n\n# Heading\n\n**Between**\n\nA paragraph.\n\n');
});

test('the worker creates the same document off the main thread', async ({ page }) => {
  await page.goto('/worker-test-harness.html');

  const result = await page.evaluate(async ({ content, options, png }) => {
    const worker = await (window as any).createDocxodusWorker() as WorkerDocxodus;
    try {
      const picture = Uint8Array.from(atob(png), (c) => c.charCodeAt(0));
      const docx = await worker.createDocx([...(content as any[]), { type: 'image', image: picture }], options);
      const error = await worker.createDocx({ type: 'heading', text: 'x', level: 12 }).then(() => '', String);
      return { html: await worker.convertDocxToHtml(docx), pictureKept: picture.length, error };
    } finally {
      worker.terminate();
    }
  }, { content, options, png: PNG });

  expect(result.html).toContain('Services Agreement');
  expect(result.html).toContain('<img');
  // (the caller's bytes are copied, not transferred away)
  expect(result.pictureKept).toBeGreaterThan(0);
  expect(result.error).toContain('heading level 12 is outside 1-9');
});
