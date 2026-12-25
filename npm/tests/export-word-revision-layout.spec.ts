import { expect, test } from '@playwright/test';
import { renderDocxArtifacts } from '../../npm-export/dist/index.js';
import { balloonDocx, plain } from './docx-markup-balloons-fixture.js';

const by = (id: number, author: string) => `w:id="${id}" w:author="${author}" w:date="2026-01-02T09:00:00Z"`;
const run = (text: string, properties = '', element = 't') =>
  `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}<w:${element} xml:space="preserve">${text}</w:${element}></w:r>`;

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}),
} });

async function wordMarkup(browser: import('@playwright/test').Browser, body: string): Promise<string> {
  const result = await renderDocxArtifacts(balloonDocx({ body }), {
    browser, outputs: ['html'], reviewProfile: 'markup', markupPresentation: 'word', commentProfile: 'hidden',
  });
  return result.html!;
}

test('a deleted paragraph takes the lines its text takes, and no more', async ({ browser, page }) => {
  // 467.1pt of 12pt Liberation Serif on a 468pt line: no room for even one more space.
  const text = `${'m'.repeat(49)} ii`;
  const heightWith = async (paragraph: string) => {
    await page.setContent(await wordMarkup(browser, `${plain('Before.')}${paragraph}${plain('After.')}`));
    const top = (text: string) => page.getByText(text, { exact: true }).first().evaluate(e => e.getBoundingClientRect().top);
    return await top('After.') - await top('Before.');
  };

  const kept = await heightWith(plain(text));
  const deleted = await heightWith(`<w:p><w:del ${by(1, 'Alice Archer')}>${run(text, '', 'delText')}</w:del></w:p>`);

  expect(deleted).toBeCloseTo(kept, 1);
});

test('revised text prints in its author\'s colour, not its own', async ({ browser, page }) => {
  const blue = '<w:color w:val="0000FF"/>';
  await page.setContent(await wordMarkup(browser, '<w:p>' + run('kept ', blue)
    + `<w:ins ${by(1, 'Alice Archer')}>${run('added ', blue)}</w:ins>`
    + `<w:del ${by(2, 'Bob Birch')}>${run('removed ', blue, 'delText')}</w:del></w:p>`));

  const colour = (text: string) => page.locator('span', { hasText: text }).last().evaluate(e => getComputedStyle(e).color);
  expect(await colour('kept')).toBe('rgb(0, 0, 255)');
  expect(await colour('added')).toBe('rgb(209, 52, 56)');
  expect(await colour('removed')).toBe('rgb(0, 120, 212)');
});
