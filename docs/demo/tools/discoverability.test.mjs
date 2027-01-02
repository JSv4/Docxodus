// The pages and files that tell search engines and agents what Docxodus is —
// llms.txt, the sitemap, the landing page's structured data, package tags —
// are prose nothing compiles. This keeps them true: every link resolves to a
// file in the repository, and every API they name exists on the surface they
// name it for.
import assert from 'node:assert/strict';
import test from 'node:test';
import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { join } from 'node:path';

const repoRoot = fileURLToPath(new URL('../../../', import.meta.url));
const read = (relative) => readFileSync(join(repoRoot, relative), 'utf8');

const RAW = 'https://raw.githubusercontent.com/JSv4/Docxodus/main/';
const SITE = 'https://jsv4.github.io/Docxodus/';

/** The repository file a published URL is served from, or null for an external URL. */
function repoFileFor(url) {
  if (url.startsWith(RAW)) return url.slice(RAW.length);
  if (url.startsWith(SITE)) {
    const path = url.slice(SITE.length);
    return `docs/${path === '' || path.endsWith('/') ? `${path}index.html` : path}`;
  }
  return null;
}

/** All source text under a directory, for "is this name defined anywhere here". */
function sources(dir, extension) {
  let text = '';
  for (const entry of readdirSync(join(repoRoot, dir), { withFileTypes: true })) {
    if (entry.name === 'bin' || entry.name === 'obj' || entry.name === 'node_modules') continue;
    const relative = join(dir, entry.name);
    if (entry.isDirectory()) text += sources(relative, extension);
    else if (entry.name.endsWith(extension)) text += read(relative);
  }
  return text;
}

const llms = read('docs/llms.txt');
const section = (heading) => {
  const start = llms.indexOf(`## ${heading}\n`);
  assert.notEqual(start, -1, `llms.txt has no "## ${heading}" section`);
  const end = llms.indexOf('\n## ', start + 1);
  return llms.slice(start, end === -1 ? undefined : end);
};
const catalog = read('tools/mcp-server/ToolCatalog.cs');
const mcpTools = [...catalog
  .matchAll(/new ToolDefinition\(\s*"(docxodus_[a-z_]+)"/g)].map((m) => m[1]);

test('llms.txt follows the llmstxt.org shape', () => {
  const lines = llms.split('\n');
  assert.match(lines[0], /^# Docxodus$/, 'the first line is the H1 project name');
  assert.match(lines[2], /^> \S/, 'a blockquote summary follows the H1');
  assert.ok(llms.includes('\n## Optional\n'), 'secondary links sit under "## Optional"');
  for (const line of lines.filter((l) => l.includes(']('))) {
    assert.match(line, /^- \[[^\]]+\]\(https:\/\/[^)\s]+\): \S/,
      `link lines are "- [name](url): notes" — got: ${line}`);
  }
});

test('every llms.txt and sitemap link to this project resolves to a checked-in file', () => {
  const urls = [
    ...[...llms.matchAll(/\]\((https:[^)]+)\)/g)].map((m) => m[1]),
    ...[...read('docs/sitemap.xml').matchAll(/<loc>([^<]+)<\/loc>/g)].map((m) => m[1]),
  ];
  assert.ok(urls.length > 20, 'the link scan found the links');
  for (const url of urls) {
    const file = repoFileFor(url);
    if (file === null) continue;
    assert.ok(existsSync(join(repoRoot, file)) && statSync(join(repoRoot, file)).isFile(),
      `${url} points at ${file}, which does not exist`);
  }
});

test('the sitemap lists the site URLs and nothing off-site', () => {
  const locs = [...read('docs/sitemap.xml').matchAll(/<loc>([^<]+)<\/loc>/g)].map((m) => m[1]);
  assert.ok(locs.includes(`${SITE}demo/`) && locs.includes(`${SITE}llms.txt`));
  for (const loc of locs) assert.ok(loc.startsWith(SITE), `${loc} is not on the Pages site`);
});

test('the Search Console ownership file is published as Google issued it', () => {
  // Google re-fetches docs/google<token>.html to keep the site verified; deleting or
  // editing it silently drops the site's ownership in Search Console.
  const files = readdirSync(join(repoRoot, 'docs')).filter((name) => /^google[0-9a-f]+\.html$/.test(name));
  assert.ok(files.length > 0, 'docs/ has no google<token>.html verification file');
  for (const name of files) {
    assert.equal(read(`docs/${name}`).trimEnd(), `google-site-verification: ${name}`, `docs/${name} was edited`);
  }
});

test('every API llms.txt names exists on the surface it names it for', () => {
  const corpus = {
    '.NET': sources('Docxodus', '.cs'),
    npm: sources('npm/src', '.ts') + sources('npm-export/src', '.ts'),
    Python: sources('python/src/docx_scalpel', '.py'),
  };
  const cliCommands = { redline: 'tools/redline', docx2html: 'tools/docx2html', docx2oc: 'tools/docx2oc' };
  const exportBins = Object.keys(JSON.parse(read('npm-export/package.json')).bin);
  let checked = 0;

  for (const line of section('Task to API').split('\n').filter((l) => l.startsWith('- '))) {
    // "- Task: .NET `A.B`; npm `c`; Python `d`; MCP `e`; CLI `f g`."
    for (const part of line.slice(line.indexOf(': ') + 2).split('; ')) {
      const surface = Object.keys(corpus).concat('MCP', 'CLI').find((s) => part.includes(`${s} `));
      for (const [, code] of part.matchAll(/`([^`]+)`/g)) {
        checked++;
        if (code.startsWith('docxodus_')) {
          assert.ok(mcpTools.includes(code), `llms.txt names MCP tool ${code}, which ToolCatalog does not define`);
        } else if (surface === 'CLI') {
          const command = code.split(' ')[0];
          assert.ok(cliCommands[command] ? existsSync(join(repoRoot, cliCommands[command])) : exportBins.includes(command),
            `llms.txt names the command "${command}", which no tool here provides`);
        } else if (surface === 'MCP') {
          // An argument value, as in "`docxodus_get_content` with format `html`".
          assert.ok(catalog.includes(`"${code}"`), `llms.txt names MCP value "${code}", which ToolCatalog does not accept`);
        } else {
          assert.ok(surface, `cannot tell which surface \`${code}\` belongs to in: ${line}`);
          // `new DocxSession(bytes)` / `session.find_by_text(...)` / `@docxodus/export` → the names.
          const names = code.startsWith('@') ? [] : code.replace(/\([^)]*\)/g, '')
            .split(/[.\s]+/).filter((n) => n && n !== 'new' && n !== 'session');
          for (const name of names) {
            assert.match(corpus[surface], new RegExp(`\\b${name}\\b`),
              `llms.txt names ${surface} \`${name}\`, which is not in that surface's source`);
          }
        }
      }
    }
  }
  assert.ok(checked > 40, `the scan read the API names (${checked})`);
});

test('the advertised MCP tool count matches the catalog', () => {
  for (const file of ['docs/llms.txt', 'README.md', 'tools/mcp-server/README.md']) {
    const counts = [...read(file).matchAll(/\b(\d+) tools\b/g)].map((m) => Number(m[1]));
    assert.ok(counts.length > 0, `${file} states the tool count`);
    for (const count of counts) assert.equal(count, mcpTools.length, `${file} tool count`);
  }
});

test('the landing page carries valid structured data and one canonical URL', () => {
  const html = read('docs/demo/index.html');
  const [, json] = html.match(/<script type="application\/ld\+json">([\s\S]*?)<\/script>/) ?? [];
  assert.ok(json, 'the landing page has a JSON-LD block');
  const data = JSON.parse(json);
  assert.equal(data['@type'], 'SoftwareApplication');
  assert.equal(data.name, 'Docxodus');
  assert.ok(data.featureList.length >= 5 && data.description.length > 80);
  const canonical = html.match(/<link rel="canonical" href="([^"]+)"/)?.[1];
  assert.equal(canonical, html.match(/<meta property="og:url" content="([^"]+)"/)?.[1]);
  assert.equal(canonical, data.url);
  const llmsLink = html.match(/<link rel="alternate" type="text\/plain"[^>]*href="([^"]+)"/)?.[1];
  assert.equal(repoFileFor(llmsLink), 'docs/llms.txt');
});

test('every page and package introduces Docxodus as the same thing', () => {
  // A search engine or an assistant summarises whichever of these it read last, so they agree.
  const meta = (file) => read(file).match(/<meta name="description" content="([^"]*)"/)[1];
  const opening = (file) => read(file).slice(0, 900);
  const introductions = {
    'README.md': opening('README.md'),
    'npm/README.md': opening('npm/README.md'),
    'python/README.md': opening('python/README.md'),
    'tools/mcp-server/README.md': opening('tools/mcp-server/README.md'),
    'docs/llms.txt': llms.split('\n')[2],
    'npm description': JSON.parse(read('npm/package.json')).description,
    'NuGet description': read('Docxodus/Docxodus.csproj').match(/<Description>([^<]*)</)[1],
    'PyPI description': read('python/pyproject.toml').match(/^description = "([^"]*)"/m)[1],
    'demo page': meta('docs/demo/index.html'),
    'demo structured data': JSON.parse(read('docs/demo/index.html')
      .match(/<script type="application\/ld\+json">([\s\S]*?)<\/script>/)[1]).description,
    'site root': meta('docs/index.html'),
  };
  for (const [where, text] of Object.entries(introductions)) {
    assert.match(text, /open-source Word engine/i, `${where} does not call Docxodus the open-source Word engine`);
    assert.match(text, /tracked/i, `${where} does not mention tracked changes`);
    // Heritage belongs at the end of the README; in an introduction it reads as the headline.
    assert.doesNotMatch(text, /\bfork|OpenXmlPowerTools|Open-Xml-PowerTools/i, `${where} leads with the fork`);
  }
});

test('a removed module is named only to say it was removed', () => {
  // Old package pages still describe these, and summaries of Docxodus repeat them.
  for (const file of ['README.md', 'npm/README.md', 'python/README.md', 'tools/mcp-server/README.md', 'docs/llms.txt']) {
    for (const paragraph of read(file).split(/\n\s*\n|\n(?=- )/)) {
      if (!/WmlComparer|DocumentAssembler|SpreadsheetWriter|PresentationBuilder/.test(paragraph)) continue;
      assert.match(paragraph, /\bremoved\b/, `${file} presents a removed module as current: ${paragraph.slice(0, 120)}`);
    }
  }
});

test('package search metadata names only what the packages do', () => {
  // SpreadsheetML and PresentationML support was removed; tags outlived it once.
  const removed = /\b(xlsx|excel|pptx|powerpoint|spreadsheet|presentation)\b/i;
  const csproj = (file, tag) => read(file).match(new RegExp(`<${tag}>([^<]*)</${tag}>`))[1];
  const npm = JSON.parse(read('npm/package.json'));
  const python = read('python/pyproject.toml');
  const fields = {
    'Docxodus.csproj PackageTags': csproj('Docxodus/Docxodus.csproj', 'PackageTags'),
    'Docxodus.csproj Description': csproj('Docxodus/Docxodus.csproj', 'Description'),
    'npm keywords': npm.keywords.join(';'),
    'npm description': npm.description,
    'pyproject keywords': python.match(/keywords = \[([\s\S]*?)\]/)[1],
  };
  for (const [where, value] of Object.entries(fields)) {
    assert.doesNotMatch(value, removed, `${where} advertises a format Docxodus no longer handles`);
    // The three things people search this project for, in every registry.
    const terms = where.startsWith('npm') ? ['docx', 'redline', 'tracked', 'javascript', 'typescript'] : ['docx', 'redline', 'tracked'];
    for (const term of terms) {
      assert.match(value.toLowerCase(), new RegExp(term), `${where} is missing "${term}"`);
    }
  }
});

test('the MCP server manifest describes the package the release publishes', () => {
  const manifest = JSON.parse(read('tools/mcp-server/.mcp/server.json'));
  const project = read('tools/mcp-server/mcpserver.csproj');
  const [entry] = manifest.packages;

  // NuGet.org reads the first nuget entry to build the client configuration it shows.
  assert.equal(entry.registryType, 'nuget');
  assert.equal(entry.identifier, project.match(/<PackageId>([^<]+)<\/PackageId>/)[1]);
  assert.equal(entry.transport.type, 'stdio');
  assert.match(project, /<PackageType>McpServer<\/PackageType>/, 'listed in NuGet\'s MCP-server search');
  assert.match(project, /<None Include="\$\(McpServerManifest\)" Pack="true" PackagePath="\/\.mcp\/" \/>/);

  // The registry rejects a name without exactly one slash or a description over 100 characters.
  assert.match(manifest.name, /^io\.github\.JSv4\/[a-z0-9._-]+$/);
  assert.ok(manifest.description.length <= 100, `description is ${manifest.description.length} characters`);

  // The registry verifies a NuGet server by finding this line in the package README, which
  // each release freezes into its package.
  assert.ok(read('tools/mcp-server/README.md').includes(`<!-- mcp-name: ${manifest.name} -->`),
    'the package README does not claim the registry name');

  // Release versions are stamped at pack time; a real one checked in would go stale.
  assert.equal(manifest.version, '0.0.0');
  assert.equal(entry.version, '0.0.0');

  // Every setting the manifest offers a client is one the server reads and its README explains.
  const server = sources('tools/mcp-server', '.cs');
  const readme = read('tools/mcp-server/README.md');
  assert.ok(entry.environmentVariables.length > 0);
  for (const { name, description } of entry.environmentVariables) {
    assert.ok(server.includes(`"${name}"`), `the server does not read ${name}`);
    assert.ok(readme.includes(`\`${name}\``), `the README does not document ${name}`);
    assert.ok(description.length > 20, `${name} has no useful description`);
  }
});

test('the release and CI workflows both pack the MCP server through one script', () => {
  const call = /run: \.\/scripts\/pack-mcp-server\.sh \S+ \S+/;
  assert.match(read('.github/workflows/publish.yml'), call, 'publish.yml does not publish the MCP server');
  assert.match(read('.github/workflows/ci.yml'), call, 'ci.yml does not exercise the MCP packaging');
  assert.match(read('.github/workflows/publish.yml'), /dotnet nuget push [^\n]*\\\n\s*\|\| \{/,
    'one refused package stops the push loop before the packages after it');
  assert.ok(existsSync(join(repoRoot, 'scripts/pack-mcp-server.sh')));
});

test('the MCP registry accepts the manifest and every release submits it', () => {
  const [entry] = JSON.parse(read('tools/mcp-server/.mcp/server.json')).packages;
  // The registry compares this string exactly when it checks who owns the package. Its
  // validate endpoint does not, so a wrong one fails only when a release publishes.
  assert.equal(entry.registryBaseUrl, 'https://api.nuget.org/v3/index.json');

  const release = read('.github/workflows/publish.yml');
  const job = release.slice(release.indexOf('\n  register-mcp-server:'), release.indexOf('\n  build-binaries:'));
  assert.match(job, /needs: \[build-test-publish, publish-nuget\]/, 'the registry reads the package from NuGet, so it goes second');
  assert.match(job, /uses: \.\/\.github\/workflows\/publish-mcp-registry\.yml/);
  assert.match(job, /id-token: write/, 'the called workflow cannot raise its own permissions');
});

test('Glama can tie its listing to a maintainer', () => {
  assert.ok(JSON.parse(read('glama.json')).maintainers.includes('JSv4'));
});
