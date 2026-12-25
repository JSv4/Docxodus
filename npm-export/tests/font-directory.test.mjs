// The Node resolver → Playwright binding → browser runtime path is the mechanism #442 turns
// on: fonts.test.mjs exercises discovery/resolver in isolation, and npm/tests/font-runtime.spec.ts
// exercises the browser runtime against a hand-written in-page resolver, but nothing previously
// connected them through the real `__docxodusResolveFonts` binding. This test does.
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { after, before, describe, test } from "node:test";
import { fileURLToPath } from "node:url";
import os from "node:os";
import { syncBuiltinESMExports } from "node:module";
import { chromium } from "playwright-core";
import { renderDocxArtifacts } from "../dist/index.js";
import { LocalFontIndex } from "../dist/fonts/local.js";

const here = dirname(fileURLToPath(import.meta.url));
const packageRoot = dirname(here);
const repositoryRoot = dirname(packageRoot);
const fontFixture = join(repositoryRoot, "docs", "demo", "fonts", "docxodus-canvas-mono.woff2");
const baseOptions = Object.freeze({
  reviewProfile: "final",
  commentProfile: "hidden",
  timeoutMs: 120_000,
});
const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function digest(bytes) {
  return createHash("sha256").update(bytes).digest("hex");
}

function crc32(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ ((crc & 1) ? 0xedb88320 : 0);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function xml(value) {
  return Buffer.from(value, "utf8");
}

function storedZip(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  for (const entry of entries) {
    const name = Buffer.from(entry.name, "utf8");
    const checksum = crc32(entry.data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt32LE(checksum, 14);
    local.writeUInt32LE(entry.data.length, 18);
    local.writeUInt32LE(entry.data.length, 22);
    local.writeUInt16LE(name.length, 26);
    localParts.push(local, name, entry.data);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt32LE(checksum, 16);
    central.writeUInt32LE(entry.data.length, 20);
    central.writeUInt32LE(entry.data.length, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt32LE(offset, 42);
    centralParts.push(central, name);
    offset += local.length + name.length + entry.data.length;
  }
  const directory = Buffer.concat(centralParts);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...localParts, directory, end]));
}

// Requests "Docxodus Canvas Mono" — the exact family the fixture webfont declares — so a
// correctly-wired resolver resolves it exactly rather than falling through to substitution.
function generateFontDirectoryDocx(family = "Docxodus Canvas Mono", text = "Configured font round trip.", alternates = {}) {
  const paragraphs = [family].flat().map(name =>
    `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${name}" w:hAnsi="${name}"/><w:sz w:val="48"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`).join("");
  return storedZip([
    {
      name: "[Content_Types].xml",
      data: xml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
</Types>`),
    },
    {
      name: "_rels/.rels",
      data: xml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/>
</Relationships>`),
    },
    {
      name: "word/_rels/document.xml.rels",
      data: xml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${R_NS}/fontTable" Target="fontTable.xml"/>
</Relationships>`),
    },
    {
      name: "word/fontTable.xml",
      data: xml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="${W_NS}">${Object.entries(alternates).map(([name, alternate]) =>
  `<w:font w:name="${name}"><w:altName w:val="${alternate}"/></w:font>`).join("")}</w:fonts>`),
    },
    {
      name: "word/document.xml",
      data: xml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}"><w:body>
  ${paragraphs}
  <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
</w:body></w:document>`),
    },
  ]);
}

let browser;

before(async () => {
  browser = await chromium.launch({ headless: true });
});

after(async () => {
  await browser?.close();
});

describe("fontDirectories end to end", { concurrency: false }, () => {
  test("resolves a configured face through the Playwright binding into the render report", async () => {
    const fontBytes = await readFile(fontFixture);
    const root = await mkdtemp(join(tmpdir(), "docxodus-font-directory-"));
    try {
      const directory = join(root, "fonts");
      await mkdir(directory);
      await writeFile(join(directory, "docxodus-canvas-mono.woff2"), fontBytes);

      const source = generateFontDirectoryDocx();
      const result = await renderDocxArtifacts(source, {
        ...baseOptions,
        browser,
        outputs: ["html"],
        fontDirectories: [directory],
        fontLicenseAttestations: [{
          schemaVersion: 1,
          usage: "standalone-document-font-embedding",
          fileSha256: digest(fontBytes),
          embeddingPermitted: true,
          permittedOutputs: ["html", "pdf"],
          subsettingPermitted: true,
          basis: "Docxodus test fixture license",
          attester: "Docxodus test suite",
        }],
      });

      assert.equal(result.renderReport.fonts.length, 1);
      const [font] = result.renderReport.fonts;
      assert.equal(font.requestedFamily, "Docxodus Canvas Mono");
      assert.equal(font.status, "resolved");
      assert.equal(font.source, "attested");
      assert.equal(font.faceMatch, "exact");
      assert.equal(font.fileSha256, digest(fontBytes));
      assert.equal(result.renderReport.fontIdentity.resolverContract,
        "https://docxodus.dev/contracts/font-resolver/v1");
      assert.equal(
        result.renderReport.warnings.some((warning) => warning.code === "font_unavailable"),
        false,
      );
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  test("carries a Node-side discovery failure's real code and remediation across the binding", async () => {
    const root = await mkdtemp(join(tmpdir(), "docxodus-font-directory-"));
    try {
      const directory = join(root, "fonts");
      await mkdir(directory);
      const linkTarget = join(root, "outside.woff2");
      await writeFile(linkTarget, await readFile(fontFixture));
      const { symlink } = await import("node:fs/promises");
      await symlink(linkTarget, join(directory, "linked.woff2"));

      const source = generateFontDirectoryDocx();
      await assert.rejects(
        renderDocxArtifacts(source, {
          ...baseOptions,
          browser,
          outputs: ["html"],
          fontDirectories: [directory],
        }),
        (error) => error.code === "resource_policy_failure"
          && error.phase === "font_loading"
          && /symlink/.test(error.message)
          && /[Ss]ymlink/.test(error.remediation),
      );
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  test("opt-in local fonts reach HTML and PDF with path-free identity and unchanged default behavior", async t => {
    if (process.platform !== "linux" && process.platform !== "darwin") return t.skip("uses a POSIX user-font location");
    const root = await mkdtemp(join(tmpdir(), "docxodus-private-local-"));
    const originalHome = os.homedir;
    // Isolate the standard user-font root without installing a font or changing HOME.
    os.homedir = () => root;
    syncBuiltinESMExports();
    try {
      const directory = join(root, process.platform === "darwin" ? "Library/Fonts" : ".local/share/fonts");
      await mkdir(directory, { recursive: true });
      const font = await readFile(join(here, "fixtures/docxodus-policy-base.ttf"));
      const path = join(directory, "private.ttf");
      await writeFile(path, font);
      const source = generateFontDirectoryDocx("Docxodus Policy Test", "ALDER BIRCH CEDAR");
      const options = { ...baseOptions, browser, outputs: ["html", "pdf"] };
      const defaultResult = await renderDocxArtifacts(source, options);
      const disabled = await renderDocxArtifacts(source, { ...options, fontSources: [] });
      assert.equal(defaultResult.html, disabled.html);
      assert.equal(defaultResult.rendererFingerprint, disabled.rendererFingerprint);
      assert.equal(defaultResult.renderReport.fonts[0].source, "browser");

      const local = await renderDocxArtifacts(source, { ...options, fontSources: ["local"], strictFonts: true });
      const resolved = local.renderReport.fonts.find(face => face.requestedFamily === "Docxodus Policy Test");
      assert.equal(resolved.source, "local");
      assert.equal(resolved.version, "Version 1.000");
      assert.equal(resolved.fileSha256, digest(font));
      assert.equal(resolved.verified, true);
      assert.ok(local.pdf.length > 0);
      assert.match(local.html, /data:font\/ttf;base64,/);
      assert.equal(JSON.stringify(local.renderReport).includes(root), false);
      assert.equal(JSON.stringify(local.renderReport).includes("private.ttf"), false);

      const changed = Buffer.concat([font, Buffer.from([0, 0, 0, 0])]);
      await writeFile(path, changed);
      const updated = await renderDocxArtifacts(source, { ...options, fontSources: ["local"], strictFonts: true });
      assert.notEqual(local.rendererFingerprint, updated.rendererFingerprint);
      assert.equal(updated.renderReport.fonts[0].fileSha256, digest(changed));
    } finally {
      os.homedir = originalHome;
      syncBuiltinESMExports();
      await rm(root, { recursive: true, force: true });
    }
  });

  test("extracted configured collection faces load in Chromium and reach PDF", async () => {
    const directory = await mkdtemp(join(tmpdir(), "docxodus-collection-browser-"));
    try {
      await writeFile(join(directory, "fonts.otc"), await readFile(join(here, "fixtures/docxodus-test-collection.otc")));
      const result = await renderDocxArtifacts(generateFontDirectoryDocx("Docxodus CFF Test", "MAPLE OAK ASH"), {
        ...baseOptions, browser, outputs: ["html", "pdf"], fontDirectories: [directory], strictFonts: true,
      });
      assert.ok(result.pdf.length > 0);
      assert.equal(result.renderReport.fonts[0].source, "configured");
      assert.equal(result.renderReport.fonts[0].verified, true);
      assert.equal(result.renderReport.fonts[0].resolvedFamily, "Docxodus CFF Test");
      assert.equal(result.renderReport.fonts[0].format, "otf");
    } finally { await rm(directory, { recursive: true, force: true }); }
  });

  /** The line height and the text's width in ems of a paragraph in each family, with one face that stands in for all. */
  async function standIn(families, alternates) {
    const directory = await mkdtemp(join(tmpdir(), "docxodus-stand-in-"));
    const context = await browser.newContext();
    try {
      await writeFile(join(directory, "carlito.ttf"), await readFile(join(here, "fixtures/synthetic-carlito.ttf")));
      const result = await renderDocxArtifacts(generateFontDirectoryDocx(families, "ALDER BIRCH CEDAR", alternates), {
        ...baseOptions, browser, outputs: ["html", "pdf"], fontDirectories: [directory],
      });
      assert.ok(result.pdf.length > 0);
      assert.deepEqual(result.renderReport.fonts.map(font => [font.requestedFamily, font.status, font.resolvedFamily]).sort(),
        families.map(family => [family, "substituted", "Carlito"]).sort());

      const page = await context.newPage();
      await page.setContent(result.html);
      await page.evaluate(() => document.fonts.ready);
      return await page.evaluate(() =>
        [...document.querySelectorAll(".page-box p")].map(paragraph => {
          const size = 32; // 24 pt
          const words = [...paragraph.querySelectorAll("tspan")].map(word => word.getBoundingClientRect());
          return {
            line: paragraph.getBoundingClientRect().height / size,
            width: (words.at(-1).right - words[0].left) / size,
          };
        }));
    } finally {
      await context.close();
      await rm(directory, { recursive: true, force: true });
    }
  }
  const near = (actual, expected, label, within = 0.01) => assert.ok(Math.abs(actual - expected) < within, `${label}: ${actual}, not ${expected}`);

  test("text in a substitute keeps the declared font's line height and average width", async () => {
    // Calibri has the face's widths and line box, Segoe UI and Century Gothic have neither.
    // Alder Plain is unknown, and the document names Segoe UI as its alternate.
    const [calibri, segoe, gothic, alternate] = await standIn(["Calibri", "Segoe UI", "Century Gothic", "Alder Plain"], { "Alder Plain": "Segoe UI" });
    near(segoe.line, (2210 + 514) / 2048, "Segoe UI line height");
    near(gothic.line, (2060 + 451) / 2048, "Century Gothic line height");
    near(alternate.line, segoe.line, "line height by the alternate family");
    near(segoe.width / calibri.width, 1.082, "Segoe UI width");
    near(alternate.width, segoe.width, "width by the alternate family");
    near(gothic.width / calibri.width, 1.178, "Century Gothic width");
  });

  test("a face chosen for the font's alternate is not fitted to the font", async () => {
    const [calibri, metricAlternate, exactAlternate] = await standIn(["Calibri", "Segoe UI", "Century Gothic"], { "Segoe UI": "Calibri", "Century Gothic": "Carlito" });
    for (const [face, label] of [[metricAlternate, "the alternate's own stand-in"], [exactAlternate, "the alternate itself"]]) {
      // The test face's own line box is 0.011em lower than Calibri's.
      near(face.line, calibri.line, `line height of ${label}`, 0.02);
      near(face.width, calibri.width, `width of ${label}`);
    }
  });

  test("a browser-rejected local face falls through to the configured substitute", async t => {
    if (process.platform !== "linux" && process.platform !== "darwin") return t.skip("uses a POSIX user-font location");
    const root = await mkdtemp(join(tmpdir(), "docxodus-local-retry-"));
    const originalHome = os.homedir;
    os.homedir = () => root;
    syncBuiltinESMExports();
    try {
      const directory = join(root, process.platform === "darwin" ? "Library/Fonts" : ".local/share/fonts");
      const configured = join(root, "configured");
      await mkdir(directory, { recursive: true }); await mkdir(configured);
      const invalid = await readFile(join(here, "fixtures/synthetic-calibri.ttf"));
      for (let index = 0; index < invalid.readUInt16BE(4); index++) {
        const record = 12 + index * 16;
        if (invalid.toString("ascii", record, record + 4) === "head") invalid.writeUInt32BE(0, invalid.readUInt32BE(record + 8) + 12);
      }
      await writeFile(join(directory, "calibri.ttf"), invalid);
      await writeFile(join(configured, "carlito.ttf"), await readFile(join(here, "fixtures/synthetic-carlito.ttf")));
      const source = generateFontDirectoryDocx("Calibri", "ALDER BIRCH CEDAR");
      const options = { ...baseOptions, browser, outputs: ["html", "pdf"], fontDirectories: [configured], fontSources: ["local"] };
      const result = await renderDocxArtifacts(source, options);
      assert.equal(result.renderReport.fonts[0].status, "substituted");
      assert.equal(result.renderReport.fonts[0].resolvedFamily, "Carlito");
      assert.equal(result.renderReport.fonts[0].source, "configured");
      assert.ok(result.renderReport.warnings.some(warning => warning.code === "local_font_skipped" && /Calibri.*browser could not decode/.test(warning.message)));
      await assert.rejects(renderDocxArtifacts(source, { ...options, strictFonts: true }), error =>
        error.code === "resource_policy_failure" && /Calibri.*browser could not decode/.test(error.message));
    } finally {
      os.homedir = originalHome; syncBuiltinESMExports();
      await rm(root, { recursive: true, force: true });
    }
  });

  test("the render deadline aborts host-side local discovery", { timeout: 20_000 }, async t => {
    let observedSignal, release;
    t.mock.method(LocalFontIndex.prototype, "prepare", (_limits, signal) => {
      observedSignal = signal;
      return new Promise(resolve => {
        release = resolve;
        signal.addEventListener("abort", resolve, { once: true });
      });
    });
    try {
      await assert.rejects(renderDocxArtifacts(generateFontDirectoryDocx("Calibri", "ALDER"), {
        ...baseOptions, browser, outputs: ["html"], fontSources: ["local"], timeoutMs: 5000,
      }), error => error.code === "readiness_timeout");
      assert.ok(observedSignal, "the local index was reached before the deadline");
      assert.equal(observedSignal.aborted, true);
    } finally { release?.(); }
  });
});
