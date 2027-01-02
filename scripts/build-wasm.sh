#!/bin/bash
set -e

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "$SCRIPT_DIR/.." && pwd)"
WASM_PROJECT="$REPO_ROOT/wasm/DocxodusWasm"
NPM_DIR="$REPO_ROOT/npm"
WASM_DIST="$NPM_DIR/dist/wasm"

echo "Building Docxodus WASM..."
echo "Project: $WASM_PROJECT"
echo "Output: $WASM_DIST"

# Publish in Release mode for trimming and smaller size. Extra arguments go straight to
# dotnet publish, so a variant build is one command and no edit to this script — e.g.
# scripts/record-aot-profile.sh builds the AOT-profiler flavour with
# `-p:RunAOTCompilation=false -p:WasmProfilers=aot`.
cd "$WASM_PROJECT"
dotnet publish -c Release "$@"

# Source AppBundle location (publish output differs from build)
APPBUNDLE="$WASM_PROJECT/bin/Release/net10.0/browser-wasm/AppBundle"

if [ ! -d "$APPBUNDLE" ]; then
    echo "Error: AppBundle not found at $APPBUNDLE"
    echo "Checking publish output location..."
    APPBUNDLE="$WASM_PROJECT/bin/Release/net10.0/browser-wasm/publish/wwwroot"
fi

if [ ! -d "$APPBUNDLE" ]; then
    echo "Trying alternative publish location..."
    APPBUNDLE="$WASM_PROJECT/bin/Release/net10.0/browser-wasm/native"
fi

if [ ! -d "$APPBUNDLE" ]; then
    echo "Error: AppBundle not found"
    exit 1
fi

echo "AppBundle found at: $APPBUNDLE"

# Clean and create destination
rm -rf "$WASM_DIST"
mkdir -p "$WASM_DIST"

# Copy the _framework directory (contains all WASM and JS files).
# Debug artifacts (.map source maps, .symbols) are excluded — they are dead weight
# in the npm package; use a Debug build when you need them.
echo "Copying _framework (excluding debug artifacts)..."
mkdir -p "$WASM_DIST/_framework"
find "$APPBUNDLE/_framework" -maxdepth 1 -type f \
    ! -name "*.map" ! -name "*.symbols" \
    -exec cp {} "$WASM_DIST/_framework/" \;

# Copy main.js
echo "Copying main.js..."
cp "$WASM_PROJECT/main.js" "$WASM_DIST/"

# Copy index.html for testing
cp "$WASM_PROJECT/index.html" "$WASM_DIST/"

# Patch dotnet.js and dotnet.native.js for cross-origin CDN compatibility
# The .NET WASM runtime uses credentials:"same-origin" which conflicts with CDN's CORS wildcard
# (Access-Control-Allow-Origin: * cannot be used with credentials)
# Both files make fetch requests and both need to be patched.
echo "Patching dotnet.js and dotnet.native.js for CDN compatibility..."
if [[ "$OSTYPE" == "darwin"* ]]; then
    # macOS sed requires empty string for -i
    sed -i '' 's/credentials:"same-origin"/credentials:"omit"/g' "$WASM_DIST/_framework/dotnet.js"
    sed -i '' 's/credentials:"same-origin"/credentials:"omit"/g' "$WASM_DIST/_framework/dotnet.native.js"
else
    sed -i 's/credentials:"same-origin"/credentials:"omit"/g' "$WASM_DIST/_framework/dotnet.js"
    sed -i 's/credentials:"same-origin"/credentials:"omit"/g' "$WASM_DIST/_framework/dotnet.native.js"
fi

# Verify the patches were applied
echo "Verifying patches..."
if grep -q 'credentials:"same-origin"' "$WASM_DIST/_framework/dotnet.js" 2>/dev/null; then
    echo "WARNING: dotnet.js still contains credentials:same-origin"
fi
if grep -q 'credentials:"same-origin"' "$WASM_DIST/_framework/dotnet.native.js" 2>/dev/null; then
    echo "WARNING: dotnet.native.js still contains credentials:same-origin"
fi

# Some .NET WASM SDK builds emit per-asset "integrity" in dotnet.boot.js, but the
# published loader (dotnet.js) only applies SRI when the field is named "hash".
# Normalize so asset fetches get integrity checks (matches published npm packages).
BOOT_JS="$WASM_DIST/_framework/dotnet.boot.js"
if [[ -f "$BOOT_JS" ]] && grep -q '"integrity"' "$BOOT_JS"; then
    echo "Normalizing dotnet.boot.js asset integrity fields to hash..."
    if [[ "$OSTYPE" == "darwin"* ]]; then
        sed -i '' 's/"integrity"\([[:space:]]*:[[:space:]]*"sha256-\)/"hash"\1/g' "$BOOT_JS"
    else
        sed -i 's/"integrity"\([[:space:]]*:[[:space:]]*"sha256-\)/"hash"\1/g' "$BOOT_JS"
    fi
fi

# Turn off the jiterpreter's interp-entry thunks (issue #1704). They are the WebAssembly stubs
# the runtime generates, once a method is hot, for compiled (AOT) code calling an interpreted
# method. With them on, a nursery collection that lands while AOT and interpreted frames
# alternate over freshly allocated objects (deep-cloning a just-parsed styles tree was the
# observed case) can leave a frame holding a stale reference, and the next cast through it throws
# InvalidCastException: about 1 comparison in 100 after warm-up, none without the thunks. The
# runtime's built-in entry path stays; traces and jit-call thunks stay on.
# npm/tests/wasm-runtime-config.spec.ts pins the setting; wasm-packaging.md has the evidence.
#
# The boot config is the one place every loader reads, and the SDK has no input for its
# runtimeOptions (WasmExtraConfig lands under extensions.extra, which the runtime ignores), so
# the option is added to the generated file here.
echo "Adding runtime options to dotnet.boot.js..."
node -e '
const fs = require("fs"), [file, ...options] = process.argv.slice(1);
const parts = /^([\s\S]*\/\*json-start\*\/)([\s\S]*)(\/\*json-end\*\/[\s\S]*)$/.exec(fs.readFileSync(file, "utf8"));
if (!parts) { console.error("ERROR: no json-start/json-end config block in " + file); process.exit(1); }
const config = JSON.parse(parts[2]);
config.runtimeOptions = [...new Set([...(config.runtimeOptions ?? []), ...options])];
fs.writeFileSync(file, parts[1] + JSON.stringify(config, null, 2) + parts[3]);
' "$BOOT_JS" --no-jiterpreter-interp-entry-enabled

# Precompress every framework asset with Brotli (quality 11) so hosts that support
# content negotiation (nginx brotli_static, Caddy precompressed, Netlify, Vercel,
# Cloudflare Pages) can serve ~5.4 MiB over the wire instead of ~24.5 MiB. The .br
# siblings ship in the npm package; hosts that ignore them serve the raw files
# exactly as before. gzip is deliberately NOT precompressed — gzip-capable hosts
# compress on the fly, while brotli-11 is too slow for that.
echo ""
# The assets compress concurrently on libuv's thread pool, sized to the machine; the output is
# byte-identical to compressing them one at a time.
echo "Precompressing framework assets (brotli -11)..."
UV_THREADPOOL_SIZE="$(node -p 'require("os").availableParallelism()')" node -e '
const fs = require("fs"), zlib = require("zlib"), path = require("path"), { promisify } = require("util");
const compress = promisify(zlib.brotliCompress);
const dir = process.argv[1];
const files = fs.readdirSync(dir).filter(f => !f.endsWith(".br") && fs.statSync(path.join(dir, f)).isFile());
Promise.all(files.map(async f => {
  const p = path.join(dir, f);
  const buf = fs.readFileSync(p);
  const params = {
    [zlib.constants.BROTLI_PARAM_QUALITY]: 11,
    [zlib.constants.BROTLI_PARAM_SIZE_HINT]: buf.length
  };
  // The generated schema assembly compresses better with this window and distance encoding.
  if (f === "DocumentFormat.OpenXml.wasm") {
    params[zlib.constants.BROTLI_PARAM_LGWIN] = 21;
    params[zlib.constants.BROTLI_PARAM_NPOSTFIX] = 2;
  }
  const c = await compress(buf, { params });
  fs.writeFileSync(p + ".br", c);
  return [buf.length, c.length];
})).then(sizes => {
  const raw = sizes.reduce((sum, [r]) => sum + r, 0), br = sizes.reduce((sum, [, b]) => sum + b, 0);
  console.log(`  ${sizes.length} assets: ${(raw/1048576).toFixed(2)} MB raw -> ${(br/1048576).toFixed(2)} MB brotli`);
  fs.writeFileSync(path.join(dir, ".wire-size"), String(br));
});
' "$WASM_DIST/_framework"

# Report sizes
echo ""
echo "Build complete! File sizes:"
echo "----------------------------"
echo "Largest WASM files:"
du -h "$WASM_DIST/_framework/"*.wasm 2>/dev/null | sort -rh | head -10

echo ""
echo "Total file count:"
find "$WASM_DIST/_framework" -type f | wc -l

echo ""
echo "Total WASM directory size:"
du -sh "$WASM_DIST"

# Wire-size budget gate. The brotli total is what a negotiation-capable host sends
# to boot the runtime. The expanded editor/annotation AOT profile buys a sustained
# ~2–3x annotation speedup (#783); keep that coverage when evaluating payload growth.
# Flow page-field forwarding measured 6,047,829 bytes on CI runtime 10.0.14 versus
# 6,042,349 on its base. The 4 KiB budget increase covers the 2,133-byte overage;
# assembly roots, dependencies and AOT profile are unchanged. Before raising again,
# inspect benchmarks/aot-coverage/README.md and docs/architecture/wasm-packaging.md.
# Main at 351de4e2 (after the section line-grid work, #1551) measured 6,049,876 bytes on
# CI runtime 10.0.15, 84 bytes over 5908 KiB; another 4 KiB covers it. Assembly roots,
# dependencies and the AOT profile are unchanged.
# The general EMF/WMF renderer (#1706) measured 6,063,274 bytes on CI, 9,386 bytes over
# 5912 KiB: about 13 KB of Brotli for metafile playback that the browser renders without
# SkiaSharp. 12 KiB more covers it; assembly roots, dependencies and the AOT profile are
# unchanged.
# Merged with the OMML structures (#1705) and the symbol-font tables (#1707), which each fit
# the budget of their own branch, the three together measured 6,068,407 bytes on CI, 2,231
# bytes over 5924 KiB; another 4 KiB covers it. Assembly roots, dependencies and the AOT
# profile are unchanged.
# The Strict value conversion (#1758) adds 5,417 bytes, all of it in Docxodus.wasm (+7 KiB
# raw for the percentage table and its methods; no framework assembly changed size), measured
# by two local builds that differ only in that change. With the section pairing of #1757 also
# merged, CI runners measured the payload at 6,069,718 to 6,072,589 bytes, up to 2,317 over
# 5928 KiB. 8 KiB more covers that spread between runners. Assembly roots, dependencies and
# the AOT profile are unchanged.
# A list's levels and Continue Numbering (#1790: GetListLevels, SetListLevels, ContinueNumbering,
# their JSON and the numbering-definition code behind them) add 6,440 bytes, measured by two local
# builds of main 4d94dc32 and the branch that differ only in that change (6,057,148 -> 6,063,588).
# CI measured the branch at 6,078,467 bytes before its rebase, 3 over 5936 KiB. 8 KiB more covers
# the change with the spread between runners; assembly roots, dependencies and the AOT profile are
# unchanged.
# The comparison fixes for #1804 and #1805 add no wire size of their own: local builds of main f5cefdd1 and
# each branch, differing only in that change, measured 6,086,099 (main), 6,086,133 (#1805) and 6,083,500
# (#1804) bytes, and CI's build-npm job measured the #1805 branch at 6,083,474. CI's fidelity compare job,
# on a different runner, measured the same branches at 6,087,674 and 6,090,928, up to 4,272 over 5944 KiB:
# main had 557 bytes of headroom on local and build-npm builds, less than that spread. 8 KiB more covers it;
# assembly roots, dependencies and the AOT profile are unchanged.
# The content-control table fixes for #1810 (on top of the Consolidate marker fixes for #1812) measured
# 6,099,381 to 6,100,036 bytes on CI's build, build-npm and compare jobs, up to 5,188 over 5952 KiB, against
# 6,081,672 for main c70ea5e9 and 6,084,232 to 6,087,847 for the #1812 branch below it on the same jobs. Local
# builds of the three measured 6,081,885, 6,079,102 and 6,088,766: on these branches CI's output runs up to
# 11 KB over a local build, more than any spread recorded above. 12 KiB more covers the change and the section
# fixes for #1809 (CI measured that branch 2,126 over main) landing beside it; assembly roots, dependencies and
# the AOT profile are unchanged.
# Table Properties (SetTableProperties, SetCellProperties, GetTableProperties, their JSON and bridge
# exports) add about 6 KB: CI's fidelity compare job measured the branch at 6,107,394 bytes and
# main at 6,101,383 on the same job, which had 5,753 bytes of room under 5964 KiB, so the branch
# was 258 bytes over. 8 KiB more covers it and the spread between runners; assembly roots,
# dependencies and the AOT profile are unchanged.
# Tab stops (GetTabStops, SetTabStops, SetDefaultTabStop, their JSON and bridge exports), with main's
# content-control date formats (#1853) below it: CI measured the branch at 6,111,407 bytes on build and
# build-npm and 6,115,564 on compare, up to 236 over 5972 KiB, and the outline on top of it at 6,118,046.
# 8 KiB more covers both and the cross-references landing beside them; assembly roots, dependencies and
# the AOT profile are unchanged.
# Cross-references (AddReferenceBookmark, the number and page switches, reference markers in rendered
# HTML, their JSON and bridge exports), on top of tab stops and the outline: CI measured the branch at
# 6,112,865 bytes on one runner and 6,123,723 on another, 203 over 5980 KiB, and UpdateFields on top of it at
# 6,123,332 and 6,123,941. 12 KiB more covers both and that spread; assembly roots, dependencies and the
# AOT profile are unchanged.
# The shared move rules (#1861: the move context, the paragraph between tables, revision grouping, and their
# review rounds), with #1862 and #1863 above them: CI measured the three branches at 6,130,903 to 6,138,923
# bytes on its build, build-npm and compare jobs, up to 3,115 over 5992 KiB, against 6,131,871 for main on the
# compare job; the same code measured up to 8 KB apart on different runners. 12 KiB more covers the change and
# that spread; assembly roots, dependencies and the AOT profile are unchanged.
# The editor's field follow-ups (#1898: the side of a picture or an empty field, and its review round: a link's and a
# move source's edges, an empty field result), with the in-place editing of a merge-built link (#1899) above it: CI
# measured #1898 at 6,145,444 bytes on build and build-npm and 6,147,803 on compare, 293 under 6004 KiB, and #1899's
# previous head at up to 6,147,878; the review round adds about 2.3 KB to #1899 on a local build, which measured it at
# 6,150,300, 2,204 over. 8 KiB more covers the stack and the spread between runners; assembly roots, dependencies and
# the AOT profile are unchanged.
# The markup comparison of #1941 (reading attribute order and namespace declarations as no change, in the numbering,
# style, theme and part comparisons, and its review round): CI measured the branch at 6,156,143 bytes on build and
# 6,155,466 to 6,158,121 on two compare runners, up to 1,833 over 6012 KiB, against 6,151,180 and 6,150,122 for main
# 99ed626e. 8 KiB more covers it and the spread between runners; assembly roots, dependencies and the AOT profile are
# unchanged.
# The Consolidate list restart (#1949: the numbering copy's override and content comparison, the move of a reviewer's
# restarted list, and its review rounds), on top of #1941: CI measured the branch at 6,160,765 bytes on build and
# 6,161,078 on compare, against 6,156,143 and 6,155,466 for #1941 below it on the same jobs, about 5 KB more; #1941's own
# compare runners differed by 2.7 KB. 8 KiB more covers it and that spread; assembly roots, dependencies and the AOT
# profile are unchanged.
# CI measured 6,175,966 bytes for bookmarks (#1957) and 6,175,159 for lists and fields (#1974).
# Allow 32 KiB for their combined growth with the editor and field instruction changes. The
# local combined build measured 6,170,432 bytes on a different runtime. No new assembly roots.
# The comparison, table and page layout changes of #2007 to #2021 (tab stops, floating tables, page borders, objects
# with text around them) leave 6,196,357 to 6,198,913 bytes on CI. Identical files vary by 7 KB with the runner: #2012
# measured 6,199,863 to 6,203,276 on its branch and 6,206,944 on main, 1,504 over 6060 KiB. 12 KiB more covers that
# spread; assembly roots, dependencies and the AOT profile are unchanged.
# Creating documents from content (#2044: the builder, the content model and its strict JSON reader) adds about 33 KB,
# nearly all of it in Docxodus.wasm: a local build measured 6,239,779 bytes against 6,207,241 for main a9e6fb9 on the same
# machine. 32 KiB more covers it and the 7 KB spread between runners; assembly roots, dependencies and the AOT profile are
# unchanged.
WIRE_BUDGET_BYTES=$((6104 * 1024))
WIRE_BYTES=$(cat "$WASM_DIST/_framework/.wire-size")
rm -f "$WASM_DIST/_framework/.wire-size"
echo ""
echo "Wire size (brotli total): $WIRE_BYTES bytes (budget: $WIRE_BUDGET_BYTES bytes)"
if [ "$WIRE_BYTES" -gt "$WIRE_BUDGET_BYTES" ]; then
    echo "ERROR: WASM wire payload exceeds the ${WIRE_BUDGET_BYTES}-byte budget."
    echo "Did an assembly get re-rooted (TrimmerRootAssembly) or a dependency grow?"
    exit 1
fi
