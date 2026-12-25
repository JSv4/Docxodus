# WmlToHtmlConverter.cs - Gaps and Deficiencies

*Last updated: December 2025*

*Verified: December 2025 - All resolved features confirmed working via automated test suite (`FeatureVerificationTests.cs`)*

This document catalogs known gaps, limitations, and areas for improvement in the WmlToHtmlConverter.

## Quick Reference

| Category | Gap | Severity |
|----------|-----|----------|
| ~~**Layout**~~ | ~~No `@page` CSS rule for print/PDF~~ | ~~Medium~~ ✅ |
| ~~**Layout**~~ | ~~Table width calculation inconsistent~~ | ~~Medium~~ ✅ |
| ~~**Layout**~~ | ~~Borderless table detection missing~~ | ~~Medium~~ ✅ |
| **Layout** | Wrapper divs for simple borders | Low |
| **Layout** | Empty paragraphs verbose | Low |
| ~~**Rendering**~~ | ~~Theme colors not resolved~~ | ~~Medium~~ ✅ |
| **Rendering** | Text box content lost | Medium |
| **Rendering** | Tab leader count varies by platform | Low |
| ~~**Accessibility**~~ | ~~No `lang` attribute on html/body~~ | ~~Medium~~ ✅ |
| ~~**Accessibility**~~ | ~~No `lang` attribute on foreign text spans~~ | ~~Medium~~ ✅ |
| **Accessibility** | No ARIA roles | Low |
| ~~**Fonts**~~ | ~~Limited font fallback (28 fonts)~~ | ~~Medium~~ ✅ |
| ~~**Fonts**~~ | ~~No CJK font-family fallback chain~~ | ~~Medium~~ ✅ |
| **Features** | Field code resolution (TOC page numbers) | Medium |
| **Features** | Pagination is CSS-only | Low |

---

## Layout Issues

### ~~1. No Page/Document Setup CSS~~ ✅ RESOLVED

**Status:** Implemented in December 2025

**Solution Implemented:**
- New `GeneratePageCss` setting enables `@page` CSS rule generation
- Reads page dimensions from `w:sectPr/w:pgSz` and margins from `w:sectPr/w:pgMar`
- Generates proper `@page { size: Xin Yin; margin: ... }` CSS rules
- Supports US Letter, A4, and custom page sizes
- Disabled by default for backward compatibility

---

### ~~2. Table Width Calculation Inconsistent~~ ✅ RESOLVED

**Status:** Implemented in December 2025

**Solution Implemented:**
- `ProcessTable` now handles DXA widths in addition to percentage widths
- Tables with `w:tblW[@w:type="dxa"]` render with proper `width: XXpt` CSS
- Conversion formula: `dxa / 20 = points` (standard twips conversion)
- Percentage widths continue to work as before

---

### ~~3. Borderless Table Detection Missing~~ ✅ RESOLVED

**Status:** Implemented in December 2025

**Solution Implemented:**
- New `IsTableBorderless()` helper detects tables with nil/none/missing borders
- Borderless tables get `data-borderless="true"` attribute on the `<table>` element
- Checks all border sides: top, left, bottom, right, insideH, insideV
- Enables CSS-based styling: `table[data-borderless="true"] td { border: none !important; }`

---

### 4. Wrapper Divs for Simple Borders

**Severity:** Low

**Problem:** Horizontal rules are rendered with unnecessary wrapper `<div>` elements.

**LibreOffice:**
```html
<p style="border-bottom: 1px solid #cccccc">...</p>
```

**Ours:**
```html
<div class="pt-000007"><p>...</p></div>
```

**Impact:** More complex DOM, harder to style/select.

**Solution:** Apply paragraph borders directly to `<p>` element when possible.

---

### 5. Empty Paragraphs Verbose

**Severity:** Low

**Problem:** Empty paragraphs generate unnecessary markup.

**LibreOffice:**
```html
<p><br/></p>
```

**Ours:**
```html
<p dir="ltr" class="pt-Normal"><span class="pt-000000"></span></p>
```

**Impact:** Bloated HTML output.

**Solution:** Simplify empty paragraphs to `<p><br/></p>` or just `<br/>` where appropriate.

---

## Rendering Issues

### ~~6. Theme Colors Not Resolved~~ ✅ RESOLVED

**Status:** Implemented in December 2025

**Solution Implemented:**
- New `ResolveThemeColors` setting enables theme color resolution (default: true)
- Reads color scheme from `theme1.xml` (`a:clrScheme` element)
- Supports all 12 theme colors: dk1, lt1, dk2, lt2, accent1-6, hlink, folHlink
- Applies `w:themeTint` (lighten) and `w:themeShade` (darken) modifiers
- Resolves `w:themeColor` in run colors, paragraph/cell shading, and fills
- Falls back to explicit color value if theme color not found

---

### 7. Text Box Content Not Fully Rendered

**Severity:** Medium
**Location:** Line 2041

Text boxes (`w:txbxContent`) are explicitly trimmed:
- `DescendantsTrimmed(W.txbxContent)` is used throughout
- Text box content is preserved but not transformed to proper HTML `<div>` or `<aside>` elements

**Impact:** Content inside text boxes is lost in HTML output.

---

### 8. Tab Leader Count Varies by Platform

**Severity:** Low

Leader character count may vary by platform due to font measurement differences:
- Desktop (.NET): Uses SkiaSharp for actual font measurement
- WASM: Uses character-based estimation

The tab span width is correct; only the dot count filling that width varies.

---

### 9. Line Height Calculation

**Severity:** Low

**Problem:** Line height values differ from LibreOffice output.

| Content Type | LibreOffice | Ours |
|--------------|-------------|------|
| Body text | `115%` | `115.0%` (extra decimal) |
| Default | `100%` | `108%` |

**Impact:** Minor spacing differences.

**Solution:** Review `w:spacing/@w:line` conversion and remove unnecessary decimal places.

---

## Accessibility Issues

### ~~10. No Document Language Attribute~~ ✅ RESOLVED

**Status:** Implemented in December 2025

**Solution Implemented:**
- `<html>` element now includes `lang` attribute (e.g., `<html lang="en-US">`)
- Language auto-detected from `w:themeFontLang` in document settings
- Falls back to default paragraph style's language, then "en-US"
- New `DocumentLanguage` setting allows manual override

---

### ~~11. No Language Attributes on Foreign Text~~ ✅ RESOLVED

**Status:** Implemented in December 2025

**Solution Implemented:**
- `GetLangAttribute()` now uses actual document default language (not hardcoded "en-US")
- Foreign text spans get `lang` attribute when different from document default
- Supports western, bidi (Arabic/Hebrew), and east Asian language detection

---

### 12. No ARIA Roles

**Severity:** Low

- Images get `alt` text from `descr` attribute (good)
- No ARIA roles on semantic elements like tables, lists
- No `role="presentation"` on layout tables

---

## Font Issues

### ~~13. Limited Font Fallback~~ ✅ RESOLVED

**Status:** Implemented in December 2025

**Solution Implemented:**
- Unknown fonts now get appropriate generic fallback (serif, sans-serif, or monospace)
- `FontClassifier` helper uses pattern matching on font names to determine fallback
- Fonts with "sans" pattern → sans-serif
- Fonts with "mono", "code", "courier" patterns → monospace
- Other fonts default to serif
- Fixed Courier New and Lucida Console to include monospace fallback

---

### ~~14. No CJK Font-Family Fallback Chain~~ ✅ RESOLVED

**Status:** Implemented in December 2025

**Solution Implemented:**
- CJK text now gets language-specific font fallback chains
- Japanese (ja-JP): `'Noto Serif CJK JP', 'Noto Sans CJK JP', 'Yu Mincho', 'MS Mincho', ...`
- Simplified Chinese (zh-hans): `'Noto Serif CJK SC', 'Microsoft YaHei', 'SimSun', ...`
- Traditional Chinese (zh-hant): `'Noto Serif CJK TC', 'Microsoft JhengHei', 'PMingLiU', ...`
- Korean (ko): `'Noto Serif CJK KR', 'Malgun Gothic', 'Batang', ...`
- Generic CJK fallback for unknown East Asian languages

---

## Feature Gaps

### 15. Field Code Resolution Not Implemented

**Severity:** Medium
**Location:** Various field handling in `ConvertToHtmlTransform`

Word documents use field codes for dynamic content. Current behavior:
- Field instructions are ignored
- Only the cached result (text between `separate` and `end`) is rendered

**Problematic scenarios:**
1. **TOC page numbers** - Empty when document was never printed/updated
2. **Cross-references** - May show stale text
3. **PAGE/NUMPAGES fields** - Cannot be resolved
4. **HYPERLINK fields** - Could be converted to `<a>` tags

---

### 16. Pagination Mode Limitations

**Severity:** Low
**Location:** `WmlToHtmlConverterSettings.PaginationMode`

The `PaginationMode.Paginated` setting is CSS-only:
- No actual page breaking logic
- Headers/footers not cloned per-page
- No page number calculation

---

### 17. Section Break Handling

**Severity:** Low
**Location:** Lines 2461-2500

- Section breaks are conflated if formatting is identical
- No visual separation or page-break CSS added
- Headers/footers for different sections not differentiated

---

## Other Issues

### 18. Missing Element Handling

Several Word elements are not handled in `ConvertToHtmlTransform`:

| Element | Purpose | Impact |
|---------|---------|--------|
| `W.softHyphen` | Soft hyphen | Loses word-wrap hints |
| `W.yearLong`, `W.monthLong`, etc. | Date/time fields | No output |
| `W.pgNum` | Page numbers | Cannot resolve |
| `W.separator`, `W.continuationSeparator` | Footnote separators | Preserved as inert normal/continuation story templates in the hidden paginated-footnote registry; the paginator clones the normal story when a note starts and the continuation story on carried-note pages, falling back to typed 2in/full-width rules only when the corresponding story is absent. |

---

### 19. Incomplete Run Properties

**Location:** Lines 2835-2865

Unsupported run properties:
- `em` (emphasis mark)
- `emboss`, `imprint`
- `fitText`
- `outline`, `shadow`
- `w` (character width expansion)

---

### 20. Paragraph Properties Not Handled

**Location:** Lines 2508-2555

Unimplemented paragraph properties:
- `framePr` is partly implemented: floating placement, inline flow and left-edge wrapping are
  covered. Interior wrapping and preceding-line clearance have explicit approximation diagnostics;
  see [Paragraph text frames](docx_converter.md#paragraph-text-frames).
- `keepLines`, `keepNext` (pagination control)
- `mirrorIndents`
- `pageBreakBefore`
- `suppressAutoHyphens`
- `textDirection`
- `widowControl`

---

### 21. Complex Script (BiDi) Handling Incomplete

- RTL marks added but complex script font sizing (`w:szCs`) only used when `languageType == "bidi"`
- No proper handling of mixed LTR/RTL content in tables

---

### 22. Text Content in Shapes/DrawingML

Content inside DrawingML shapes (`a:txBody`, `wps:txbx`) may not be fully extracted:
- Shape text handled differently than regular paragraph text
- Nested text frames in complex drawings may be missed
- No CSS positioning to reflect shape placement

Inline shapes that are not text boxes (`wps:wsp`, `wpg:wgp` groups, `wpc:wpc` canvases) render as
SVG sized to their `wp:extent` (`WmlToHtmlConverter.Shapes.cs`, issue #1270). Preset `rect`,
`roundRect`, `hexagon`, `triangle`, `star5`, `ellipse`, `line` and `straightConnector1` geometry is drawn with its fill and outline,
from `wps:spPr` or the `wps:style` theme references, honouring `rot`/`flipH`/`flipV`. Colours may be
sRGB, theme, system, scRGB or HSL, with luminance, shade, tint and alpha modifiers; a gradient is drawn
as its first stop, a pattern as its foreground, and `a:grpFill` as the enclosing group's fill. A
group's child coordinate space is mapped onto its frame in the geometry itself, not by an SVG
transform, so outlines keep their width as Word and LibreOffice draw them; a rotated shape inside a
non-uniformly scaled group is rotated in the scaled space. This approximation preserves paint and
text, reports a partial drawing, and reaches strict unsupported-content policy in both SVG and
textbox group paths. A root rotation, reflections, half-turns and cancelling nested scales do not
trigger this diagnostic. Coordinates are EMUs
under one root scale, with no viewBox for ordinary stored extents, so a zero-height line still draws.
Positive relative dimensions use a responsive SVG viewport; outlines retain physical width rather
than stretching with that viewport. Relative shape sizes are applied before block measurement so
their text clearance participates in pagination. Hexagons evaluate the preset's `adj` and `vf`
values in the source coordinate space before group scaling. Triangles clamp `adj` to 0–100000
(default 50000); five-point stars clamp `adj` to 0–50000 (default 19098), with `hf=105146` and
`vf=110557` defaults. These presets accept numeric `val` adjustments; unsupported formulas are
reported instead of silently replacing them with defaults.

Custom geometry accepts literal integer `moveTo`, `lnTo`, `quadBezTo`, `cubicBezTo` and `close`
commands, with positive explicit `w`/`h` on every path. Each path maps independently into the
shape frame before the existing flips and rotation; negative coordinates are preserved. Paths
retain source order, normal/disabled fill and enabled/disabled stroke, including intentionally
invisible shapes. An unsupported command, guide coordinate or path dimension rejects the complete
geometry rather than drawing a misleading subset. Custom textboxes preserve their text but report
their unrepresented custom geometry/text region; they cannot certify source clipping. Custom
shapes with theme styles, richer fills, effects, or unrepresented line styles retain a partial
diagnostic even when their outline is drawable.

Compound contours use explicit even/odd fill, calibrated against native LibreOffice output for
both same- and opposite-winding holes. ECMA's path definition does not prescribe a winding rule;
Apache POI uses nonzero winding. This is a native-calibrated rendering policy, not a claim of Word
equivalence. The same-winding discriminator is retained for a future Word reference.

Not drawn: other preset geometry, custom arcs and formula coordinates, preset colours (`a:prstClr`), picture fills, line
arrowheads (`a:headEnd`/`a:tailEnd`), dash patterns, effects and the extra space `wp:effectExtent`
reserves for them, pictures/charts/ink inside a group, and a canvas's own background and outline
(`wpc:bg`, `wpc:whole`). What cannot be drawn keeps its extent and is marked; see
[Unsupported Content Placeholders](./unsupported_content_placeholders.md#inline-drawings).

DrawingML `wpg:wgp` groups containing text boxes project each member in source order
(`WmlToHtmlConverter.DrawingGroups.cs`, #1527). Nested child offsets/extents map to physical
frames without scaling fonts or strokes. Each shape combines its SVG geometry with an independent
HTML textbox; pictures resolve relationships in the original owning part. One outer drawing anchor
positions the group. Rotation/reflection composes through nested groups; text counteracts reflections
to remain readable, and `bodyPr upright` also cancels the accumulated rotation. Linked continuation
frames keep their own body properties. Unsupported geometry remains reported and invalidates source
clipping provenance without deleting its text. Canvas (`wpc:wpc`) text handling is unchanged.

VML groups project their independent shapes and text stories in order (#1482), including nested
groups and picture siblings. Their child coordinate origins and extents map to physical frame
bounds without scaling the text font or outline width. Group `coordsize` defaults to `1000,1000`.
Compatibility selection applies at both the drawing and member boundaries. The textbox host's
independent source inventory makes omitted paragraphs fail PageMap publication instead of
disappearing from the completeness check; see `page_map.md`.

Floating (`wp:anchor`) shapes and groups reuse the SVG renderer (#1346). The paginator resolves their
stored anchor geometry and promotes them into the page. `behindDoc` separates background drawings
from foreground drawings; `relativeHeight` orders each set independently of XML order. Dense CSS
ranks preserve distinct unsigned values without overflowing CSS's signed `z-index`. Each page keeps
an explicit stacking context when standalone export removes its performance-related containment.

Drawing ink and text clearance are separate. Paragraph-relative top/bottom wrapping reserves the
furthest bottom of overlapping drawings, including their vertical offset and bottom distance; no-wrap
drawings keep only their anchor paragraph's normal line. On pages, text in the body goes around every
wrapping drawing (`docx_converter.md`, "Text around floating pictures, shapes and text boxes"). Elsewhere
column-edge square, tight and through wrapping reuse the picture float/contour path. Continuous HTML positions these shapes relative to
their paragraphs. Page/margin bases that continuous HTML cannot resolve, and interior wrapping that
a single float cannot represent, are marked `Other` when unsupported-content metadata is enabled.
A floating group handled by the text-box path reports its unrendered members too. Simple inline VML
rectangles draw their fill, outline and declared dimensions; the default outline is one CSS pixel.
Plain inline VML lines use their endpoint bounds, preserve direction, and add Office's 9pt side
spacing. A sole visible line in a `w:pict` or `w:object` aligns to the paragraph top; mixed content
uses the ordinary inline baseline. Unitless endpoints are pixels; unitless pen widths are EMUs.
Zero-length lines and explicit zero-width pens remain unsupported, as do lines inside groups or
multi-shape carriers. Positioned VML, richer VML content and other unsupported primitives are
reported rather than silently flattened. Fallback labels inherit the document font.

---

### 23. Tracked Changes - Partial Property Support

**Location:** Lines 3003-3054

`DescribeFormatChange` only checks 7 properties:
- Bold, Italic, Underline, Strikethrough, Font size, Font name, Color

Missing: highlight, caps, smallCaps, spacing, position, etc.

---

## Summary of Priority Fixes

### High Priority (Visual/Layout Impact)

1. ~~**Table width calculation** - Fix twips→points conversion accuracy~~ ✅ Done
2. ~~**Borderless table detection** - For signature blocks and layout tables~~ ✅ Done
3. ~~**Theme color resolution** - Colors appear wrong with theme colors~~ ✅ Done
4. ~~**Add `lang` attribute** to `<html>` from document settings~~ ✅ Done

### Medium Priority (Accessibility/Standards)

5. ~~**Add `lang` attributes** to foreign language spans~~ ✅ Done
6. ~~**Add `@page` CSS rule** for print media~~ ✅ Done
7. ~~**CJK font-family fallback** chain~~ ✅ Done
8. ~~**Improve generic font fallback** - unknown fonts need serif/sans-serif fallback~~ ✅ Done

### Low Priority (Polish)

9. **Remove wrapper divs for borders** - Apply border directly to elements
10. **Empty paragraph simplification** - Reduce HTML verbosity
11. **Line-height decimal cleanup** - `115.0%` → `115%`
12. **Render text box content** - Currently lost entirely

---

## Verification Summary

All features marked as ✅ RESOLVED have been verified working via the automated test suite in `Docxodus.Tests/FeatureVerificationTests.cs`. The tests create programmatic Word documents with each feature and verify the HTML output contains the expected elements:

| Test | Feature Verified | Validation |
|------|-----------------|------------|
| FV001 | @page CSS rule | Contains `@page { size: 8.50in 11.00in; ... }` |
| FV002 | Table DXA width | 8640 twips → `width: 432pt` |
| FV003 | Borderless table | `data-borderless="true"` attribute present |
| FV004 | Theme color resolution | `#4472C4` resolved from accent1 |
| FV005 | Theme color disable | Falls back to explicit Val when disabled |
| FV006 | Document language | `<html lang="fr-FR">` from ThemeFontLang |
| FV007 | Language override | Settings.DocumentLanguage overrides document |
| FV008 | Foreign text span | `lang="es"` on Spanish text |
| FV009 | Japanese text span | `lang="ja-JP"` on Japanese text |
| FV010 | Unknown font fallback | `'MyFont', serif` fallback |
| FV011 | Sans font fallback | `'CustomSansFont', sans-serif` fallback |
| FV012 | Courier New fallback | `'Courier New', monospace` fallback |
| FV013 | Japanese CJK fallback | Contains `Noto Serif CJK JP` in font chain |
| FV014 | Chinese CJK fallback | Contains `Noto Serif CJK SC` in font chain |
| FV099 | All features together | Comprehensive test of all features in one document |

---

## Related Documentation

- [Unsupported Content Placeholders](./unsupported_content_placeholders.md) - Visual indicators for math, forms, WMF/EMF images
- [Comment Rendering](./comment_rendering.md) - Margin, inline, and endnote-style comment rendering
