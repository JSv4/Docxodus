import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gzipSync } from 'node:zlib';

// Gzip budgets for the bundles browsers download from the CDN and the hosted demos. Each is the
// measured minified size plus ~15% headroom, so an accidentally unminified build (roughly 1.7x
// larger) or a large new dependency fails here instead of shipping. Raise a budget deliberately,
// in the same change that needs it. export-browser.bundle.js is absent on purpose: it runs inside
// @docxodus/export's pinned Chromium, where download size does not matter.
const budgetsKiB = {
  // Complete margin-comment flow adds 0.65–0.67 KiB over main 784c0335:
  // embed/iife/editor/pagination 144.114/144.177/123.390/40.976 ->
  // 144.779/144.839/124.060/41.630 KiB. Raise only exhausted gates to whole KiB.
  // Continuous-section geometry and page-context float measurement exhaust these three gates.
  // Raise only those budgets to the next whole KiB; the paginator still fits its 41 KiB gate.
  // Page-owned STYLEREF measurement/reflow adds 1.15–1.20 KiB over parent 1f7dc8dd:
  // embed/iife/editor/pagination 141.922/141.928/121.294/38.779 ->
  // 143.116/143.126/122.441/39.978 KiB. Round only these exhausted gates to whole KiB.
  // Authored-clipping proofs add 1.12–1.18 KiB on main a6996d45:
  // embed/iife/editor/pagination 140.630/140.659/119.954/37.468 ->
  // 141.770/141.777/121.128/38.611 KiB. Round only exhausted gates up to whole KiB.
  // Linked-story flow with frame bounds and keep checks adds 1.02–1.07 KiB on main c84cf2ad:
  // embed/iife/editor/pagination 139.258/139.293/118.623/36.097 ->
  // 140.328/140.359/119.646/37.161 KiB. Raise only these exhausted gates by 1 KiB.
  // The balloon appendix (balloonOverflow) adds about 1.5 KiB to every bundle that carries the
  // paginator. Embed/iife/editor/pagination measured 133.3/133.4/112.8/31.8 KiB before it and
  // 135.0/135.1/114.5/33.4 KiB with it; each budget rose by 2 KiB.
  // Body-table fitting on current main measures 137.128/137.164 KiB; retain a 138 KiB gate.
  // Zero-font source coverage brings the ESM bundle just above 138 KiB.
  // Whole inline-layout continuation adds 0.25 KiB (138.947 -> 139.196 on main).
  // Authored textbox ink verification adds 410/416/432 bytes to embed/IIFE/pagination
  // (145.345/145.401/42.213 KiB). Raise only these exhausted gates by 0.5 KiB.
  // Shared inline-frame flow/exclusions add about 1.55 KiB on main 97c304f7:
  // embed/IIFE/editor/pagination 146.882/146.966/126.173/43.767 KiB.
  // Raise only the four exhausted gates; the other bundles are unchanged.
  // Recursive endnote-comment splitting adds 0.4–0.5 KiB over 647aee2d:
  // embed/IIFE/editor/pagination 147.3/147.4/126.6/44.2 KiB. Raise these gates by 0.5 KiB.
  // Frame line intervals add 1.72–1.79 KiB over bf76d0da:
  // embed/IIFE/editor/pagination 149.133/149.151/128.362/45.982 KiB.
  // Round only the four exhausted gates up to the next 0.5 KiB.
  // Fixed-anchor frame clearance adds about 0.45 KiB over e3864e55.
  // Raise only the four exhausted gates by 0.5 KiB.
  // Tracked-paragraph fragmentation with leading drawings adds less than 0.4 KiB over 10531183.
  // Round only the three exhausted gates up by 0.5 KiB; pagination remains below 47 KiB.
  // Shared column fragmentation adds 531–565 gzip bytes over 563a4c37.
  // Round the four exhausted paginator-carrying gates up to the next 0.5 KiB.
  // Split-paragraph editor repaint/focus handling adds 194–195 gzip bytes.
  // Round only the two exhausted embed gates up to the next 0.5 KiB.
  // Authored-table clipping diagnostics add 583–615 gzip bytes over dc973c45.
  // Round only the four exhausted paginator-carrying gates to the next 0.5 KiB.
  // Authored-paper coordinates atop oversized keeps add 157 editor / 143 pagination bytes
  // over 3a958cc5: 134179 / 49703 bytes, exceeding the gates by 35 / 39 bytes.
  // Add 0.1 KiB only to those two exhausted gates; retain both embed budgets.
  // Whole-equation fragmentation and its layout guards measure 155718/155750/134411/49939
  // gzip bytes (embed/IIFE/editor/pagination). Raise only exhausted gates to the next 0.1 KiB.
  // Resizing page-offset proofs measure 155976/156009/134666/50174 bytes. Raise these
  // exhausted gates; leave roughly 0.1 KiB above the paginator's 48.998 KiB result.
  // Single-line grid slots measure 156378/156432/135049/50561 gzip bytes.
  // Raise only these four exhausted gates to the next 0.1 KiB.
  // Group-member placement proof measures 156790/156839/135472/51015 gzip bytes.
  // Round only the four exhausted gates up to the next 0.1 KiB.
  // Floating-paragraph admission measures 156920/156958/135611 gzip bytes
  // for embed/IIFE/editor. Round only these exhausted gates up to the next 0.1 KiB.
  // Natural minimum-line recovery adds 255–275 gzip bytes over a376a611.
  // Round only the four exhausted gates to the next 0.1 KiB.
  // Fragment-owned picture exclusions and collision checks measure 157968/157997/136673/52145
  // gzip bytes. Round only these four exhausted gates to the next 0.1 KiB.
  // Uniform cell/list minimum recovery adds 92–105 gzip bytes over d6579170:
  // 158062/158089/136778/52244 bytes. Round these exhausted gates to the next 0.1 KiB.
  // Plain story minimum recovery and shared natural paint add 76–85 gzip bytes over 7c0a32b1:
  // 158154/158178/136878/52335 bytes. Raise the four exhausted gates by 0.1 KiB.
  // Attached footnote preparation measures 158251/158277/136980/52429 gzip bytes.
  // Round only these four exhausted gates to the next 0.1 KiB.
  // Validated manual-width atoms measure 158815/158851/137562/52995 gzip bytes.
  // Raise only these four exhausted gates; the fitter itself stays export-only.
  // Small uniform minima add 79–82 gzip bytes: 158896/158935/137642/53075.
  // Round only the three exhausted gates to the next 0.1 KiB.
  // Shared mixed-line metrics add 2824–2877 gzip bytes over a9e18754:
  // embed/IIFE/editor/pagination 161748/161812/140503/55899 bytes.
  // Round only these four exhausted gates to the next 0.1 KiB.
  // Word-confirmed minimum baseline placement adds 90–108 gzip bytes:
  // embed/IIFE/editor/pagination 161840/161902/140611/55989 bytes.
  // Round only these exhausted gates to the next 0.1 KiB.
  // Shared declared font stacks in balloons/appendices add 61/50 gzip bytes here and
  // in pagination (161934/56039 bytes). Raise only these exhausted gates by 0.1 KiB.
  // Per-line marker, break and alignment metrics (#1565) measure 158.5/158.5/137.7/55.0 KiB
  // for embed/IIFE/editor/pagination on CI. Round only these exhausted gates to the next 0.1 KiB.
  // The last line's text-height fit (#1571) measures 162561/162632/141268/56624 gzip bytes
  // for embed/IIFE/editor/pagination. Round only these exhausted gates to the next 0.1 KiB.
  // The empty section mark's page-break placement (#1572) measures 162610/162688/141324/56676.
  // Embed keeps one byte and editor/pagination are over; round these three to the next 0.1 KiB.
  // Mapped symbol markers' ascent boxes and break-offset spans (#1567, #1565) measure
  // 162690/162780/141404/56766 gzip bytes. Round only these exhausted gates to the next 0.1 KiB.
  // Condensed justified lines (#1550) measure 162717/162811/141440/56806 gzip bytes.
  // Embed and editor are over; round only these two to the next 0.1 KiB.
  // The balloon setting and markup-sheet geometry (#1552, #1559, #1577), minimum-height and aligned
  // tall-row splitting and linked text-box overflow (#1558) and section-grid line heights (#1551),
  // merged together, measure 163388/163455/142035/57417 gzip bytes for embed/IIFE/editor/pagination.
  // Round only these four exhausted gates to the next 0.1 KiB.
  // The at-least minimum kept for unmeasured grid lines (#1551) adds 23 gzip bytes (163418 ->
  // 163441), 11 over this gate. Round only this exhausted gate to the next 0.1 KiB.
  // Grid lines for mixed runs and centred grid text (#1551) add 358–387 gzip bytes over cbe989a3:
  // embed/IIFE/editor/pagination 163892/163950/142574/57936. Round these four gates to the next 0.1 KiB.
  // Outer spacing on a bordered paragraph's box (#1677: the paginator's page-top rule and the
  // editor's re-render of a box whose paragraph format changes) adds 83–92 gzip bytes over
  // 1aab1f44: embed/IIFE/editor/pagination 164010/164062/142683/57988. Round the three exhausted
  // gates (embed, IIFE, editor) to the next 0.1 KiB; pagination still fits.
  // Splitting a border box before its kept last paragraphs, and dropping padding that stands for
  // paragraph spacing at a break inside a box (#1692), add 92-111 gzip bytes to the four
  // paginator-carrying bundles over 80ded70a, which exhausts all four gates. CI reports 160.3 KiB
  // for both embed bundles, the ESM one about 40 bytes under the IIFE one and so within a few
  // bytes of 160.3: give both 160.4, and raise the other two by 0.1 KiB.
  // Admitting content that only the paper hides (#1733, #1734) adds 182-201 gzip bytes over
  // a8b1d6ce: embed/IIFE/editor/pagination 164384/164425/143043/58344. Round these four
  // exhausted gates to the next 0.1 KiB.
  // The MathML vocabulary (#1705), the paper rule above (#1733, #1734) and a citing paragraph's
  // leading beside its notes (#1738) each fit these gates on their own branch; merged together,
  // main 6fccf0e9 measures embed/IIFE/editor/pagination 164440/164500/143093/58401. Embed still
  // fits by 14 bytes; round only the three exhausted gates (IIFE, editor, pagination) to the next
  // 0.1 KiB.
  // Mode 15's leading above a note band (#1751) adds 74-82 gzip bytes over 0af51ef5:
  // embed/IIFE/editor/pagination 164517/164575/143168/58484. Round the four exhausted gates to the
  // next 0.1 KiB.
  // Reading a selection's format at its first character (#1776) adds 115-125 gzip bytes over
  // 4d94dc32: embed/IIFE/editor 164642/164692/143283, over these three gates by 85/33/26
  // bytes. Round only them up by 0.1 KiB; pagination is unchanged.
  // #1773 and #1776 together add 148 gzip bytes to embed over 4d94dc32 (164517 -> 164665),
  // 6 over 160.8 KiB: 0.1 KiB more.
  // Selecting across paragraphs and typing over the selection (#1789: Shift+click, Shift+arrows,
  // Ctrl+A, and one-edit typing, Enter, Backspace, cut and paste over it) adds 2286-2329 gzip bytes
  // over 62df9cdd: embed/IIFE/editor 164710/164764/143303 -> 167039/167086/145589. Raise only
  // these three exhausted gates, to the next 0.1 KiB with at least 0.05 KiB to spare; pagination
  // is unchanged.
  // The Tab key typing a tab (a w:tab) adds 214-227 gzip bytes over main with #1789: embed/IIFE/editor
  // 167039/167086/145589 -> 167253/167313/145808. Raise only these three gates, to the next 0.1 KiB
  // with at least 0.05 KiB to spare; pagination is unchanged.
  // Backspace and Delete joining paragraphs in a table cell (and Delete at a paragraph's end), and
  // leaving a picture beside the caret to the browser, add 229-253 gzip bytes over main with the Tab
  // key: embed/IIFE/editor 167253/167313/145808 -> 167506/167542/146050. Raise only these three gates,
  // to the next 0.1 KiB with at least 0.05 KiB to spare; pagination is unchanged.
  // Tab stops (GetTabStops, SetTabStops and SetDefaultTabStop on the session) add 57-61 gzip bytes over main 48b47abc:
  // embed/IIFE 167514/167559 -> 167571/167620 locally, and CI measures a few bytes more. Raise only
  // these two gates by 0.1 KiB; editor and pagination are unchanged.
  // The outline (ListOutline and MoveBlockRange on the session) adds 56-59 gzip bytes over that:
  // embed/IIFE 167571/167620 -> 167627/167679, which leaves too little under 163.8. Raise the same
  // two gates by another 0.1 KiB; editor and pagination are unchanged.
  // Laying out a document the ribbon opens in page view inside the page, with the live document's
  // stylesheets switched off and the scroll offsets kept meanwhile (#1868), on top of #1861-#1869,
  // measures 164.064/164.102/142.946/57.258 KiB for embed/IIFE/editor/pagination. Raise the four
  // exhausted gates, to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Field atoms in the editor (#1875): a click on a link inside one goes nowhere, a field pasted is the
  // clipboard's plain text, typing over one commits as an insertion and then a deletion that follows the
  // insertion, typing beside one stays beside it, an atom an edit took out goes whole (the editor keeps each
  // atom's element to tell), and a cut across blocks writes each field's shown text without the caret's
  // placeholder break. On top of #1868 that measures 164.794/164.830/143.672 KiB for embed/IIFE/editor; raise
  // the gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Telling an atom an edit left from one it took out by what the atom is, not by its element (#1887), and
  // typing in a paragraph that shows only fields (a field inside a rendered deletion, the placeholder space),
  // add 251/247/225 gzip bytes over main e2450e01: embed/IIFE/editor 164.800/164.834/143.679 ->
  // 165.045/165.075/143.898 KiB. Raise the three gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Guarding a link in a field from the block instead of from each link (#1887) adds 10 gzip bytes to each:
  // 165.055/165.085/143.915 KiB. That leaves the ESM embed bundle 0.045 KiB under 165.1: raise only that gate, by 0.1 KiB.
  // Keeping the placeholder space a commit leaves out of the session's text out of the block too, so Enter splits at the
  // session's offset (#1887), adds 78/82/84 gzip bytes to embed/IIFE/editor over the previous commit:
  // 165.148/165.183/144.010 KiB. Raise only the exhausted gates, IIFE and editor, to the next 0.1 KiB with at least
  // 0.05 KiB to spare; the ESM embed bundle keeps 0.052 KiB under its gate.
  // Committing a block's edit as one span per part between the field atoms it left, and keeping a selection that holds
  // an atom from being dragged (#1886), add 587/629/601 gzip bytes to embed/IIFE/editor over main a0e37584:
  // 165.148/165.183/144.010 -> 165.722/165.797/144.597 KiB. Raise the three gates to the next 0.1 KiB with at least
  // 0.05 KiB to spare.
  // Backspace or Delete beside a field atom taking that atom only, a click inside one putting the caret beside it, and
  // an edit or IME composition over a selection holding one, or over the edge of a link built around one, made by
  // script (#1886) add 823/797/876 gzip bytes over that: 166.525/166.575/145.452 KiB. Raise the three gates to the next
  // 0.1 KiB with at least 0.05 KiB to spare.
  // The review of those on main (#1886): the caret kept where a removed atom was, an IME composition cancelled over one
  // putting it back, emoji kept whole in a commit, and a refused part reported after the rest is undone, add about
  // 330/330/340 gzip bytes: 166.847/166.897/145.784 KiB. Raised the same way.
  // A paragraph that shows only fields holding the caret's placeholder break instead of a placeholder space (#1886) adds
  // 68/72/82 gzip bytes over that: 166.913/166.969/145.864 KiB. Raise the three gates by the same rule.
  // A link around an atom taken as its box only when it holds nothing else, and a note citation keeping Backspace off an
  // atom (#1886, the review of #1902 on main), bring them to 166.963/167.019/145.896 KiB: this gate by the same rule.
  // Copy and cut written by the editor (a line per paragraph, list numbers, formatting in the style, no hidden text) and
  // edits refused in a paragraph wholly in a field's code (#1886) add 465/465/454 gzip bytes over that:
  // 167.417/167.473/146.340 KiB. Raise the three gates by the same rule.
  // Their review on main (#1886): copied text read from the page (no hidden text, a symbol's glyph, capitals as shown in
  // the run's language, no number for a list item the selection only touches), a heading's STYLEREF text kept out of the
  // HTML, and a selection reaching a paragraph the editor does not edit left to the browser, bring them to
  // 167.758/167.789/146.636 KiB.
  // Clearing render signatures of an edited block and its signed ancestors, so undo repaints a table cell or
  // note (#1893), adds about 133/153/122 gzip bytes over that: 167.888/167.938/146.755 KiB for embed/IIFE/editor. Raise the
  // three gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Undo and Redo committing the focused paragraph's pending typing first, every swap of a block alone dropping its
  // container's signature, and the caret and ribbon found again after a repaint (#1893, its review) add about
  // 282/293/305 gzip bytes: 168.163/168.224/147.053 KiB. Raised the same way.
  // A picture removed with Backspace or Delete saved to the document, the removal checked against what the paragraph
  // then shows, and text typed beside a picture kept with it (#1906), with its four review rounds (pictures told apart
  // by size and look-alikes refused unless all go, page view's floating pictures, pictures kept from a drag, a split
  // paragraph's head compared with the pictures on its later pages), add 1121/1139/1107 gzip bytes over main 9373dd27:
  // 169.258/169.336/148.134 KiB, and its fifth (a paragraph whose floating picture the page view placed on the page
  // redrawn with the page) adds 22/24/21: 169.279/169.359/148.154 KiB, and its sixth (a link holding a picture kept from
  // a drag) 16/10/8: 169.295/169.369/148.162 KiB, and its seventh (a picture removal refused where the session bridge
  // cannot undo a step, a find-bar replacement keeping its focus through a page redraw) 78/76/77: 169.371/169.443/148.237
  // KiB, and its eighth (typing in another paragraph saved before a page redraw, replaceAll finding its matches again
  // after one) 87/87/85: 169.456/169.528/148.320 KiB. Raised the same way.
  // The editor's field follow-ups (#1898: the side of a picture or an empty field told to the session, Shift+Enter's
  // caret break, a typed space after a field, hidden text kept off the page in every block) add 626/628/635 gzip
  // bytes: 170.067/170.142/148.940 KiB. Raised the same way. Its review round (each editor's field texts let go when it
  // closes, fields kept when the ribbon moves a document it opens into its surface) adds 105/102/83: 170.170/170.241/
  // 149.021 KiB. Raised the same way. Its next review round (a picture between two texts of one run, the side of two
  // pictures a space apart told by the one the typed text touches, a pasted U+00A0 noted from `beforeinput`) adds
  // 35/38/46: 170.205/170.279/149.066 KiB, which embed still fits with 0.09 KiB to spare; IIFE and editor are raised the
  // same way. Its fourth (each entered U+00A0 recorded where it sits, not per paragraph; fields kept off the page in the
  // task that shows them and when the editor closes) adds 391/388/408: 170.587/170.658/149.465 KiB. Raised the same way.
  // A link built from a merged address edited in place (#1899: its hidden code markers kept through any edit that takes
  // them, Backspace, Delete and Enter acting past them, a selection across paragraphs replaced around them or taking the
  // field whole, an IME composition beside them) adds 831/828/821 gzip bytes over #1898's review rounds:
  // 171.398/171.467/150.267 KiB. Raised the same way. Its review round (a link split around a note citation read as
  // all of its pieces, a marker Chromium copied counted once, the address the session kept put back after a commit that
  // renders nothing again) adds 438/411/402: 171.826/171.868/150.660 KiB. Raised the same way. Its second (code markers
  // kept as each edit's input is read, an address the session kept put back where it rebuilds the session's text,
  // markers outside any link recorded, a join across paragraphs read from the session, such an edit committed as a
  // command's is, a marker copy kept by the link that took it) adds 460/467/455: 172.275/172.324/151.104 KiB. Raised
  // the same way. Its third (the addresses of one edit put back together, a marker copy keeping the original's place in
  // their order, the caret put back before the host's onEdit) adds 138/126/130: 172.410/172.447/151.231 KiB. Raised the
  // same way. Merging #1922, which it is stacked on, adds 13/-1/26: 172.423/172.446/151.257 KiB; embed and IIFE still
  // fit with 0.05 KiB to spare, and the editor is raised to the next 0.1 KiB that leaves that much. Its fourth (bare
  // markers kept together and apart from another link's across a citation, markers settled as a composition ends, a
  // cancelled composition's cut link joined again) adds 330/337/341: 172.745/172.775/151.590 KiB. Raised the same way.
  // Its fifth (a page-break mark before a field's end in a shared run, the addresses an edit took put back exactly
  // however alike they are) adds 213/200/202: 172.953/172.971/151.787 KiB. Raised the same way. Its follow-up (the
  // addresses put back by reading the session's render of the block, Enter not stepping over a citation, a link with no
  // target owning its markers, a cancelled composition's selection put back, Backspace or Delete beside a note citation
  // doing nothing, a note paragraph the page splits read only up to the next page, an item the page cannot give the
  // addresses back to shown again from the session) measures 173.338/173.329/152.109 KiB: each is set to the next 0.1
  // KiB that leaves 0.05 KiB to spare. Its next review round (a header's or footer's paragraph found again in its band, the
  // part of a paragraph the page view splits where the page ends marked by the paginator as split, a stopped replacement
  // across paragraphs keeping its edit and naming its paragraph, Backspace and Delete beside a note citation not acting
  // past it, nor stepping over a shown deletion past it) adds 215/214/207 gzip bytes: 173.548/173.538/152.312 KiB. Raised
  // the same way; pagination still fits. Reading the links of a block the page no longer holds as the block's, and a
  // format across blocks finding a block again by its anchor, bring them to 173.568/173.559/152.332 KiB, so embed and
  // IIFE, left 0.032 and 0.041 KiB, go up.
  // Shift+Enter before content that holds no caret saving one break, a direction mark holding the caret (put back after a
  // deletion that empties its line), the arrow keys, Backspace and Delete beside it, and a lone break in a paragraph that
  // was empty (#1912, #1914) add 866/848/863 gzip bytes over main 206c73bf: 173.799/173.799/152.630 KiB. Raised the same
  // way.
  // A list item redrawn after an edit while tracked changes are shown (#1916) adds 3/3/3 gzip bytes over that:
  // 173.802/173.802/152.633 KiB, which all three still fit.
  // A paste's bold, italic, links and pictures given to the session when the paragraph commits, and the pictures it
  // cannot insert taken out as it lands, and the refusals of a commit reported once it is finished (#1911), add
  // 2009/2052/2075 gzip bytes over that: 175.764/175.806/154.659 KiB. Raised the same way.
  // The caret-holding mark left out of a copy or a cut, list items redrawn as a link's code markers settle, and a
  // paragraph that looks empty but holds a link of the document's committed beside the link, and a no-break space read
  // as itself where text follows it (#1933) add 399/384/377 gzip bytes over that: 176.153/176.181/155.027 KiB. Raised
  // the same way.
  // The #1915 follow-up (#1923, above), merged with these, adds 637/638/601 gzip bytes over that: 176.775/176.804/155.614
  // KiB. Raised the same way; pagination still fits.
  // A paragraph's leading spaces counted as its text (#1925) and the caret put back on the side of a tracked deletion it
  // was on after Enter (#1926) add 295/295/287 gzip bytes over that: 177.063/177.092/155.895 KiB. Raised the same way.
  // The caret kept after a format with a collapsed caret, on its side of a picture and after the spaces a paragraph
  // ends with (#1927), adds 195/179/187 gzip bytes over that: 177.254/177.267/156.077 KiB. Raised the same way.
  // Tab before content that holds no caret, the breaks at the end of an empty paragraph's text, ArrowUp/ArrowDown between
  // paragraphs and a click on a list item's number (#1928) add 702/724/726 gzip bytes over that: 177.939/177.974/156.786
  // KiB. Raised the same way.
  // A list item drawn again after it lost a note citation (#1924) adds 53/35/44 gzip bytes over that:
  // 177.991/178.008/156.829 KiB. IIFE and the editor still hold with 0.05 KiB to spare; this gate is raised the same
  // way.
  // A review of the late changes to #1927 and #1928 (a leading picture's side after a format, the caret's line in a
  // field over two lines, only split paragraphs with text kept from ArrowUp/Down) adds 154/123/152 gzip bytes over that:
  // 178.142/178.128/156.978 KiB. Raised the same way.
  // A block drawn again when a command commits typing that took a note citation, and lists numbered without a styles
  // part (#1940), add 94/69/87 gzip bytes over that: 178.233/178.195/157.063 KiB. All three gates are raised the same
  // way.
  // A tracked list item's number found inside its revision chrome (#1940) adds 30/34/37 gzip bytes over that:
  // 178.263/178.229/157.099 KiB. This gate is raised the same way; the IIFE's and the editor's still hold.
  // A review of that fix (a stale match refused, a replacement in a header opened in place made before the page is drawn
  // again and replaceAll's made there first, the caret put back by the body's own block index) adds 155/154/145 gzip bytes
  // over that: 178.414/178.379/157.240 KiB. All three gates are raised the same way.
  // Keeping a replacement selected when the page is drawn again after it (#1940) adds 22/26/29 gzip bytes over that:
  // 178.436/178.404/157.269 KiB. Only the editor's gate is raised, the same way; the embed's and the IIFE's still hold.
  // Leaving the focus where the host moved it when that replacement is selected again (#1940) adds 35/33/36 gzip bytes
  // over that: 178.470/178.437/157.304 KiB. Only this gate is raised, the same way; the IIFE's and the editor's still hold.
  // The caret kept on its side of content that holds no caret (a tracked deletion, a note citation) and End past a tab
  // (#1940) add 249/280/273 gzip bytes over that: 178.713/178.710/157.570 KiB. Raised the same way.
  // Arrow navigation, caret restoration on undo and a drag handle clear of tracked and plain list
  // markers (#1940) bring embed/IIFE/editor to 179.306/179.304/158.195 KiB. Round up to the next
  // 0.1 KiB with at least 0.05 KiB to spare.
  // Placeholder spaces and pasted picture removal (#1940) bring embed/IIFE/editor to 179.833/179.812/158.705 KiB
  // on top of the caret changes. Keep at least 0.05 KiB free in each.
  // Tracked list numbers, split position, text boxes and empty paragraphs (#1961).
  // Measured 180.479/180.478/159.387 KiB for embed/IIFE/editor.
  // A citation kept in place beside a replaced selection (#1958) adds 53/64/65 gzip bytes over that: 180.530/180.540/
  // 159.448 KiB. Round these three up to the next 0.1 KiB.
  // Tall merged cells cut inside nested tables, and blocks without a position reported instead of refused, bring
  // embed/iife/editor/pagination to 185114/185140/163546/58895 gzip bytes. Round the four exhausted gates up to
  // the next 0.1 KiB.
  // Drawing page borders adds 787/765/780/785 gzip bytes to embed/IIFE/editor/pagination,
  // now 185921/185917/164302/59666. Raise the four gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Placing floating tables and the text around them adds 1555/1619/1600/1543 gzip bytes to embed/IIFE/editor/pagination,
  // now 187476/187536/165902/61209. Raise the four gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Putting text on its tab stops from the browser's own text widths (tab-stops.ts) adds 3074/3034/3057/3019 gzip bytes to embed/IIFE/editor/pagination,
  // now 190550/190570/168959/64228. Raise the four gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Laying text out around floating pictures, shapes and text boxes adds 4369/4413/4376/4249 gzip bytes to embed/IIFE/editor/pagination,
  // now 194919/194983/173335/68477. Raise the four gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Placing floating tables by the margins of the page they stand on, and keeping wrapped text in place while text before
  // it is typed, adds 180/162/126/147 gzip bytes to embed/IIFE/editor/pagination, now 195099/195145/173461/68624.
  // Raise the four gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Enter over text selected within a paragraph deletes it first: 377/411/361 gzip bytes in embed/IIFE/editor, now
  // 195476/195556/173822. Raise the three gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Which of two equal words was deleted: 319/336/338 gzip bytes in embed/IIFE/editor, now 195795/195892/174160. Raise the
  // three gates to the next 0.1 KiB with at least 0.05 KiB to spare.
  'embed.bundle.js': 191.3,
  // Floating-picture height measurement brings this bundle just above 138 KiB.
  // The same whole-box continuation moves IIFE from 138.989 to 139.234 KiB.
  // The appended bullet-normalization option adds 29 gzip bytes (161996 -> 162025).
  // Only IIFE exhausts its gate; increase it by 0.1 KiB.
  // At-least grid lines above the pitch and tracked-change wrappers in the line passes (#1551) add
  // 82/98/97 gzip bytes to IIFE/editor/pagination (163592/142187/57566). Embed (163524) still fits;
  // round only these three exhausted gates to the next 0.1 KiB.
  // The paginator's list of converter MathML elements for whole inline equations (#1705), written as
  // one regular expression, adds about 45 gzip bytes to each paginator-carrying bundle. CI put the
  // editor bundle over its gate and IIFE and pagination at theirs (160.4/139.5/56.8 KiB rounded);
  // raise those three by 0.1 KiB. Embed (160.3) still fits.
  // #1776 (above): 0.1 KiB.
  // #1790 on top of #1773 and #1776 adds 187 gzip bytes over 4d94dc32 (164575 -> 164762),
  // at this 160.9 KiB gate: 0.1 KiB more.
  // #1789 (above).
  // Tab types a tab (above).
  // Paragraph joins in cells (above).
  // Tab stops (above).
  // The outline (above).
  // Scroll offsets after re-pagination (#1863): see the editor budget.
  // Opening in page view (#1868, above).
  // Field atoms in the editor (#1875, above).
  // Atoms told by what they are, and typing in a paragraph that shows only fields (#1887, above).
  // Enter after the placeholder space of a paragraph that shows only fields (#1887, above).
  // Committing an edit part by part between field atoms (#1886, above).
  // Keys, clicks and IME beside field atoms (#1886, above), and their review on main.
  // The caret's placeholder break in a paragraph that shows only fields (#1886, above).
  // Copy and cut written by the editor, and edits refused in field-code paragraphs (#1886, above).
  // Undo repaints a table cell or note (#1893, above).
  // A picture removed with Backspace or Delete saved to the document (#1906, above).
  // The editor's field follow-ups (#1898, above), and their review rounds.
  // A link built from a merged address edited in place (#1899, above).
  // Shift+Enter before content that holds no caret (#1912, #1914, above).
  // A list item redrawn with its tracked changes (#1916, above).
  // A paste's formatting, links and pictures kept (#1911, above).
  // Link addresses put back from the session's render, and the keys stopped at a note citation (#1915 follow-up, above).
  // Leading spaces as text, and the caret beside a deletion after Enter (#1925, #1926, above).
  // The caret after a format (#1927, above).
  // The typing and caret follow-ups (#1928, above).
  // The review of the late changes to #1927 and #1928 (above).
  // A block drawn again when a command commits typing that took a note citation (#1940, above).
  // A tracked list item's number found inside its revision chrome (#1940, above).
  // The review of the block drawn again for a lost citation (#1940, above).
  // The caret beside content that holds no caret, and End past a tab (#1940, above).
  // Caret and drag handle fixes (#1940, above).
  // Placeholder and authored spaces (#1940, above).
  // A citation kept in place beside a replaced selection (#1958, above).
  // Tall merged cells cut inside nested tables: see the embed budget.
  // Page borders (above).
  // Floating tables (above).
  // Tab stops (above).
  // Text around floating objects (above).
  // Floating tables on facing pages (above).
  // Enter over a selection (above).
  // Which of two equal words was deleted (above).
  'embed.iife.js': 191.4,
  // Oversized merged-grid recovery adds 0.39 KiB (117.832 -> 118.220 on current main).
  // #1776 (above): 0.1 KiB.
  // #1789 (above).
  // Tab types a tab (above).
  // Paragraph joins in cells (above).
  // Putting scroll offsets back after re-pagination (#1863), on top of #1861 and #1862, measures
  // 163.880/163.908/142.757/57.249 KiB for embed/IIFE/editor/pagination. Embed still fits by 20 bytes;
  // raise only the three exhausted gates, to the next 0.1 KiB with at least 0.05 KiB to spare.
  // Field atoms in the editor (#1875): see the embed budget.
  // Atoms told by what they are, and typing in a paragraph that shows only fields (#1887): see the embed budget.
  // Enter after the placeholder space of a paragraph that shows only fields (#1887, above).
  // Committing an edit part by part between field atoms (#1886): see the embed budget.
  // Keys, clicks and IME beside field atoms (#1886), and their review on main: see the embed budget.
  // The caret's placeholder break in a paragraph that shows only fields (#1886): see the embed budget.
  // Copy and cut written by the editor, and edits refused in field-code paragraphs (#1886): see the embed budget.
  // Undo repaints a table cell or note (#1893): see the embed budget.
  // A picture removed with Backspace or Delete saved to the document (#1906): see the embed budget.
  // The editor's field follow-ups (#1898), and their review rounds: see the embed budget.
  // A link built from a merged address edited in place (#1899): see the embed budget.
  // Shift+Enter before content that holds no caret (#1912, #1914): see the embed budget.
  // A list item redrawn with its tracked changes (#1916): see the embed budget.
  // A paste's formatting, links and pictures kept (#1911): see the embed budget.
  // Link addresses put back from the session's render, and the keys stopped at a note citation (#1915 follow-up): see the embed budget.
  // Leading spaces as text, and the caret beside a deletion after Enter (#1925, #1926): see the embed budget.
  // The caret after a format (#1927): see the embed budget.
  // The typing and caret follow-ups (#1928): see the embed budget.
  // The review of the late changes to #1927 and #1928: see the embed budget.
  // A block drawn again when a command commits typing that took a note citation (#1940): see the embed budget.
  // A tracked list item's number found inside its revision chrome (#1940): see the embed budget.
  // The review of the block drawn again for a lost citation (#1940): see the embed budget.
  // A replacement kept selected when the page is drawn again after it (#1940): see the embed budget.
  // The caret beside content that holds no caret, and End past a tab (#1940): see the embed budget.
  // Caret and drag handle fixes (#1940, above).
  // Placeholder and authored spaces (#1940, above).
  // A citation kept in place beside a replaced selection (#1958, above).
  // Tall merged cells cut inside nested tables: see the embed budget.
  // Page borders (above).
  // Floating tables (above).
  // Tab stops (above).
  // Text around floating objects (above).
  // Floating tables on facing pages (above).
  // Enter over a selection (above).
  // Which of two equal words was deleted (above).
  'editor.bundle.js': 170.2,
  // Whole inline-image continuation adds about 0.25 KiB to the shared paginator.
  // Oversized floating-picture fitting adds 0.20 KiB here (34.902 -> 35.105).
  // Whole inline-layout continuation adds 0.24 KiB (35.801 -> 36.038 on main).
  // Independent textbox source inventories add 45 compressed bytes (39.978 -> 40.021 KiB).
  // Export-only table layout stays out of this bundle; its fragment callback brings the shared
  // paginator to 47,629 bytes (46.513 KiB), 13 bytes over the old gate. Round only this gate up.
  // Page-remainder table splitting and its keep guards add 203 gzip bytes over 9dd93836.
  // Round only this exhausted gate up by 0.5 KiB (CI measures 47.1 KiB).
  // Collapsing running-story paragraph spacing in one block adds 59 bytes (57,388 -> 57,447 on
  // current main), one byte over the old gate; round it up by 0.1 KiB.
  // Grid lines split by w:br and mixed multiples below one on a grid (#1551) add 20–29 gzip bytes
  // over 0dfb5eae: embed/IIFE/editor/pagination 163921/163970/142600/57960. Only this gate is
  // exhausted (by 2 bytes); round it to the next 0.1 KiB.
  // Scroll offsets after re-pagination (#1863): see the editor budget.
  // Opening in page view (#1868, above).
  // Tall merged cells cut inside nested tables: see the embed budget.
  // Page borders (above).
  // Floating tables (above).
  // Tab stops (above).
  // Text around floating objects (above).
  // Floating tables on facing pages (above).
  'pagination.bundle.js': 67.1,
  'session.bundle.js': 9,
  'docxodus.worker.js': 6,
  'worker-proxy.bundle.js': 4,
};

const dist = join(dirname(dirname(fileURLToPath(import.meta.url))), 'dist');
const failures = [];
for (const [file, budget] of Object.entries(budgetsKiB)) {
  const kib = gzipSync(readFileSync(join(dist, file)), { level: 9 }).length / 1024;
  const line = `${file.padEnd(24)} ${kib.toFixed(1).padStart(6)} KiB gzip (budget ${budget} KiB)`;
  console.log(line);
  if (kib > budget) failures.push(line);
}
if (failures.length > 0) {
  console.error(`\nBundle size budget exceeded:\n${failures.join('\n')}`);
  process.exit(1);
}
