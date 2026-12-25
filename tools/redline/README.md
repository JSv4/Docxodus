# Redline

A command-line tool for comparing Word documents and generating redlines with tracked changes.

## Installation

### As a .NET Global Tool

```bash
dotnet tool install --global Redline
```

## Usage

```bash
redline <original.docx> <modified.docx> <output.docx> [--author=<name>]
```

### Arguments

| Argument | Description |
|----------|-------------|
| `original.docx` | Path to the original document |
| `modified.docx` | Path to the modified document |
| `output.docx` | Path for the output redline document |

### Options

| Option | Description |
|--------|-------------|
| `--author=<name>` | Author name for tracked changes (default: "Redline") |
| `--minimum-anchor-word-count=<n>` | How many words a paragraph needs before the comparison uses it to line the two documents up (default: 0). Use 2 for documents whose entries each start with a one-word number label on its own line; see the example below. |
| `--preserve-input-revisions` | Keep tracked changes the inputs already carry, under their own authors; see [Documents that already carry tracked changes](#documents-that-already-carry-tracked-changes). |
| `--revised-formatting` | Take the formatting a redline cannot track (document defaults, theme and table styles) from the modified document, so the redline and its accepted view look like it. Rejecting then restores the original's text and tracked formatting, but not that formatting. By default it comes from the original. |
| `-h, --help` | Show help message |
| `-v, --version` | Show version information |

## Examples

Basic comparison:
```bash
redline contract-v1.docx contract-v2.docx redline.docx
```

With custom author tag:
```bash
redline draft.docx final.docx changes.docx --author="Legal Review"
```

Numbered entries. Some documents put a short label on its own line before each entry: "P1", then the
entry's text, then "P2", and so on. Adding or removing an entry changes every later label, and the
comparison can then report the entries' unchanged text as moved. Requiring two words before a paragraph
is used to line the documents up makes it match the entries by their text instead, so each label just
shows its number changing:
```bash
redline schedule-v1.docx schedule-v2.docx changes.docx --minimum-anchor-word-count=2
```

## Documents that already carry tracked changes

By default both documents are compared as if their pending tracked changes had been accepted. A change both
documents share becomes plain text in the redline, and any difference that remains is marked under the
`--author` name, so the earlier reviewer's changes are no longer theirs. When that happens, the tool writes a
note to stderr for each input, counting the changes it accepted. Pending changes inside comments are left as
they are and not counted.

```text
Note: contract-v1.docx: 3 pending tracked change(s) were compared as accepted, so the redline does not keep them; --preserve-input-revisions keeps them.
```

With `--preserve-input-revisions` the redline keeps pending changes under their own authors where the
comparison leaves a paragraph, header, footer or note unchanged, and in inserted paragraphs. If the original has
pending changes of its own, the modified document's are kept only where both documents carry the same change.
Everywhere else they are still accepted. Reject All on such a redline also rejects the changes it kept, so it
gives the original with those changes rejected rather than as it was. See
[`docs/ooxml_corner_cases.md`](https://github.com/JSv4/Docxodus/blob/main/docs/ooxml_corner_cases.md) for how this compares with Word.

```bash
redline contract-v1.docx contract-v2.docx changes.docx --preserve-input-revisions
```

Two identical files follow the same rule (#1894): their pending changes are compared as accepted, and noted. Identical files without pending changes come back unchanged.

## Output

The tool generates a Word document with tracked changes (revisions) showing:
- **Insertions**: Text added in the modified document
- **Deletions**: Text removed from the original document
- **Formatting changes**: Style and formatting differences

Open the output document in Microsoft Word or another compatible word processor to review and accept/reject changes.

## Environment Variables

- `REDLINE_DEBUG=1`: Show detailed error information including stack traces

## License

MIT License - see [LICENSE](https://github.com/JSv4/Docxodus/blob/main/LICENSE) for details.
