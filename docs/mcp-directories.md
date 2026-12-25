# Listing the MCP server in directories

Where [`Docxodus.McpServer`](../tools/mcp-server/README.md) can be listed, how each directory takes
a submission, and the text to submit. Rules and statuses were checked on 2026-12-25; read the
directory's own page before submitting, because several changed during 2026.

## Order

1. **Official MCP registry.** Everything else is easier once this exists, and some directories take
   nothing else.
2. **Glama.** The largest community list requires a link to a Glama listing.
3. **Community and legal-tech lists.** One pull request each.

## MCP directories

| Directory | How a server gets in | Docxodus |
|---|---|---|
| [Official MCP registry](https://registry.modelcontextprotocol.io) | `publish-mcp-registry.yml`, called by every release. It signs in with the repository's GitHub identity, so there is no secret. To list a version already on NuGet, dispatch the workflow with that version. | Ready; the first run lists it |
| [PulseMCP](https://www.pulsemcp.com/submit) | Its form is [paused](https://www.pulsemcp.com/submit). It reads the official registry and says it will pick servers up from there when it reopens. | Follows from the registry |
| [Glama](https://glama.ai/mcp/servers) | A maintainer signs in with GitHub and clicks **Add Server**. Then **Admin → Dockerfile**, deploy, and **Make Release** ([guide](https://glama.ai/blog/2026-03-15-how-to-make-a-release)). `glama.json` names the maintainer and `tools/mcp-server/Dockerfile` is the build. | Needs a maintainer's sign-in |
| [Smithery](https://smithery.ai/future) | Closed. Smithery joined Arcade, and its accounts, API and publishing CLI shut down on 2026-10-31. A curated list of hosted servers remains. | Not possible |
| [awesome-mcp-servers](https://github.com/punkpeye/awesome-mcp-servers) | Pull request. It must point to a link from this repository to the Glama listing. | After Glama |
| [mcpservers.org](https://mcpservers.org/submit) | Web form, free, asks for a contact address. Also feeds `wong2/awesome-mcp-servers`, which takes no pull requests. | Needs a maintainer |
| [Awesome-DotNET-MCP](https://github.com/SciSharp/Awesome-DotNET-MCP) | Pull request | Entry below |
| [Cline marketplace](https://github.com/cline/mcp-marketplace) | Issue form with a 400×400 PNG logo and a statement that Cline installed the server from its README alone | Needs that test and a square logo |
| [MCP.so](https://mcp.so/submit) | Paid, from $69 | Skipped |
| [Docker MCP registry](https://github.com/docker/mcp-registry) | The repository is archived | Not possible |

## Legal-tech directories

| Directory | How a tool gets in | Docxodus |
|---|---|---|
| [opensource.legal](https://opensource.legal/directory) | Pull request to [its content repository](https://github.com/Open-Source-Legal/opensource.legal-content) | Listed |
| [chen-friedman/awesome-legaltech](https://github.com/chen-friedman/awesome-legaltech) | Pull request | Listed, names MCP |
| [tanko-r/awesome-legal-tech](https://github.com/tanko-r/awesome-legal-tech) | Pull request; authors disclose the connection | Listed with an old description that omits MCP |
| [Vaquill-AI/awesome-legaltech](https://github.com/Vaquill-AI/awesome-legaltech) | Pull request, one entry each, neutral wording | Entry below |
| [LawNext directory](https://directory.lawnext.com/for-vendors/) | Free vendor account | Needs a maintainer; aimed at commercial products |
| [CodeX TechIndex](https://techindex.law.stanford.edu/companies/new) | Form | Not eligible: it lists companies, not products |

## Text to submit

**Name:** Docxodus · **Registry name:** `io.github.JSv4/docxodus` · **License:** MIT

**Short description** (under 100 characters, the one in `.mcp/server.json`):

> Open, read, edit, compare and redline Word .docx files locally, with native tracked changes.

**Client configuration:**

```json
{
  "mcpServers": {
    "docxodus": { "command": "dnx", "args": ["Docxodus.McpServer", "--yes"] }
  }
}
```

**Awesome-DotNET-MCP**, at the end of Servers → DotNET:

```markdown
- [Docxodus](https://github.com/JSv4/Docxodus/tree/main/tools/mcp-server) - Local MCP server on .NET 10 that opens, searches, edits, comments on and compares Word .docx files, recording edits as native tracked changes. Runs with `dnx Docxodus.McpServer`
```

**Vaquill-AI/awesome-legaltech**, in Document Automation & Drafting after adeu:

```markdown
- [Docxodus](https://github.com/JSv4/Docxodus) - **[Open Source]** Engine and MCP server for comparing, editing and redlining Word documents with native tracked changes, from .NET, JavaScript, Python or the command line.
```

**tanko-r/awesome-legal-tech**, replacing the description of the existing Docxodus row:

```markdown
Engine that compares, edits and renders Word documents with native tracked changes, for developers building contract tools in .NET, JavaScript or Python; includes a local MCP server for AI agents.
```

**awesome-mcp-servers**, in File Systems beside the other Word servers, once the Glama listing is live:

```markdown
- [JSv4/Docxodus](https://github.com/JSv4/Docxodus) [![JSv4/Docxodus MCP server](https://glama.ai/mcp/servers/JSv4/Docxodus/badges/score.svg)](https://glama.ai/mcp/servers/JSv4/Docxodus) #️⃣ 🏠 🍎 🪟 🐧 - Open, search, edit, comment on, compare and redline Word .docx files, with every edit recorded as a native tracked change.
```
