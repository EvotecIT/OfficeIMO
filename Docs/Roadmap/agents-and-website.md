# AI agents and website

This area covers the MCP server and agent plugin, the directories that list them, the website and the public benchmarks and comparisons. Current behavior is in the [agent distribution guide](../officeimo.agent-distribution.md), the [website guide](../officeimo.website.md) and the [benchmark guide](../../Build/LibraryComparisonBenchmarks.md).

## Plugin directories

- **Official MCP Registry**: The registry lists version 3.5.1. Bring it to the current version with the release workflow, then confirm that the GitHub MCP Registry and the `@mcp` gallery in VS Code list it.
- **Claude plugin directory**: Submit the document plugin for review for Claude Code and the Claude apps, with the components each of them supports.
- **ChatGPT and Codex plugin directory**: Submit the document plugin to OpenAI for review. Local MCP servers need OpenAI's partner approval first.
- **Cursor Marketplace**: Submit the document plugin to Cursor for review and one-click installation.
- **Allowed folders in Codex and Claude**: Let people choose the folders during installation. Codex doesn't pass environment variables to a plugin's server, so each user has to edit `config.toml` today, and Claude could ask through the plugin's own options.
- **Clean installation**: Check a fresh plugin installation and bounded document and mailbox tasks on each supported operating system and client, separately from directory approval.

## Agent servers

- **Documentation server**: Host a read-only MCP server over HTTPS that searches the published guides, API reference, examples and format support, without sign-in or user documents. Publish a server card on officeimo.com, and let one server hold the documentation of several projects.
- **Hosted document server**: Offer the existing document operations to agents without local file access, using identifiers of uploaded documents instead of file paths. Check tenant isolation, OAuth, retention, deletion, limits and downloads before deployment.
- **Interactive views in agents**: Add MCP Apps views for document search and selected results. Use client-specific panels and mentions only where the client offers them, and keep the tools useful without them.

## Visitor guidance

- **What works where**: Show each operation by task with its availability in Studio, browser tools, CLI, PowerShell and .NET. Name the package, tested version, optional provider, limits and a reproducible example, generated from the existing catalogs.
- **How visitors find and use OfficeIMO**: Measure search, visits, example use, finished browser operations, install links and downloads separately for each product family. Record only named actions and outcomes, never document contents, file names or paths.

## Benchmarks

- **Benchmarks on every platform**: Record runs on Windows, Linux and macOS for every comparison that qualifies for publication. Linux runs are missing for all of them and Windows runs for some; DocX and EPPlus run only where their license terms are accepted.
- **Excel comparison scenarios**: Bring the roughly 196 scenarios of `OfficeIMO.Excel.Benchmarks compare` into the published catalog, with libraries and results validated for each and row counts and data shapes shown.
- **PowerShell benchmarks**: Run the PSWriteOffice and other PowerShell benchmark suites through the shared runner and add them to the catalog.
- **Fair library comparisons**: Make comparisons equivalent where they are withheld because the work or validation differs. One example is reading MHTML, where the MimeKit case also parses the HTML with AngleSharp.
- **Checks per benchmark variant**: Record which format, size or content each output check covered, so every published variant names its own check. Today a variant can quote the check of another one, although all of them were checked.

## Public comparisons

- **Comparison claims with sources**: State the exact edition, provider needs, first-party source, check date and whether each claim was measured or documented. Show strengths and unknowns of both products, and refresh existing pages before adding new ones.
- **Larger public PDF test set**: Extend the published PDF results to varied multi-page layouts, edited files that are reopened, independent rendering, structured reading, OCR and conformance. Report totals, refusals and failures for each operation, with sources, licenses, and Linux and macOS runs.
