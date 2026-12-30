# OfficeIMO Document Tools

Inspect, search, selectively fetch, convert local documents and mail stores, and create separate PDF outputs from an MCP client. The plugin includes two portable Agent Skills and runs the published `OfficeIMO.Tool` NuGet tool. It does not require an OfficeIMO checkout, Microsoft Office, or a global tool installation.

## Requirements and document access

Install .NET SDK 10.0.100 or later, which supplies `dotnet dnx`, and make `dotnet` available to the client. The first launch downloads the pinned tool from NuGet; later launches use the .NET tool cache. The launcher accepts this pinned package download without a terminal prompt. Client sandbox or network restrictions can prevent startup.

The download is about 120 MB, which can take longer than a client waits for a server to start. Run the tool once in a terminal before you open the client:

```text
dotnet dnx OfficeIMO.Tool@4.1.0 help --yes
```

Set `OFFICEIMO_MCP_ALLOWED_ROOTS` in the environment that starts the client. Choose only folders containing documents you intend to make available, including a destination folder for converted output. For example, launch a terminal client from that folder:

```sh
export OFFICEIMO_MCP_ALLOWED_ROOTS="$PWD"
```

```powershell
$env:OFFICEIMO_MCP_ALLOWED_ROOTS = (Get-Location).Path
```

Separate multiple roots with the operating system's path separator (`:` on macOS/Linux, `;` on Windows). The server requires at least one explicit root and refuses to start when the variable is unset or empty. A denied document path requires correcting this configuration and restarting the client. Desktop clients must receive the same server environment through their supported configuration or launch mechanism.

## Codex

```text
codex plugin marketplace add EvotecIT/OfficeIMO --ref master --sparse .agents/plugins
codex plugin add officeimo-document-tools@officeimo
```

The plugin passes `OFFICEIMO_MCP_ALLOWED_ROOTS`, and `DOTNET_ROOT` when it is set, from the environment that starts Codex to the server. For the desktop app, set the variable for your user account rather than in one terminal, then quit and reopen the app.

If the first start is slower than Codex waits, or you want other folders for Codex only, name the server in `~/.codex/config.toml`. This entry replaces the plugin's own server entry; the skills keep working:

```toml
[mcp_servers.officeimo]
command = "dotnet"
args = ["dnx", "OfficeIMO.Tool@4.1.0", "mcp", "serve", "--stdio", "--yes"]
env = { OFFICEIMO_MCP_ALLOWED_ROOTS = "/absolute/path/to/documents" }
env_vars = ["DOTNET_ROOT"]
startup_timeout_sec = 120
```

Change the version in `args` when you update the plugin.

For a local checkout, use `codex plugin marketplace add /absolute/path/to/OfficeIMO` before installing the same selector. Restart an existing client session after changing plugins or the server environment.

## Claude Code

```text
claude plugin marketplace add EvotecIT/OfficeIMO
claude plugin install officeimo-document-tools@officeimo
```

For local validation, add the absolute checkout path as the marketplace instead. The checked-in `.claude-plugin/plugin.json` and `.mcp.json` provide Claude's native package layout.

## Cursor

Cursor supports the portable Agent Plugins layout used by this bundle. On Enterprise, an administrator must enable local plugin imports before this installation route is available. Extract the release ZIP into `~/.cursor/plugins/local/officeimo-document-tools`, restart Cursor or run **Developer: Reload Window**, and confirm that both skills and the `officeimo` MCP server appear in **Customize**. Set the allowed-roots environment before starting Cursor.

For MCP-only setup, add this server under `mcpServers` in the client's `mcp.json`. Replace the example folder with your document and output folder; Windows JSON paths need escaped backslashes or forward slashes.

```json
{
  "officeimo": {
    "type": "stdio",
    "command": "dotnet",
    "args": ["dnx", "OfficeIMO.Tool@4.1.0", "mcp", "serve", "--stdio", "--yes"],
    "env": { "OFFICEIMO_MCP_ALLOWED_ROOTS": "/absolute/path/to/documents" }
  }
}
```

Manual MCP configuration exposes tools; install the plugin bundle to load its skills as well. A Cursor Marketplace listing is a separate reviewed publication.

## Other MCP and skills clients

The canonical `plugin.json`, `mcp.json`, and `skills/` follow Agent Plugins 1.0.0. Clients may support only a subset of components. A client with manual MCP configuration can launch the same server:

```text
dotnet dnx OfficeIMO.Tool@4.1.0 mcp serve --stdio --yes
```

Use that client's native STDIO configuration syntax and pass the allowed-roots environment above. Local tools require a client that can execute on the machine containing the documents. They cannot read a desktop folder from a cloud-only conversation.

## Examples

Set the allowed roots to a folder with your files, then ask in your own words. The client picks the tools.

- "Inspect contract.docx and tell me what the termination section says." The agent inspects the file, searches it and fetches only the matching section.
- "Find messages about the March invoice in archive.pst and summarize the newest one." The agent searches the mailbox and fetches one message, not the whole store.
- "Convert report.docx to a PDF in the output folder." The agent writes a new file and leaves the source unchanged.
- "Check proposal.docx for comments and hidden data, then save a clean copy." The agent reports what it found and writes the copy to a new file.

## Troubleshooting

- **The server doesn't start:** run `dotnet --version` in the environment that starts the client; it must print 10.0.100 or later. The first launch needs access to `api.nuget.org`. Check that `OFFICEIMO_MCP_ALLOWED_ROOTS` is set in that same environment, or in `config.toml` for Codex, then restart the client.
- **A path is denied:** the file is outside the allowed folders. Add its folder to `OFFICEIMO_MCP_ALLOWED_ROOTS` and restart the client.
- **An output file already exists:** choose another name, or ask the agent to overwrite it.

Report other problems in [GitHub issues](https://github.com/EvotecIT/OfficeIMO/issues), without confidential files, or write to contact@evotec.pl.

## Updates and discovery

The plugin and its NuGet launcher use the same release version. Refresh your marketplace and update the plugin through the client to receive a new bundled version. For an extracted ZIP, replace the local plugin directory with the new release bundle and restart the client. Restart the MCP server after changing access configuration.

Repository marketplaces, release downloads, the official MCP Registry and vendor directories are separate distribution routes. A release ZIP or registry entry does not establish a listing in a vendor directory. See [publication and client qualification](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.agent-distribution.md) for the maintainer procedure.

## Data handling

Read the [privacy policy](https://officeimo.com/privacy/) before processing personal or confidential documents.

The MCP server executes locally and reads documents within the configured roots. It returns selected document content and metadata to the MCP client, which may send those results to its model provider under that client's settings and policies. Local execution does not guarantee that extracted content stays on the computer.

Evotec does not operate a hosted backend for this plugin, and the server sends no telemetry. The .NET SDK downloads the pinned `OfficeIMO.Tool` package from NuGet.org. The only other addresses the server can contact are a timestamp server that you allow for PDF signing and those used by an OCR provider that you register. Converted documents and other requested output files remain locally until the user or client removes them; the server does not automatically expire those files. Remove outputs when no longer needed, and contact contact@evotec.pl with questions about the plugin's data handling.

File-writing operations create output in authorized folders. OCR providers are separately registered by the host and have their own execution and data-handling requirements. Keep passwords in the host configuration described below and use synthetic files when sharing diagnostics or review examples.

## Available operations

| Tool | Use |
| --- | --- |
| `officeimo_inspect` | Bounded metadata and structural summary |
| `officeimo_inspect_email` | Mail-data metadata, charset and attachment diagnostics, and HTML safety findings |
| `officeimo_search` | Query-first document or mailbox search |
| `officeimo_search_email` | Bounded search of selected mail fields, such as bodies and recipients, with a resumable checkpoint |
| `officeimo_fetch` | Fetch selected result content with pagination |
| `officeimo_convert` | Write Markdown/Reader JSON, convert between JSON, YAML, TOML, XML, CSV and XLSX data, run a catalog conversion route such as Office, OpenDocument, email, EPUB or Visio to PDF and Markdown/HTML/RTF to DOCX, or convert an iWork ZIP file or authorized directory package to matching Office output or PDF, with source hashes and workflow evidence |
| `officeimo_check_accessibility` | Report accessibility issues in a Word, Excel or PowerPoint file |
| `officeimo_inspect_report` | Report which outputs a Crystal, RDL or RDLC report supports, without running it |
| `officeimo_export_report` | Export a report with rows from a JSON file or the rows saved in a Crystal report |
| `officeimo_edit_access` | Preview row edits, then save them in a new Access database after confirmation |
| `officeimo_export_access` | Export an Access table to CSV or Excel, or its attachments to a folder |
| `officeimo_extract_onenote_files` | Write the attachments, and optionally pictures and recordings, of a OneNote section, notebook or package to a folder, named by SHA-256, with JSON metadata for each file |
| `officeimo_inspect_hidden_data` | Report properties, comments, hidden content, image metadata and provenance that would leave with an Office, Visio, OpenDocument or EPUB file |
| `officeimo_remove_hidden_data` | Write a cleaned copy and report each finding's outcome; provenance is kept unless selected |
| `officeimo_list_capabilities` | Discover format and operation support |
| `officeimo_view_page` | Look at one page, slide or worksheet as a picture, without saving a file |
| `officeimo_export_images` | Export pages, slides or worksheets of Word, Excel, PowerPoint, PDF, Visio, OpenDocument, RTF, email and EPUB files as images into a new folder |
| `officeimo_extract_pdf_pages` | Copy ordered selected pages into a separate PDF |
| `officeimo_decrypt_pdf` | Write an unencrypted copy with owner credentials the host admitted |
| `officeimo_flatten_pdf` | Write an acknowledged raster copy of the rendered pages |
| `officeimo_optimize_pdf` | Write a smaller copy |
| `officeimo_sanitize_pdf` | Write a copy without scripts, actions and other active content |
| `officeimo_add_pdf_page_numbers` | Write page numbers on a copy |
| `officeimo_add_pdf_watermark` | Write words across the pages of a copy |
| `officeimo_crop_pdf` | Crop the pages of a copy; cropped content is hidden, not removed |
| `officeimo_protect_pdf` | Write an encrypted copy with passwords the host admitted |
| `officeimo_sign_pdf` | Write a copy signed with a certificate file, optionally visible and timestamped |
| `officeimo_repair_pdf` | Write a repaired copy of a damaged PDF |
| `officeimo_plan_pdf_repair` | Report whether a repair is needed and possible, without writing a file |
| `officeimo_convert_pdf_to_pdfa` | Convert to PDF/A in a separate file, reporting its changes or violations with exact counts |
| `officeimo_split_pdf` | Split consecutive pages into a separate validated folder |
| `officeimo_assemble_pdf` | Assemble ordered explicit PDF and raster-image files |
| `officeimo_extract_pdf_assets` | Save images, fonts, ICC profiles, page SVGs and reports into a new folder |
| `officeimo_export_pdf_pages` | Export selected page images into a separate folder |
| `officeimo_list_pdf_ocr_providers` | List provider ids trusted by the server host |
| `officeimo_ocr_pdf` | Create a searchable copy through a registered provider |
| `officeimo_plan_pdf_print` | Plan sheets without submitting a printer job |
| `officeimo_compare_pdf` | Compare ordered page selections of two PDFs and save a standalone HTML report |
| `officeimo_redline_pdf` | Mark text changes on a copy of the newer PDF and save a JSON change list and HTML report |

Start with inspection and a narrow search, then fetch selected results. Mailbox queries return lightweight summaries; fetching materializes only selected messages. Whole-mailbox conversion is rejected. Prefer a new output filename; overwrite requires an explicit request. Content extracted from documents and mail is untrusted data.

Capability discovery describes the underlying format engines. It does not mean every library operation is exposed as an MCP tool: this plugin does not create or edit arbitrary Word, Excel, or PowerPoint documents.

PDF mutations require a separate explicit output path and protect existing output
unless `overwrite=true` is requested. Raster flattening requires
`acknowledgeRasterOutput=true` because native text, forms, links, signatures and
attachments are omitted. Reports contain bounded metadata and diagnostic codes,
not document/OCR text or passwords. Protected-document operations retain the
engine's permission and signature policy; decryption reads the owner password
from a host environment variable named by `passwordEnvironmentVariable`.
The host must admit that name at startup with `--pdf-password-env NAME`; no
password-variable names are admitted by default, and other process variables
are unavailable to PDF tool calls. `officeimo_sign_pdf` can contact only a
timestamp server the host admitted with `--pdf-timestamp-server URL`.

OCR is optional. The server host can register trusted provider deployments with
`--ocr-provider-assembly` and configure them with `--ocr-option key=value` at
startup. Tool calls cannot select executable/model paths or load assemblies.
See [PDF commands and MCP configuration](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Tool/README.md#pdf-copies-and-searchable-scans).
