# Agent plugin distribution

OfficeIMO Document Tools packages two user workflows and a local MCP server. `plugin.json` and `mcp.json` in `.agents/plugins/officeimo-document-tools` are the source of truth; PowerForge generates the Codex and Claude compatibility files. Contributor skills in `.agents/skills` guide work on this repository and are not part of the user plugin.

## Release contract

Use the repository's PowerForge release configuration. Its version bindings align `OfficeIMO.Tool`, the plugin, Registry metadata and the pinned launcher; compatibility files regenerate in that transaction. Every bundle change, including skills or installation instructions, needs a new product patch release. Preserve existing versioned archives and checksums.

The `Publish agent plugin` workflow (`.github/workflows/agent-plugin-release.yml`) runs when an `OfficeIMO-v<version>` or `OfficeIMO.Tool-v<version>` release is published. The tagged commit must be contained in `master`. The workflow:

1. Writes the version from the tag into the plugin, `server.json` and the launcher pins, using the version bindings in `Build/project.build.json`. PowerForge changes those files while it builds a release, and the tag points to the commit from before that change, so the tagged files can still have the previous version.
2. Waits up to 90 minutes until NuGet serves `OfficeIMO.Tool` and its platform packages, then checks the version, the ownership marker and the signatures. NuGet has needed from 10 to 40 minutes after a push.
3. Attaches the ZIP and its SHA-256 file to the release, updates the generated `agent-plugin` branch and publishes the MCP Registry entry. These three jobs don't depend on each other.

The product branch owns the sources; do not edit the generated branch. Publication preserves branch history and rejects version rollback or changed same-version payloads. Qualify client installation separately; an attached ZIP establishes artifact availability.

If a job fails, the workflow opens an issue named after the release and closes it when a later run completes. Run it again, or catch up a release it missed, from `master`:

```bash
gh workflow run agent-plugin-release.yml --repo EvotecIT/OfficeIMO --ref master -f tag=OfficeIMO-v<version> -f publish=true
```

Finished parts are skipped, so a repeated run is safe. Without `publish=true` the run only checks, packs and uploads the ZIP as a workflow artifact. Catch up missed releases in version order, because the branch doesn't go back to an older version.

The NuGet signature is checked against Evotec's author certificate SHA-256 fingerprint. When changing the release signing certificate, update that public fingerprint in the workflow and qualify the signed package before publication. Routine validation reads certificate metadata and uses existing signed packages; it does not access a private signing key.

Verify the following on the stable candidate:

- PowerForge `agent-plugin validate` and `pack` against `OfficeIMO.Tool.csproj`, plus an independent checksum and archive-content check.
- Both Agent Skills with the skill validator, including bundled resources.
- Installation from a fresh client profile outside an OfficeIMO checkout: both skills, MCP initialization and the advertised tools.
- Noninteractive DNX startup with an empty private NuGet cache, preserving the SDK's ordinary user home. Check the plugin launcher on SDKs that consume `--yes` and SDKs that pass it to the host; qualify the Registry's runtime-argument order on an SDK with `--yes` support.
- Inspect, search, selected fetch and requested conversion against synthetic inputs, with a separate output.
- Startup without allowed roots fails; out-of-root access is denied; overwrite stays explicit.
- Codex and Claude installation, Cursor portable-plugin loading and the documented manual MCP configuration. Record unavailable clients as unqualified lanes.
- An existing installation receives a new plugin version through the client's update path.

Use synthetic documents for review examples. Skills select relevant workflows; they do not grant file access or additional mutation authority.

## Official MCP Registry

The release workflow publishes `Sources/OfficeIMO.Tool/server.json` with the official `mcp-publisher`, pinned by version and hash, after the NuGet check. It signs in with GitHub OIDC, so there is no stored token, and reads the entry back from the [Registry API](https://registry.modelcontextprotocol.io/docs). A published version can't be changed. The packaged README must contain exactly `<!-- mcp-name: io.github.EvotecIT/officeimo -->`. Pull requests validate `server.json` against the pinned official schema and check that all versions agree.

The Registry catalogs servers; it does not install skills or create vendor-directory listings. When its listed version changes, update the entry in `Website/data/agent_integrations.json`.

## OpenAI directory

Local STDIO MCP plugins use OpenAI's [desktop-only submission route](https://developers.openai.com/plugins/deploy/desktop-only), which is limited to approved partners. Confirm the publishing organization's allowlist status with the OpenAI representative, complete identity verification, and follow the [submission requirements](https://developers.openai.com/plugins/deploy/submission).

Upload the qualified release ZIP through the documented local-MCP flow, resolve automated findings, submit for review, and publish the approved version from the portal. Verify the exact-name listing and a fresh desktop installation. Local execution limits which conversations can use the plugin.

The current bundle doesn't meet these requirements as written: they ask for the server and its dependencies in the package, and this one downloads a pinned NuGet tool. One platform build of the tool is about 110 to 120 MB compressed and 270 MB unpacked. Ask the OpenAI representative whether the pinned download is acceptable before changing the package. Codex also doesn't pass `OFFICEIMO_MCP_ALLOWED_ROOTS` to a plugin's server, so a new user has to edit `config.toml` first.

A plugin without the MCP server doesn't need partner approval, but these skills depend on its tools. Local installation does not establish directory acceptance. A hosted HTTP server would require a separate deployment and file-access design decision.

## Claude

The repository's `.claude-plugin/marketplace.json` provides the direct Claude Code install route. Validate the plugin and marketplace with the installed CLI and exercise a fresh session. Use strict validation where supported.

For wider discovery, follow [Anthropic's publication guide](https://code.claude.com/docs/en/plugins/publish) and submit at [claude.ai/directory/manage](https://claude.ai/directory/manage). Use repository `EvotecIT/OfficeIMO`, branch `agent-plugin`, and the repository root as the plugin path. This small generated branch satisfies the directory's whole-archive limits without downloading the full library and its fixtures. Validate the published branch against the [pre-submission checklist](https://claude.com/docs/plugins/pre-submission-checklist). Check the component support for Claude Code, Cowork and claude.ai: Claude Code runs local MCP servers, and chat ignores them.

The directory accepts servers started by a package launcher such as `npx` or `uvx` when the version is exact, and a reviewer checks each one. Its rules don't mention `dotnet dnx`. The tool can't be bundled instead: a listed repository must stay under 50 MiB, each file under 5 MiB, and executables are held. The README has to name everything the plugin downloads or contacts. Run the local part of the checks with `claude plugin validate --profile directory --strict <plugin folder>`.

The directory portal and `claude-plugins-official` have different admission routes.

## Cursor

Cursor supports root `plugin.json`, `mcp.json` and `skills/` through Agent Plugins. Test a release copy under `~/.cursor/plugins/local/officeimo-document-tools`, reload Cursor, and inspect the loaded skills and server. This plugin uses no root-variable placeholders, avoiding Cursor's documented difference in variable expansion.

Submit the generated `agent-plugin` branch at [Cursor Marketplace publishing](https://cursor.com/marketplace/publish), following the [plugin reference](https://cursor.com/docs/reference/plugins). Its root contains the same payload as the release ZIP. Listed plugins must be open source, and each version is reviewed by hand. The published rules don't cover servers downloaded at startup, and say that listed plugins ship no binaries. Verify the reviewed listing and a fresh marketplace installation after acceptance.

## Submission material

| Item | Value |
| --- | --- |
| Name | OfficeIMO Document Tools (`officeimo-document-tools`) |
| Category | Productivity |
| Short description (30 characters at most for OpenAI) | `shortDescription` in `plugin.json` |
| Long description | `longDescription` in `plugin.json` |
| Icon | `assets/icon.png` in the plugin |
| Support | [GitHub issues](https://github.com/EvotecIT/OfficeIMO/issues), contact@evotec.pl |
| Privacy | [officeimo.com/privacy](https://officeimo.com/privacy/) |
| Terms | [officeimo.com/licensing](https://officeimo.com/licensing/), MIT |
| Platforms | Windows, macOS and Linux on x64 and Arm64, with .NET SDK 10.0.100 or later |


Prepare the release ZIP/checksum, immutable source revision, supported platforms and runtimes, installation instructions, support contact, publisher-owned privacy information and reproducible prompts with synthetic inputs and expected results. Describe the MCP tools actually exposed; broader library capabilities do not imply arbitrary document creation or editing through this plugin.

Make the local execution requirement, explicit roots, optional OCR deployment and file-writing behavior clear. Keep submission identifiers, feedback, approved versions and verified listing URLs in the release handoff. Update website directory status only after verifying the listing; keep open discovery work in the single product roadmap.
