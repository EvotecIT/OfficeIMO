# Editing documents while people have them open

Status: research and proposal, January 2027. Nothing described here ships, and no Microsoft 365 tenant was used to write it.

The goal is for OfficeIMO to read and change a Word, Excel or PowerPoint file while several people have it open, with the changes appearing for them, and without an OfficeIMO server. It also looks at [issue 5368](https://github.com/EvotecIT/OfficeIMO/issues/5368), which asks to see changes live in desktop Word.

Each claim about Microsoft 365 carries a label:

- **Documented**: in Microsoft's own documentation.
- **Observed**: reported by another project, not repeated here.
- **Measured**: run for this page.
- **Untested**: an expectation that needs the experiment below.

## Recommendation

1. **Don't build an OfficeIMO add-in now.** Changing an open document from a side pane is already covered by assistants made for it (below). Another add-in would repeat them and bring a store listing, sign-in, deployment and support for three apps.
2. **Keep OfficeIMO on files, and close the engine gaps this research found.** A change should touch only what it has to, keep identities, and be comparable and mergeable with someone else's version. That helps every user, with or without co-editing. [The plan](#plan-for-the-engine-gaps) starts with 4.2.0.
3. **No COM or AppleScript, no MS-FSSHTTP client, and no dependency on another project's client.** CellBridge was read for ideas only.
4. **Return to live editing only for a need the existing add-ins can't meet.** The add-in route (route 3) is then the one to test first, and Microsoft Graph for Excel cells. The experiment is kept below for that case.

The consequence: OfficeIMO won't edit a Word document while it is open on the desktop. The document is closed, changed and opened again.

### How others edit open documents

| Product | How it reaches the document |
| --- | --- |
| Claude | Office add-ins for Excel, PowerPoint, Word and Outlook. They read and write [only files that are currently open](https://support.claude.com/en/articles/13892150-work-across-microsoft-365-apps). |
| ChatGPT and Codex | A ChatGPT add-in. Codex updates an open workbook [through the ChatGPT for Excel add-in](https://help.openai.com/en/articles/20001278); [ChatGPT for Word](https://help.openai.com/en/articles/20001526-chatgpt-for-word) works with the open document. |
| Microsoft 365 Copilot | [Built into Word, Excel and PowerPoint](https://www.microsoft.com/en-us/copilot/blog/2026/04/22/copilots-agentic-capabilities-in-word-excel-and-powerpoint-are-generally-available/). |

The Claude and OpenAI entries are documented by their vendors. Nothing found shows any of them joining a document as a separate author without an open app. They confirm that an add-in is the workable route, and also that the route is already taken.

## Routes compared

| | 1. MS-FSSHTTP | 2. Graph | 3. Office add-in | 4. COM | 5. Studio reload |
| --- | --- | --- | --- | --- | --- |
| Word, PowerPoint | Yes, in the protocol | Whole file only, refused while open | Yes | Yes, Windows | View only |
| Excel | Doubtful | Yes, cell level | Yes | Yes, Windows | View only |
| Others see it | After save and merge; Word polls | Untested for an open workbook | At once locally, then through co-authoring | Same as 3 | No |
| Conflicts | The client must merge | Service handles cells; whole files by ETag | Office | Office | None |
| Sign-in | Token for the SharePoint host | Delegated Graph token | None of its own | None | None |
| Main risk | Lost edits, no support statement | Delegated only, business storage only | Add-in setup, formatting on insert | Windows only, second code path | Not co-editing |
| Effort | Very large | Small to medium | Medium | Small, but lasting | Small |

### Route 1: MS-FSSHTTP client

What the specification gives:

- Clients share a lock and upload changed pieces. When two upload at once, all but the first fail with a coherency error. **The client then downloads, merges and uploads again**; the server does not merge. Documented: [overview](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttp/6d078cbe-2651-43a0-b460-685ac3f14c45).
- A ZIP file is cut at its entries, so an unchanged package part need not be sent again. Documented: [ZIP chunking](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttpd/1cb2efd5-db6f-40fe-aae6-6957666c4e42).
- The [product list](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-fsshttp/9ad3bd41-0f08-4f8b-ad2d-a894196a7e2e) names Office and SharePoint Server versions. It does not name SharePoint Online or OneDrive. Documented.

What others have shown:

- **[CellBridge](https://github.com/PatrickMatthiesen/cellbridge)** (MIT, .NET 11, beta, one main author) is mostly a server. Two desktop Word, PowerPoint and Excel clients co-edited against *that server*. Its client has a `ForSharePoint` transport that takes a bearer token, and a Windows-only sign-in for personal OneDrive. Its [protocol notes](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/office-protocol-profiles.md) say they don't establish compatibility with SharePoint Online, and its [migration plan](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/document-client-migration.md) repeats that the OneDrive check does not qualify it. The plan also refuses Word review writes on personal OneDrive. Observed.
- **[Kantor](https://github.com/dzulfikar08/kantor/pull/40)** (AGPL-3.0) is the only non-Office client found that reports writing to SharePoint Online this way. It joined the shared lock and its upload was accepted. But **Word for the web later wrote its own copy back over outside saves**, so Kantor only writes when the lock has gone stale and nobody is editing. It used browser cookies; the token route is untested there. Observed.
- **[OfficeHost](https://github.com/Papyrine/OfficeHost/blob/main/docs/fsshttp-concurrency.md)** (Apache-2.0) captured desktop Word against SharePoint *Server*: Word polled every 8 seconds while co-authoring and merged remote changes at its next save. This suggests desktop Word may accept an outside author where the web did not. Observed; untested on SharePoint Online.

Excel is the weakest case. Microsoft says desktop Excel co-authoring [does not work on SharePoint Server](https://support.microsoft.com/en-us/excel/get-started/collaborate-on-excel-workbooks-at-the-same-time-with-co-authoring) (documented), and OfficeHost saw it take an exclusive lock there (observed). CellBridge needed a second live channel, which its notes describe from captures. No open specification for that channel was found.

**Terms.** The specification allows implementations, but says patents may apply. The name MS-FSSHTTP does not appear in the [Open Specification Promise](https://learn.microsoft.com/en-us/openspecs/dev_center/ms-devcentlp/1c24c7c8-28b0-4ce1-a47d-95fe1ff504bc) or the [Community Promise](https://learn.microsoft.com/en-us/openspecs/dev_center/ms-devcentlp/8b8d1b7a-a10a-4667-9558-6d9c43adf60d) as read for this page. Ask Microsoft's licensing contact before shipping a client. No statement was found that supports or forbids third-party clients on SharePoint Online.

**What breaks.** A wrong merge loses someone's work silently. The service can also change without notice.

### Route 2: Microsoft Graph

- **Whole files, all formats.** Download works with normal file permissions, and an upload session accepts `if-match` and answers 412 when the file moved on. Documented: [upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession).
- **Open files are refused.** A [Microsoft moderator's answer](https://learn.microsoft.com/en-us/answers/questions/5654593/need-api-to-determine-if-onedrive-sharepoint-docum) confirms that uploads can return 423 while Office holds a co-authoring lock, and that Graph has no way to read the lock state. Kantor measured the lock lasting up to about 18 minutes after Word closes (observed). The reference pages list 423 only as a general [error code](https://learn.microsoft.com/en-us/graph/errors).
- **Word and PowerPoint** have no content-level Graph API that this research could find. Microsoft's preview [Word MCP tools](https://learn.microsoft.com/en-us/microsoft-copilot-studio/mcp-word-tools) create documents, read text and add comments, but list no tool that edits the body.
- **Excel** has a real one: ranges, tables, sheets and charts, in sessions. It needs a signed-in user with `Files.ReadWrite`; **application permissions are not supported**, and personal OneDrive workbooks aren't either. Documented: [createSession](https://learn.microsoft.com/en-us/graph/api/workbook-createsession), [Excel in Graph](https://learn.microsoft.com/en-us/graph/api/resources/excel).
- **Excel while open.** The documented [`accessConflict` error](https://learn.microsoft.com/en-us/graph/workbook-error-handling) covers a workbook another client has locked for editing. No source was found that proves an edit appears live in an open workbook. Untested.

### Route 3: Office add-in

The add-in runs inside the open app and changes the live document.

| App | How a change is applied | How changes are noticed |
| --- | --- | --- |
| Word | `insertText`, `insertOoxml` on a paragraph, range or content control | Paragraph events that say whether the source is local or remote |
| Excel | Cell, table, chart and sheet objects; whole sheets from a file | `onChanged`, with the address and a local or remote source |
| PowerPoint | Shape, text and table objects; a slide exported and inserted as a small file | Selection events only, so it has to compare |

All of this is documented: [Word events and co-authoring](https://learn.microsoft.com/en-us/office/dev/add-ins/word/word-add-ins-events), [Excel co-authoring](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/co-authoring-in-excel-add-ins), [PowerPoint slide insertion](https://learn.microsoft.com/en-us/office/dev/add-ins/powerpoint/insert-slides-into-presentation). Word is supported on the web, Windows, Mac and iPad. Current PowerPoint API sets cover the web, Windows and Mac. Two MIT projects, [office-live-mcp](https://github.com/benjaminfrombe/office-live-mcp) and [mcp-word-bridge](https://github.com/likelion/mcp-word-bridge), already drive open documents this way; the second says its edits appear as the user's own in co-authoring (observed).

**Speed.** The person running the add-in sees the change at once. Excel co-authors see changes "in a matter of seconds" with AutoSave (documented). Word and PowerPoint depend on their own co-authoring and need measuring.

**Connecting OfficeIMO.** There are two ways, and they can share one page:

- **Engine in the add-in.** The website's browser tools already run the engines as WebAssembly (`Website/Apps/OfficeIMO.Web.Converter`). The same engine in the task pane needs no local server or certificate. Running it inside Office's web view is untested.
- **Local bridge.** For the command line and MCP, `officeimo` would listen on the loopback address and the pane would connect to it. `OfficeIMO.Tool` serves MCP over standard input today, so this listener is new. Mac web views block plain `http` from a secure page, so it needs a locally trusted certificate (observed). Edge 143 and later [asks the user](https://learn.microsoft.com/en-us/deployedge/ms-edge-local-network-access) before a site may reach localhost (documented). The bridge must bind to loopback, check the page origin and require a one-time pairing code, or any web page could edit the open document.

**Deployment.** Sideload for testing. For a company, an administrator assigns the add-in; it can take [up to 24 hours](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/centralized-deployment-of-add-ins) to appear. Public use needs an AppSource listing.

**What breaks.** `insertOoxml` can bring in styles and numbering, so small text edits should use `insertText`. Replacing a whole slide loses a co-author's simultaneous edit to it. Word's `uniqueLocalId` [differs between sessions and co-authors](https://learn.microsoft.com/en-us/javascript/api/word/word.paragraph), so it can't be stored as an identity. Excel on the web limits a request to 5 MB.

### Route 4: COM or AppleScript

COM works on Windows and can also show edits live, which [Office-MCP](https://github.com/jp10b/office-mcp) does. It doesn't belong here:

- It is Windows-only, and Microsoft [doesn't support it unattended](https://support.microsoft.com/en-us/visio/considerations-for-server-side-automation-of-office).
- The packages promise to work without Office. In this repository COM is used only for optional validation and test references.
- Driving Word's own commands would be a second editing engine with different behaviour, maintained for three apps.
- AppleScript would be a third one for the Mac. It was not investigated further, since the add-in covers the Mac.

Someone who needs COM can build it in their own repository on top of the packages.

### Route 5: something simpler

- **Studio reload.** Studio could watch a file and refresh its view after another program saves it. No file watcher exists in Studio today. This is useful and small, but it shows OfficeIMO's rendering, not Word's. It is ordinary file viewing, not a code preview.
- **Close, edit, reopen.** This works today without new code, on any platform. Word keeps an open local file locked on Windows, so the file has to be closed first.

Neither is co-editing. They are fallbacks for someone who cannot use an add-in.

## What the engines have and lack

Word, Excel and PowerPoint edits were measured with the released 4.1.0 packages on files last saved by Office, comparing every package part before and after.

| Edit | Parts | Changed |
| --- | --- | --- |
| Word: open and save | 24 | 0 |
| Word: change one paragraph | 24 | 1, `document.xml`, 20 characters |
| Word: add a paragraph | 24 | 1, `document.xml`, 80 characters |
| PowerPoint: add a text box | 58 | 2, the slide and `core.xml` |
| Excel: change one cell | 44 | **9**: all seven sheets, shared strings and `core.xml` |

**Minimal change set.** Word and PowerPoint are mostly there. [`OfficeOpcEditablePackage`](../Sources/OfficeIMO.Core/Internal/OpenXml/OfficeOpcEditablePackage.cs) copies untouched members with their compressed bytes. On `netstandard2.0` and `net472` they are recompressed, so the ZIP bytes differ.

Excel rewrote every sheet in all six workbooks tried. The cause, read from the code on `master`:

- Most sheet edits mark the whole workbook for the repair pass (`MarkRequiresSavePreparation` in [`ExcelSheet.Persistence.cs`](../Sources/OfficeIMO.Excel/ExcelSheet.Persistence.cs)), and the save then runs it on every sheet ([`ExcelDocument.Save.Public.cs`](../Sources/OfficeIMO.Excel/ExcelDocument.Save.Public.cs)).
- The pass adds a default `A1` selection to a view that has none ([`ExcelSheet.ViewCleanup.cs`](../Sources/OfficeIMO.Excel/ExcelSheet.ViewCleanup.cs)).
- It also loads each sheet, and a loaded sheet is always written again ([`ExcelDocument.Save.PackageSplice.cs`](../Sources/OfficeIMO.Excel/ExcelDocument.Save.PackageSplice.cs)). A different XML header is then enough to count as a change.

**List of changes.** Word compares two versions ([`WordDocumentComparer`](../Sources/OfficeIMO.Word/WordDocumentComparer/WordDocumentComparer.Structured.cs)) and so does Excel (`ExcelDocument.CompareWorkbook`). PowerPoint has no comparison.

**Stable identity.**

- **Word** kept all 29 existing `w14:paraId` values. New body paragraphs get none. Ids are generated for comments ([`WordCommentIdentityState.cs`](../Sources/OfficeIMO.Word/WordCommentIdentityState.cs)) and made unique when documents are combined ([`WordDocumentMerge.Identifiers.cs`](../Sources/OfficeIMO.Word/WordDocumentMerge.Identifiers.cs)).
- **PowerPoint** keeps existing shape ids and `creationId` values and renews them on duplicates ([`PowerPointSlide.DuplicatePackageShape.cs`](../Sources/OfficeIMO.PowerPoint/PowerPointSlide.DuplicatePackageShape.cs)). The new text box had a shape id but no `creationId`.
- **Excel** kept the sheet's `xr:uid`. Cells have addresses, which move when someone inserts a row, so edits need a table, name or key.

**Co-authoring metadata.** Nothing writes an editors table, locks or revision knowledge. Only route 1 would need them, so they are not planned.

**Rebasing and three-way merge.**

- [`ProjectThreeWayMerge`](../Sources/OfficeIMO.Project/Analysis/ProjectThreeWayMerge.cs) is the only real one: ancestor, local and incoming, with typed conflicts, and it refuses rather than guesses. Its contract is the one to copy.
- [`WordDocumentComparer`](../Sources/OfficeIMO.Word/WordDocumentComparer/WordDocumentComparer.Structured.cs) compares two versions and produces redlines. It has no common ancestor and doesn't match body paragraphs by `paraId`. `WordDocument.Merge` joins documents and is something else.
- Excel and PowerPoint have no three-way merge.

**Reusable ideas from Google Workspace.** [`GoogleWorkspaceOperationPolicy`](../Sources/OfficeIMO.GoogleWorkspace/GoogleWorkspaceOperationPolicy.cs) already has an expected revision, `If-Match`, receipts and a separate error for a write whose outcome is unknown. [`GoogleDocsDiffPlan`](../Sources/OfficeIMO.Word.GoogleDocs/GoogleDocsDiffPlan.cs) uses a checkpoint to sort changes into local, remote and conflicting. [`GoogleWorkspaceChangeTracker`](../Sources/OfficeIMO.GoogleWorkspace/Sync/GoogleWorkspaceChangeTracker.cs) reads remote changes. Copy the shapes, not the Google types.

## Plan for the engine gaps

Each step is useful without live editing. Steps 1 and 2 change what is written, not the public API, and suit 4.2.0. Steps 3 and 4 add public API and need their own design first.

| Step | Release | Size |
| --- | --- | --- |
| 1. Excel writes only the sheets that changed | 4.2.0 | Small to medium |
| 2. New Word paragraphs and PowerPoint shapes get identities | 4.2.0 | Small |
| 3. PowerPoint comparison | After 4.2.0 | Medium |
| 4. Three-way merge for Excel, Word and PowerPoint | After 4.2.0, one format at a time | Large |

### 1. Excel writes only the sheets that changed

- Run the repair pass on edited sheets only. `SafePreflight` and `PreflightWorkbook()` keep checking every sheet.
- A sheet that was only read keeps its original bytes. Being loaded no longer counts as being changed.
- Don't add a selection to an existing view that has none.
- Edits that really reach other sheets, such as renaming or deleting a sheet or inserting rows that other formulas refer to, must still save those sheets. This is the main risk, because the workbook-wide pass may hide a missing mark today.

**Done when** a one-cell edit changes only that sheet, shared strings, `core.xml` and any calculation part it really affects, in the same six workbooks. The normal, large-file and asynchronous saves give the same result on .NET 10 and .NET Framework. Tests cover the cross-sheet edits above, and the results open in Excel without repair.

### 2. Identities for new content

- **Word:** a new body paragraph gets a unique `w14:paraId` when the document already uses them. Existing values stay as they are.
- **PowerPoint:** a new shape gets a `creationId`. Duplicating a shape already renews an existing one.

**Done when** ids are unique in the file, survive open and save, and Word and PowerPoint open the results without repair. Files that don't use these ids stay unchanged.

### 3. PowerPoint comparison

Compare two presentations by slide and shape identity, and report added, removed, moved and changed slides, shapes and text. Follow the shape of the Excel and Word results instead of inventing a third one. It builds on step 2.

### 4. Three-way merge

Take the version both sides started from, our version and the other person's version. Combine changes that don't overlap and report the rest as conflicts. `ProjectThreeWayMerge` is the contract to follow: it refuses rather than guesses.

- **Excel first**, because cells have addresses and `CompareWorkbook` exists. Inserted rows and columns are the hard part, so the first version can report them as conflicts.
- **Word next**, by paragraph identity. It needs step 2 and matching by `paraId` in the comparer.
- **PowerPoint last**, after step 3.

This is the step that makes working beside other people safe without live editing: download, change, and if the file moved on, merge and try again.

## Where live editing code would live, if it is ever needed

- **Engines** learn nothing about Microsoft 365.
- **An add-in** belongs in this repository, as a thin host next to `OfficeIMO.Tool` and the browser tools.
- **Graph** belongs in its own package, like `OfficeIMO.GoogleWorkspace`.
- **An MS-FSSHTTP client** doesn't belong here. It is a file-sync protocol with locks, sign-in and a changing service behind it, which is the same reason mail protocol clients stay out.

## Experiment to run if live editing is taken up

It uses [Script Lab](https://learn.microsoft.com/en-us/office/dev/add-ins/overview/explore-with-script-lab), Microsoft's add-in for running snippets, which supports Word, Excel and PowerPoint on the web, Windows and Mac. No add-in project, server, certificate or app registration is needed. The snippet has not been run yet.

**Access needed:** desktop Word on Windows and on Mac with Script Lab installed. Parts B and C also need two test users and one throwaway library in a test tenant, never real documents.

**Part A: a local file, which answers the issue**

1. Create a 20-paragraph `.docx` in Word with a heading, a numbered list, a table and a comment. Save it on a local disk, make a copy, and leave the original open.
2. With OfficeIMO 4.1.0, change paragraph 5 in the copy to bold mixed text. Put only that paragraph in a second document and write it with `ExportFlatOpc()`.
3. In Script Lab, paste the XML into this snippet and run it:

   ```js
   await Word.run(async (context) => {
     const paragraphs = context.document.body.paragraphs;
     paragraphs.load("items/text");
     await context.sync();
     const target = paragraphs.items[4];
     if (target.text !== expectedText) throw new Error("Conflict: " + target.text);
     const started = performance.now();
     target.getRange("Content").insertOoxml(flatOpc, "Replace");
     await context.sync();
     console.log(performance.now() - started);
   });
   ```

4. Check that the change appears without reopening, that one Undo removes it, and that no extra paragraph or style appears.
5. Save, then compare the file's parts with the original. Note whether the other `w14:paraId` values survived.
6. Repeat with `insertText` for a plain text change, and then on the Mac.

**Part B: a shared file**

1. Put the file in the test library. User 1 opens it in desktop Word with Script Lab. User 2 opens it in Word for the web and types steadily in paragraph 12.
2. Run the snippet 20 times on paragraph 5 with new text. Time how long each change takes to reach user 2.
3. Have user 2 edit paragraph 5 just before a run. The snippet must report a conflict once that edit has arrived.
4. Close both, reopen and check that every edit from both users is there.

**Part C: Excel through Graph**

1. Open a workbook in desktop Excel and Excel for the web as the two users.
2. In [Graph Explorer](https://learn.microsoft.com/en-us/graph/graph-explorer/graph-explorer-overview), signed in as a test user with `Files.ReadWrite`, create a session with `persistChanges` set to true and change one cell.
3. Record the response and when each user sees the cell. Then try replacing an open `.docx` and record whether the answer is 423.

**Go** if all edits survive, the conflict is caught, formatting is intact, and the other user sees a change within 10 seconds in 19 of 20 runs. **Stop** if any edit is lost, or if `insertOoxml` damages surrounding content and `insertText` cannot cover the useful cases.

Route 1 gets its own test only if unattended Word or PowerPoint editing turns out to be essential. The question is narrow: with *desktop* Word and Word for the web both open on a scratch file, does an outside upload made as a registered co-author survive both apps' next saves? One overwritten edit ends the route.

## Open decisions

1. Do steps 3 and 4 wait until after 4.2.0, as proposed, or does 4.2.0 wait for them?
2. Is reloading a changed file in Studio worth doing on its own?
