# Editing documents while people have them open

Status: research and proposal, January 2027. Nothing described here ships, and no Microsoft 365 tenant was used to write it.

The goal is for OfficeIMO to read and change a Word, Excel or PowerPoint file while several people have it open, with the changes appearing for them, and without an OfficeIMO server. The same work should answer [issue 5368](https://github.com/EvotecIT/OfficeIMO/issues/5368), which asks to see changes live in desktop Word.

Each claim about Microsoft 365 carries a label:

- **Documented**: in Microsoft's own documentation.
- **Observed**: reported by another project, not repeated here.
- **Measured**: run for this page.
- **Untested**: an expectation that needs the experiment below.

## Recommendation

1. **Build on an Office add-in (route 3).** It is the only documented route that covers all three apps, works in an open document on Windows, Mac and the web, and leaves merging to Office. OfficeIMO works out the change, the add-in applies it, and normal co-authoring carries it to everyone else. It also answers the issue, because it should not need SharePoint.
2. **Use the Microsoft Graph workbook API for Excel without an open app (route 2)**, if a five-minute check shows that its edits appear in an open workbook.
3. **Don't build an MS-FSSHTTP client now (route 1).** It is the only route where OfficeIMO would be a participant of its own in Word and PowerPoint, but SharePoint Online is not among the products the specification names. One project that tried it there saw Word for the web overwrite the outside save.
4. **Keep COM and AppleScript out of this repository (route 4).**

The main limit of this choice: for Word and PowerPoint, somebody must have the document open with the add-in running. Its edits belong to that person. An unattended service that joins as a sixth author is not possible through any documented Word or PowerPoint interface found here.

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

If the local bridge has a small documented message format, a COM client can use it from its own repository. That is the best place for the issue author's offer.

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

**Minimal change set.** Mostly there for Word and PowerPoint. [`OfficeOpcEditablePackage`](../Sources/OfficeIMO.Core/Internal/OpenXml/OfficeOpcEditablePackage.cs) copies untouched members with their compressed bytes. On `netstandard2.0` and `net472` they are recompressed, so the ZIP bytes differ. Excel splices in changed parts ([`ExcelDocument.Save.PackageSplice.cs`](../Sources/OfficeIMO.Excel/ExcelDocument.Save.PackageSplice.cs)), but a cell edit rewrote every sheet in all six workbooks tried. In the one inspected, an untouched sheet gained a default selection and a different XML header. That is worth fixing on its own. What is missing everywhere is a list of *what changed*: no engine can report "paragraph X, old text, new text" from an edit.

**Stable identity.**

- **Word** kept all 29 existing `w14:paraId` values. New body paragraphs get none. Ids are generated for comments ([`WordCommentIdentityState.cs`](../Sources/OfficeIMO.Word/WordCommentIdentityState.cs)) and made unique when documents are combined ([`WordDocumentMerge.Identifiers.cs`](../Sources/OfficeIMO.Word/WordDocumentMerge.Identifiers.cs)).
- **PowerPoint** keeps existing shape ids and `creationId` values and renews them on duplicates ([`PowerPointSlide.DuplicatePackageShape.cs`](../Sources/OfficeIMO.PowerPoint/PowerPointSlide.DuplicatePackageShape.cs)). The new text box had a shape id but no `creationId`.
- **Excel** kept the sheet's `xr:uid`. Cells have addresses, which move when someone inserts a row, so edits need a table, name or key.

**Co-authoring metadata.** Nothing writes an editors table, locks or revision knowledge. Route 3 doesn't need them. Route 1 needs all of them.

**Rebasing and three-way merge.**

- [`ProjectThreeWayMerge`](../Sources/OfficeIMO.Project/Analysis/ProjectThreeWayMerge.cs) is the only real one: ancestor, local and incoming, with typed conflicts, and it refuses rather than guesses. Its contract is the one to copy.
- [`WordDocumentComparer`](../Sources/OfficeIMO.Word/WordDocumentComparer/WordDocumentComparer.Structured.cs) compares two versions and produces redlines. It has no common ancestor and doesn't match body paragraphs by `paraId`. `WordDocument.Merge` joins documents and is something else.
- Excel and PowerPoint have no three-way merge.

**Reusable ideas from Google Workspace.** [`GoogleWorkspaceOperationPolicy`](../Sources/OfficeIMO.GoogleWorkspace/GoogleWorkspaceOperationPolicy.cs) already has an expected revision, `If-Match`, receipts and a separate error for a write whose outcome is unknown. [`GoogleDocsDiffPlan`](../Sources/OfficeIMO.Word.GoogleDocs/GoogleDocsDiffPlan.cs) uses a checkpoint to sort changes into local, remote and conflicting. [`GoogleWorkspaceChangeTracker`](../Sources/OfficeIMO.GoogleWorkspace/Sync/GoogleWorkspaceChangeTracker.cs) reads remote changes. Copy the shapes, not the Google types.

**What route 3 needs first:** a small internal list of edits per format, each with a target, the value it expects to find and the new value. The add-in applies an edit only if the target still holds the expected value, and otherwise reports a conflict. That avoids a general three-way merge for the first version.

## Where the code would live

- **Engines** gain only the edit list. They learn nothing about Microsoft 365.
- **The add-in and bridge** belong in this repository, as a thin host next to `OfficeIMO.Tool` and the browser tools.
- **Graph**, if wanted, belongs in its own `OfficeIMO.Microsoft365` package, like `OfficeIMO.GoogleWorkspace`.
- **An MS-FSSHTTP client** belongs in a separate project. It is a file-sync protocol with locks, sign-in and a changing service behind it, which is the same reason mail protocol clients stay out. CellBridge is the natural partner: it needs .NET 11 and the Open XML SDK today, while OfficeIMO targets .NET 10, .NET Standard 2.0 and .NET Framework 4.7.2 without that SDK. A dependency doesn't fit now; shared test results do. Kantor's AGPL code must not be used as a source.

## First experiment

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

Route 1 gets its own test only if unattended Word or PowerPoint editing turns out to be essential. The question is narrow: with *desktop* Word and Word for the web both open on a scratch file, does an outside upload made as a registered co-author survive both apps' next saves? CellBridge's client could answer that without writing any protocol code. It needs a token for the test tenant's SharePoint host, and so an app registration. One overwritten edit ends the route.

## Open decisions

1. Is it acceptable that Word and PowerPoint need one person with the add-in open, or is unattended editing a requirement?
2. Which test tenant, users and machines can run the experiment?
3. Should the first version run the engine inside the add-in, or start with the local bridge that the command line and MCP need?
4. Is a Graph package for Excel wanted, and may it have a sign-in dependency?
5. Should CellBridge's author be contacted about a shared SharePoint Online test?
6. Is the Studio reload worth doing on its own?
