# OfficeIMO.Email.Html

## Save a local HTML copy

```csharp
using OfficeIMO.Email;

EmailDocument document = EmailDocument.Load("message.msg");
EmailHtmlExportReport copy = document.SaveAsHtml("message.html", new EmailHtmlExportOptions { IncludeAttachments = true });
Console.WriteLine(copy.OutputPath);
Console.WriteLine(copy.AssetsDirectory);
```

The conversion selects HTML, then RTF, then plain text, removes active content, and blocks remote resources. Embedded attachments are extracted into a fresh companion resource directory, and supported image attributes, responsive sources, and CSS URLs are rewritten through the shared HTML resource policy. `IncludeAttachments` also saves regular files and adds download links. `Extraction` on the report keeps original names, logical attachment indexes, byte counts, and hashes; body and resource findings are the report's `Diagnostics`.

The copy retains the message body, sender, date, and To and Cc recipients at the path you choose. Appointments, tasks and contacts also list details such as the time, location, due date, addresses and phone numbers. HTML sanitization does not anonymize message content.

Keep the HTML file and its `.assets-<id>` directory together. HTML commits are atomic; `FileConflict` chooses between replacing (the default) and failing when the file exists. A replacement creates a fresh resource directory; earlier resource files survive cancellation or later failures and may be removed when no longer needed. Native email artifacts remain the appropriate choice when original message structure and format-specific metadata matter.

To produce a self-contained page without writing resource files, use `ToHtml` or save to a stream:

```csharp
using OfficeIMO.Email;

using EmailDocument document = EmailDocument.Load("message.msg");
string html = document.ToHtml();

using FileStream page = File.Create("message.html");
document.SaveAsHtml(page);
```

Embedded body resources, such as `cid:` images, become `data:` URIs, so the page is self-contained. They are read within the projection's resource budgets, and a read that exceeds them throws. Regular attachments are not included, so `IncludeAttachments` must stay off for a stream. The page keeps the same sanitization, Content-Security-Policy, and blocking of remote resources as the file copy. A stream save writes UTF-8 without a byte order mark and leaves the caller-owned stream open. The complete page also observes the shared untrusted HTML serialized-character boundary (`HtmlConversionLimits.MaxInputCharacters`, 72 MiB characters by default); this is separate from decoded resource read budgets. Output that would exceed it fails with `OfficeLimitExceededException` before the oversized serialized value is appended.

`OfficeIMO.Email.Html` is the optional HTML bridge for `OfficeIMO.Email`. It selects an HTML, RTF, or plain-text body once, applies the shared untrusted HTML policy, finds embedded resources by content ID, content location, absolute address or file name, and exposes a prepared `HtmlConversionDocument` to renderers and readers.

```powershell
dotnet add package OfficeIMO.Email.Html
```

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
EmailBodyProjectionResult projection = message.ProjectBody();
string safeHtml = projection.Html;
EmailBodyResource? logo = projection.ResolveResource("cid:logo@example.com");

if (logo is not null) {
    using FileStream output = File.Create("logo.bin");
    await logo.CopyToAsync(output);
}
```

For targeted image inspection and rewriting without creating a full body projection, use the bounded, network-free DOM view:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
EmailHtmlImageDocument images = EmailHtmlImageDocument.Parse(message.Body.Html ?? string.Empty);

foreach (EmailHtmlImageReference image in images.Images) {
    if (image.Source == "logo.png") {
        images.SetImageSource(image.Index, "cid:logo@example.com");
    }
}

string rewrittenHtml = images.ToHtml();
```

`Parse` accepts either an HTML fragment or a complete document. `Images` reports explicit `img[src]` attributes in document order, `SetImageSource` rewrites one stable index, and `ToHtml` preserves fragment-versus-document shape. This workflow does not open local files or download remote resources.

The styles of a message apply to the whole page its HTML is placed in, so inserted directly it can restyle or cover your own content. Show it in a sandboxed `iframe` instead:

```csharp
using System.Net;
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
string safeHtml = message.ProjectBody().Html;
string frame = "<iframe sandbox=\"\" title=\"Message\" srcdoc=\"" + WebUtility.HtmlEncode(safeHtml) + "\"></iframe>";
```

An empty `sandbox` also blocks scripts, forms and links that open outside the frame. Add `allow-popups` if links should open in a new tab, and leave out `allow-scripts` and `allow-same-origin`.

Remote resources are blocked by default. Selecting `AllowByConsumerResolver` only retains eligible HTTP(S) references; this package never downloads them. Attachment content remains operation-scoped and is opened only through bounded resource reads.

Set `IncludeResourceReferences` to `false` to exclude resource URLs from projected markup through the shared URL policy. `MaxBodySourceCharacters` optionally checks the selected original body before HTML encoding, RTF reading or plain-text fallback; shared HTML limits separately bound the generated projection.

`EmailBodyProjectionOptions` bounds each projection by indexed resource count, bytes per resource, and declared or read bytes across all resources. The defaults are 128 resources, 128 MiB per resource, and 256 MiB per projection. `OpenReadStream`, `CopyTo`, and their asynchronous counterparts let consumers process content without first allocating another full byte array. Repeated reads share the projection-wide budget. Body-only consumers can set `IncludeResources` to `false` to avoid indexing attachments.

`OfficeIMO.Email.Pdf` uses the prepared HTML and resource index for rendering. `OfficeIMO.Reader.Email` uses the same projection before producing safe text or Markdown, so those adapters do not choose bodies, sanitize markup, or resolve embedded resources independently.

The core `OfficeIMO.Email` package does not depend on HTML libraries. Install this bridge only when safe HTML, RTF fallback, resource resolution, rendering, or Markdown projection is needed. The dependency footprint is `OfficeIMO.Email`, `OfficeIMO.Html`, and `OfficeIMO.Html.Rtf`.

## Plain text

`ToPlainText` returns the text of a message, whether it has a plain-text, HTML or RTF body:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
Console.WriteLine(message.ToPlainText());
```

The plain-text body goes first. An empty one, which some programs send next to the HTML, is ignored. Links keep their text, not
their address. A message without a body gives an empty string, and a body above the limits throws `OfficeLimitExceededException`,
so text is never cut off without notice.

For indexing, `CreateIndexText` returns the same text with recognized quote and signature regions, and cuts it off at a limit
instead:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
EmailIndexTextResult index = message.CreateIndexText(new EmailIndexTextOptions {
    ExcludeQuotes = true,
    ExcludeSignatures = true
});
string textForSearch = index.SelectedText;
string fullBodyText = index.FullText;
```

Exclusions are opt-in. Region offsets refer to `FullText`, with reasons for plain-text quote prefixes, the `-- ` signature separator, HTML blockquotes, and supported mail-client quote/signature classes. Unclassified text does not establish authorship. The projection prefers the plain-text alternative by default, never opens attachments, rejects selected source bodies above `MaxSourceCharacters` (2 Mi characters by default), and clips projected text at `MaxTextCharacters` (256 Ki characters) without splitting a Unicode surrogate pair. `MaxProjectionCharacters` separately bounds generated HTML after text encoding or RTF conversion at 16 Mi characters. `Truncated` and `Diagnostics` report omitted text; the returned full text is still subject to that bound. A missing body produces empty indexing text and a diagnostic.

Use `ReplyAsHtml`, `ReplyAllAsHtml` and `ForwardAsHtml` for drafts with a rich quotation and a plain-text alternative:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
EmailCompositionResult reply = message.ReplyAllAsHtml(new EmailAddress("me@example.com"), "Thanks for the update.");
reply.Document.Save("reply.eml");
```

Both alternatives say who wrote the original and when, or list its details in a forward. `QuoteHeader` and `Wording` change that,
as described for `OfficeIMO.Email`. In the HTML everything the original supplies is encoded and isolated, so a right-to-left name
does not reorder the line, and the quotation keeps the direction the original declares.

The core composer owns recipients, own-address exclusions and threading. Authored text is HTML-encoded, and original markup passes through the shared untrusted policy. Automatic meta-refresh navigation is removed by the mail safety projection. The quotation omits resource references, images, media, form controls and styles; a diagnostic says so. Set `IncludeAttachments` to forward the attachments too; inline pictures then become ordinary attachments. An oversized rich quotation becomes bounded text instead of partially clipped markup. `EmailHtmlCompositionOptions` has the quotation and threading settings of a plain-text reply, `MaxSourceCharacters` bounds the original body, and `MaxProjectionCharacters` separately bounds generated HTML. Missing bodies are not quoted. The result is an independent draft; saving it does not send mail.

For a plain-text share copy, `CreateHtmlShareCopy` applies indexing before the core field-selection policy:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
EmailHtmlShareCopyResult share = message.CreateHtmlShareCopy(new EmailShareCopyOptions { ReplacementSubject = "Shared discussion" },
    new EmailIndexTextOptions { ExcludeQuotes = true, ExcludeSignatures = true });
share.Copy.Document.Save("share.eml");
```

The result records the selected body representation, truncation, diagnostic codes and explicitly removed
concealment findings without returning original text or finding previews. An explicit `ReplacementBodyText`
bypasses body projection. Recognized quote/signature exclusions are heuristics and do not establish authorship.
Indexing does not remove every form of CSS-concealed text.

For an AI or indexing view, choose `EmailConcealedTextPolicy.ExcludeRemovable` explicitly:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
EmailBodyProjectionResult view = message.ProjectBody(new EmailBodyProjectionOptions {
        IncludeResources = false,
        ConcealedTextPolicy = EmailConcealedTextPolicy.ExcludeRemovable
    });
EmailBodyContentSafetyReport? evidence = view.ContentSafety;

EmailIndexTextResult index = message.CreateIndexText(new EmailIndexTextOptions {
        ConcealedTextPolicy = EmailConcealedTextPolicy.ExcludeRemovable
    });
```

This policy omits exact physical HTML concealment findings the shared HTML owner can remove. Unicode-only
evidence and non-primary metadata such as image descriptions remain intact.
Report-only concealment remains in the view with a warning. An HTML body whose inspection fails or exceeds the
source/finding limits is replaced by an omission notice. `Preserve` is the default; use `InspectContentSafety = true`
to collect evidence while retaining content. These operations leave the original message and attachments intact.

`ContentSafety` records selected-body instruction signals, concealment counts, omission/retention and inspection
completion without returning private previews or decoded payloads. Instruction inspection covers one million
source characters and one layer of printable UTF-8 Base64. The decoding work budget of 32 candidates and 32,768
decoded characters is shared across visible text, concealed text and supported metadata in the selected body.
Wrapped tokens, their constituent segments and Unicode format characters are inspected without rewriting source text. Further
encodings, unsupported CSS and arbitrary obfuscation remain outside these heuristics; no findings is not a trust verdict.

To search the text of HTML bodies in a store, set `new EmailStoreHtmlBodyTextProjector(EmailConcealedTextPolicy.ExcludeRemovable)`
as `EmailStoreQuery.BodyTextProjector`. The projector uses this same indexing owner. Its policy identity
is bound into continuation checkpoints, so a checkpoint cannot resume under a different projection policy.
Bodies above 2,097,152 source characters produce incomplete inspection evidence and an item error.
Search diagnoses and skips those items when `ContinueOnError` is enabled; other items remain searchable.

Inspect the original HTML with `OfficeIMO.Html.HtmlContentSafety.Inspect`, review its findings, and pass
an `OfficeIMO.ContentSafety.OfficeContentCleanupSelection` containing the chosen finding IDs as
`cleanupSelection` to remove those exact findings before projection. This uses the shared content-safety
owner and leaves the original body unchanged. Review retained text and selected attachment payloads before
sharing; this operation does not promise complete anonymization or retain original integrity assurance.

`InspectHtml` on an artifact opened with `EmailDataArtifact.Open("message.eml")` combines the core mail-data report with inspection of the
original HTML through `HtmlContentSafety` and the shared email body's active-content policy. It reports concealed
text mechanisms and instruction-like risk classifications, plus counts of blocked elements and event-handler
attributes. Finding text, hashes and previews are omitted. The original body is left intact; no resource is fetched.

The HTML source is bounded to one million UTF-16 units by default. `HtmlInspectionStatus` distinguishes a completed
inspection from an oversized body, an unavailable inspection (including engine finding limits), a missing HTML
body and catalog-only inspection. Finding samples that reach their bound remain explicit. A completed HTML
inspection is not a malware verdict or proof that all content is safe. `BodyContentSafety` separately reports the
selected HTML, RTF or plain-text body's bounded instruction evidence, including inline Base64; it does not qualify
all MIME alternatives or unselected store items. Cancellation is observed before and after shared synchronous passes.

## Check links and hidden text

`EmailHtmlInspector` reads links and hidden text from an HTML body for `message.ExplainAsync` in `OfficeIMO.Email`. It parses
the body with the OfficeIMO HTML engine, loads nothing and has fixed limits.

```csharp
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("received.eml");
EmailExplanation explanation = await message.ExplainAsync(new EmailExplanationOptions { HtmlInspector = new EmailHtmlInspector() });
```

The finding codes are listed in the `OfficeIMO.Email` README.
