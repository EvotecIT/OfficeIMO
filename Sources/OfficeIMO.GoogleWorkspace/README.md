# OfficeIMO.GoogleWorkspace - Google Workspace sessions, Drive and sync

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.GoogleWorkspace)](https://www.nuget.org/packages/OfficeIMO.GoogleWorkspace)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.GoogleWorkspace?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.GoogleWorkspace)

`OfficeIMO.GoogleWorkspace` contains the dependency-light credential, session, transport, retry, scope, diagnostics, Drive-location, and translation-report contracts shared by the OfficeIMO Google Docs, Sheets, and Slides packages, plus the typed Google Drive client and Drive change tracking with plan/apply synchronization.

## Explicit mutation policy

Non-safe Google requests are blocked unless the session names the expected account, supplies an operation-policy provider, and records every outcome through a receipt sink. The policy captures scopes, target, expected revision decision, retry count and total elapsed-time deadline, rate-limit behavior, and the caller's data-loss decision. Provider-verified grant supersets may satisfy a narrower adapter request, while the policy and receipt continue to record only the exact scopes required by that operation. Targets retain allowlisted operation-defining query values such as Drive parent changes while redacting or excluding sensitive and non-semantic values. Transport-known destructive operations such as DELETE are refused unless the policy explicitly accepts the named loss. When any guarded mutation loses the connection or times out before final response headers arrive, the transport records `IsOutcomeAmbiguous` and throws `GoogleWorkspaceAmbiguousMutationException`; reconcile its receipt target and request identifier before retrying. This applies in the dependency-light HTTP owner, so Docs, Sheets, Slides, Drive, and optional SDK adapters cannot bypass it accidentally.

Translation preflight defaults to `FailOnErrors`. Select `FailOnWarnings` when every lossy projection must be accepted by diagnostic code before mutation; a named accepted diagnostic remains explicit and reviewable.

Drive offers stream/file durable transfer APIs. `UploadResumableStreamAsync` and `UploadResumableFileAsync` persist the sensitive upload-session checkpoint after initiation and every confirmed chunk, query Google before resuming, reconcile ambiguous outcomes, and verify that the local source did not change. `DownloadToFileAsync` uses ranged reads and binds its checkpoint to file id, Drive version, size, destination identity, and the hash of committed bytes; after a crash it verifies the checkpointed prefix and discards only an uncheckpointed tail. Protect upload checkpoint values like credentials; their `ToString()` representation is redacted and policy/receipt targets use a stable SHA-256 session identifier.

## Install

```powershell
dotnet add package OfficeIMO.GoogleWorkspace
```

## Quick start

```csharp
using OfficeIMO.GoogleWorkspace;

var receipts = new List<GoogleWorkspaceOperationReceipt>();
var options = new GoogleWorkspaceSessionOptions {
    ApplicationName = "OfficeIMO Samples",
    ExpectedAccount = "service-account@project.iam.gserviceaccount.com",
    DefaultDriveId = "shared-drive-id",
    DefaultFolderId = "reports-folder-id",
    MaxRetryCount = 5,
    RetryBaseDelay = TimeSpan.FromMilliseconds(250),
    RetryMaxDelay = TimeSpan.FromSeconds(10),
    MaxRetryElapsedTime = TimeSpan.FromMinutes(2),
    RequestTimeout = TimeSpan.FromSeconds(120),
    OperationReceiptSink = receipts.Add,
};
options.OperationPolicyProvider = context => {
    string expectedRevision = context.RevisionPreconditionKind switch {
        GoogleWorkspaceRevisionPreconditionKind.ResourceAbsentCreate => GoogleWorkspaceOperationPolicy.ResourceAbsentForCreateRevision,
        GoogleWorkspaceRevisionPreconditionKind.PayloadRevision => context.AdapterExpectedRevision!,
        GoogleWorkspaceRevisionPreconditionKind.ResumableSessionState => context.AdapterExpectedRevision!,
        GoogleWorkspaceRevisionPreconditionKind.Unavailable => GoogleWorkspaceOperationPolicy.ExplicitlyUnversionedRevision("API exposes no conditional revision"),
        _ => "\"observed-google-etag\"", // sent as If-Match
    };
    // Secure baseline: destructive or deliberately unversioned mutations stay blocked.
    // Applications should accept only specifically approved operations and targets here.
    bool acceptsLoss = false;
    return new GoogleWorkspaceOperationPolicy(
        options.ExpectedAccount!,
        context.RequiredScopes,
        context.Target,
        expectedRevision,
        context.MaxRetryCount,
        context.MaxRetryElapsedTime,
        context.RateLimitPolicy,
        acceptsLoss ? GoogleWorkspaceDataLossDecision.AcceptSpecifiedLoss : GoogleWorkspaceDataLossDecision.RejectPotentialLoss,
        acceptsLoss ? "application-approved operation and target" : null);
};

var credentialSource = GoogleServiceAccountCredentialSource.FromFile(
    "service-account.json", options);
var session = new GoogleWorkspaceSession(credentialSource, options);
```

Raw static tokens remain useful for reads. For mutations, use the service-account source or a delegate that
returns `GoogleWorkspaceAccessToken.FromVerifiedCredential` only after checking provider-issued account and
scope evidence; a caller-entered account label or requested scope is not credential proof.

## What it provides

- `IGoogleWorkspaceCredentialSource` for application-owned OAuth or service-account token acquisition.
- `StaticAccessTokenCredentialSource`, `DelegateGoogleWorkspaceCredentialSource`, and `GoogleServiceAccountCredentialSource`.
- `GoogleWorkspaceSession` and `GoogleWorkspaceSessionOptions`.
- `GoogleDriveFileLocation` for folder, shared-drive, and existing-file targeting.
- `TranslationReport`, `TranslationNotice`, preflight, conflict/export exceptions, cancellation exceptions, and log-ready diagnostic entries.
- Safety-aware retries, normalized Google API failures with a `FailureKind`, request timeouts, and diagnostic correlation through `GoogleWorkspaceSessionOptions.DiagnosticSink`.
- Minimum-scope catalogs for Docs, Sheets, Slides, and Drive operations.

## Service account shortcut

```csharp
var sessionOptions = new GoogleWorkspaceSessionOptions {
    SubjectUser = "analyst@example.com",
    UseDomainWideDelegation = true,
    DefaultFolderId = "reports-folder-id",
};

var credentialSource = GoogleServiceAccountCredentialSource.FromFile(
    "service-account.json",
    sessionOptions);

var session = new GoogleWorkspaceSession(credentialSource, sessionOptions);
```

For a Google endpoint that exposes no usable conditional revision precondition, call
`GoogleWorkspaceOperationPolicy.ExplicitlyUnversionedRevision(reason)` and pair it with
`AcceptSpecifiedLoss` plus a named accepted-loss description. The receipt then records that the mutation was
deliberately unguarded instead of presenting an observed version as an enforced precondition.
For Docs and Slides write-control payloads, `AdapterExpectedRevision` is the exact revision already embedded by
the adapter; return that same value so the transport can reject a mismatched policy before sending the request.

This shortcut is sufficient for read-only calls. Add the explicit mutation policy and receipt sink shown above before creating, updating, or deleting cloud resources.

## Google Drive

The `OfficeIMO.GoogleWorkspace.Drive` namespace covers file and folder metadata, the caller's capabilities on a file, shared-drive validation, copy/move/delete, permissions, comments and replies, revisions, change tokens, import/export format discovery, downloads and exports with progress reporting, multipart and resumable uploads, and temporary public-content leases with cleanup reporting. DELETE operations require a policy that explicitly accepts the named data loss; durable downloads verify and truncate only uncheckpointed crash tails, and resumable uploads revalidate their seekable source before reporting success.

Callers provide a `GoogleWorkspaceSession`; applications remain responsible for OAuth consent, credentials, and choosing scopes appropriate to the files they manage.
Durable transfers are stream/file based. Persist `GoogleDriveResumableUploadCheckpoint.Value` after every callback and protect it like a credential because it contains Google's upload-session URI. Resumable session initiation and chunks produce action receipts with adapter-attested session state; a create receipt is recorded only after Google confirms the completed file. `GoogleDriveDownloadCheckpoint` is non-secret and binds a partial destination to the Drive file version, size, path identity, and committed-content hash. Guarded downloads exclusively create a new regular destination, retain the verified handle during transfer, and reject replaced resume targets. Both resume paths reconcile remote state before continuing and reject changed local or remote inputs.

## Synchronization

The synchronization types (`OfficeIMO.GoogleWorkspace.Sync` namespace) provide the cross-format synchronization mechanics shared by the Google Docs, Sheets, and Slides translators. It consumes Drive change feeds and executes explicit mutation plans; it does not store document content or choose merge policy for an application.

### Track user and shared-drive changes

```csharp
using OfficeIMO.GoogleWorkspace;
using OfficeIMO.GoogleWorkspace.Sync;

var session = new GoogleWorkspaceSession(credentialSource);
using var tracker = new GoogleWorkspaceChangeTracker(session);

GoogleWorkspaceSyncCheckpoint checkpoint = await tracker.InitializeAsync(
    new[] { "shared-drive-id" });

// Persist checkpoint. On the next run:
var options = new GoogleWorkspaceChangeReadOptions();
options.SharedDriveIds.Add("shared-drive-id");
GoogleWorkspaceChangeReadResult changes = await tracker.ReadAsync(checkpoint, options);

foreach (GoogleWorkspaceTrackedChange item in changes.Changes) {
    Console.WriteLine($"{item.Source.Key}: {item.Change.FileId}");
}

// Persist only after processing the returned changes successfully.
checkpoint = changes.NextCheckpoint;
```

Each source is paged to completion. Its token advances only when that source succeeds; a failed shared-drive feed keeps its old token while completed sources can advance. A newly added shared drive is initialized at its current cursor and does not invent historical changes.

The checkpoint intentionally contains only the user cursor, per-shared-drive cursors, and optional stable source/file identity plus revision evidence. Applications remain responsible for durable storage, content, schedules, and conflict policy.

### Review, dry-run, and apply

Map a Docs, Sheets, or Slides diff plan into stable shared items, then dry-run it before mutation:

```csharp
var policy = new GoogleWorkspaceOperationPolicy(
    account: "automation@example.com",
    scopes: new[] { GoogleWorkspaceScopeCatalog.DriveFile },
    target: "drive://sync-root",
    expectedRevision: "version-42",
    maxRetryCount: 3,
    maxRetryElapsedTime: TimeSpan.FromMinutes(2),
    rateLimitPolicy: GoogleWorkspaceRateLimitPolicy.HonorRetryAfter,
    dataLossDecision: GoogleWorkspaceDataLossDecision.AcceptSpecifiedLoss,
    acceptedLoss: "chart-1 may be rasterized");

GoogleWorkspaceSyncPlan plan = GoogleWorkspaceSyncPlan.Create(new[] {
    new GoogleWorkspaceSyncItem("summary!A1", GoogleWorkspaceSyncItemKind.SourceChange,
        "sheet/Summary/cell/1:1", "The local value changed.",
        targetResource: "drive://spreadsheet-id/summary!A1", expectedRevision: "version-42",
        googleFileId: "spreadsheet-id"),
    new GoogleWorkspaceSyncItem("chart-1", GoogleWorkspaceSyncItemKind.LossyAction,
        "sheet/Summary/chart/1", "This chart requires a raster fallback.",
        targetResource: "drive://spreadsheet-id/chart-1", expectedRevision: "version-42",
        googleFileId: "spreadsheet-id")
}, policy);

GoogleWorkspaceSyncApplyResult preview = await GoogleWorkspaceSyncExecutor.ApplyAsync(
    plan,
    (item, cancellationToken) => ApplyItemAsync(item, cancellationToken));

var applyOptions = new GoogleWorkspaceSyncApplyOptions { DryRun = false };
applyOptions.ApprovedLossyItemIds.Add("chart-1");
GoogleWorkspaceSyncApplyResult applied = await GoogleWorkspaceSyncExecutor.ApplyAsync(
    plan,
    (item, cancellationToken) => ApplyItemAsync(item, cancellationToken),
    applyOptions,
    cancellationToken);
```

Conflicts are never sent to the operation. Lossy actions require both an `AcceptSpecifiedLoss` plan policy and approval by stable item ID; either guard can refuse the mutation. Every item returns `Planned`, `Applied`, `Conflict`, `ApprovalRequired`, `Failed`, `Skipped`, or `Canceled` with a `GoogleWorkspaceSyncDecisionReceipt`; actual HTTP mutation receipts remain owned by the configured session receipt sink. Cancellation can return the already-applied partial result.

## Boundaries

- This package owns shared Google Workspace plumbing.
- Word/Google Docs translation belongs in `OfficeIMO.Word.GoogleDocs`.
- Excel/Google Sheets translation belongs in `OfficeIMO.Excel.GoogleSheets`.
- PowerPoint/Google Slides translation belongs in `OfficeIMO.PowerPoint.GoogleSlides`.
- Drive resources live in the `OfficeIMO.GoogleWorkspace.Drive` namespace; change-feed consumption and plan/apply live in `OfficeIMO.GoogleWorkspace.Sync`. Docs, Sheets, and Slides diff planners own format-specific comparison and fidelity classification.
- The application owns checkpoint persistence, selection and approval UI, schedules, and the actual mutation callback.
- Applications own consent and credential policy. `OfficeIMO.GoogleWorkspace.Auth.GoogleApis` is an optional adapter when an application already uses the Google client SDK.

## Related packages

- [OfficeIMO.GoogleWorkspace.Auth.GoogleApis](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.GoogleWorkspace.Auth.GoogleApis/README.md)
- [OfficeIMO.Word.GoogleDocs](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Word.GoogleDocs/README.md)
- [OfficeIMO.Excel.GoogleSheets](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Excel.GoogleSheets/README.md)
- [OfficeIMO.PowerPoint.GoogleSlides](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.PowerPoint.GoogleSlides/README.md)

## Targets and license

- Targets: `netstandard2.0`, `net10.0`, plus `net472` on Windows.
- License: MIT.
- Repository: [EvotecIT/OfficeIMO](https://github.com/EvotecIT/OfficeIMO)

## Dependency footprint

- **External:** `System.Text.Json` plus platform HTTP and cryptography; no Google client SDK.
- **OfficeIMO:** Credential abstractions, sessions, retry, Drive placement, failures, and translation reports are first-party.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.
