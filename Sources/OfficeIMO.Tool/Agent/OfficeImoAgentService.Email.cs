using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    private AgentInspectResult InspectEmailStore(
        AgentSourceRegistration source,
        int maxCharacters,
        CancellationToken cancellationToken) {
        using EmailStore session = EmailStore.Open(
            source.Path,
            CreateEmailStoreOptions(),
            _pathPolicy.OpenFile,
            cancellationToken);
        int folderSampleLimit = Math.Min(
            session.Folders.Count,
            Math.Max(1, maxCharacters / 128));
        var folders = session.Folders
            .Take(folderSampleLimit)
            .Select(folder => new AgentFolderSummary {
                Id = folder.Id.Value,
                ParentId = folder.ParentId?.Value,
                Name = AgentJson.Limit(folder.Name, 192),
                ItemCount = folder.ItemCount,
                AssociatedItemCount = folder.AssociatedItemCount,
                SpecialKind = folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Unknown
                    ? null
                    : folder.SpecialFolderKind.ToString()
            })
            .ToList();
        int declaredItems = session.Folders.Sum(folder => folder.ItemCount ?? 0);
        return new AgentInspectResult {
            SourceId = source.SourceId,
            Path = source.Path,
            Kind = "emailStore",
            Format = session.Format.ToString(),
            LengthBytes = source.LengthBytes ?? session.SourceLength,
            Title = AgentJson.Limit(session.DisplayName, 256),
            Preview = session.Folders.Count + " folders; " + declaredItems + " declared items",
            FolderCount = session.Folders.Count,
            DiagnosticCount = session.Diagnostics.Count,
            Folders = folders,
            Truncated = folderSampleLimit < session.Folders.Count,
            Diagnostics = session.Diagnostics
                .Take(5)
                .Select(diagnostic => new AgentDiagnosticSummary {
                    Code = AgentJson.Limit(diagnostic.Code, 96),
                    Severity = diagnostic.Severity.ToString(),
                    Message = AgentJson.Limit(diagnostic.Message, 256)
                })
                .ToList()
        };
    }

    private AgentSearchResult SearchEmailStore(
        AgentSourceRegistration source,
        string? query,
        string? subject,
        string? sender,
        string? folderId,
        DateTimeOffset? since,
        DateTimeOffset? before,
        bool? hasAttachments,
        bool? isRead,
        bool includeDescendants,
        int take,
        int cursor,
        CancellationToken cancellationToken) {
        string? subjectFilter = string.IsNullOrWhiteSpace(subject) ? query : subject;
        using EmailStore session = EmailStore.Open(
            source.Path,
            CreateEmailStoreOptions(),
            _pathPolicy.OpenFile,
            cancellationToken);
        ValidateReadStateFilter(session, isRead);
        int requested = checked(cursor + take + 1);
        var emailQuery = new EmailStoreQuery {
            Scope = { FolderId = FolderScope(folderId), IncludeDescendants = includeDescendants },
            SubjectContains = subjectFilter, SenderContains = sender, Since = since, Before = before,
            HasAttachments = hasAttachments, IsRead = isRead, MaxItemsScanned = 10_000, MaxResults = requested,
            ContinueOnError = false
        };
        EmailStoreSearchReport report = session.Search(emailQuery, cancellationToken: cancellationToken);
        EmailStoreSearchResult[] page = report.Results
            .Skip(cursor)
            .Take(take + 1)
            .ToArray();
        bool hasMore = page.Length > take;
        if (page.Length > take) page = page.Take(take).ToArray();
        var hits = page.Select(result => new AgentSearchHit {
            Id = AgentOpaqueId.Encode("mail", result.Reference.Id.Value),
            Title = AgentJson.Limit(result.Summary.Subject, 192),
            Snippet = AgentJson.Limit(CreateEmailSummary(result.Summary), 320),
            Sender = AgentJson.Limit(
                result.Summary.From?.ToString() ?? result.Summary.Sender?.ToString(),
                192),
            Timestamp = result.Summary.ReceivedAt ?? result.Summary.SentAt,
            FolderId = result.Reference.FolderId.Value
        }).ToList();
        return new AgentSearchResult {
            SourceId = source.SourceId,
            Query = AgentJson.Limit(query ?? subject, 256),
            Returned = hits.Count,
            NextCursor = hasMore ? cursor + hits.Count : null,
            Truncated = hasMore || report.StoppedAtItemLimit,
            ItemsScanned = report.ItemsScanned,
            ScanLimitReached = report.StoppedAtItemLimit,
            Results = hits
        };
    }

    // Without this, a filter that no message can match would look like an empty mailbox.
    private static void ValidateReadStateFilter(EmailStore session, bool? isRead) {
        if (isRead.HasValue && session.Format == EmailStoreFormat.Nsf)
            throw new AgentUsageException("The read-state filter is not available for NSF databases, because their read state is not read.");
    }

    private AgentFetchResult FetchEmailStoreItem(
        AgentSourceRegistration source,
        string itemId,
        string id,
        int cursor,
        CancellationToken cancellationToken) {
        OfficeDocumentReader reader = CreateReader();
        ReaderEmailStoreItemResult item = reader.ReadEmailStoreItem(
            source.Path,
            itemId,
            new ReaderOptions {
                MaxChars = DefaultFetchOutputCharacters,
                ComputeHashes = false,
                OpenFile = _pathPolicy.OpenFile
            },
            new ReaderEmailStoreOptions {
                ConcealedTextPolicy = EmailConcealedTextPolicy.ExcludeRemovable,
                StoreOptions = CreateEmailStoreOptions(),
                ItemReadOptions = new EmailStoreItemReadOptions {
                    Parts = AgentEmailParts,
                    PreferStreamingAttachmentContent = true
                },
                MaxItems = 1,
                StreamAttachmentContent = true,
                ComputeSourceHash = false
            },
            cancellationToken);
        string content = string.Join(
            "\n\n",
            item.Chunks
                .Select(chunk => chunk.Markdown ?? chunk.Text)
                .Where(value => !string.IsNullOrWhiteSpace(value)));
        if (cursor > content.Length) {
            throw new AgentUsageException("Fetch cursor is beyond the available content.");
        }
        var metadata = new List<AgentMetadataSummary>();
        AddMetadata(metadata, "subject", item.Summary?.Subject);
        AddMetadata(metadata, "from", item.Summary?.From?.ToString());
        AddMetadata(metadata, "sender", item.Summary?.Sender?.ToString());
        AddMetadata(metadata, "messageId", item.Summary?.MessageId);
        AddMetadata(metadata, "receivedAt", item.Summary?.ReceivedAt?.ToString("O"));
        AddMetadata(metadata, "sentAt", item.Summary?.SentAt?.ToString("O"));
        AddMetadata(metadata, "hasAttachments", item.Summary?.HasAttachments?.ToString());
        AddMetadata(metadata, "folderId", item.Reference.FolderId.Value);
        return new AgentFetchResult {
            ContentSafety = AgentContentSafetySummary.FromDiagnostics(item.Diagnostics.Select(value => value.Code)),
            SourceId = source.SourceId,
            Id = id,
            Kind = item.Summary?.OutlookItemKind.ToString() ?? "email",
            Title = AgentJson.Limit(item.Summary?.Subject, 192),
            Content = content.Substring(cursor),
            ContentLength = content.Length,
            Metadata = metadata,
            Diagnostics = item.Diagnostics.Take(5).Select(diagnostic => new AgentDiagnosticSummary {
                Code = AgentJson.Limit(diagnostic.Code, 96),
                Severity = diagnostic.Severity.ToString(),
                Message = AgentJson.Limit(diagnostic.Message, 256)
            }).ToList()
        };
    }

    internal static EmailStoreReaderOptions CreateEmailStoreOptions(long maxDecodedPropertyBytes = 128L * 1024 * 1024) =>
        new() {
            RetainAttachmentContent = false,
            MaxDecodedPropertyBytes = maxDecodedPropertyBytes,
            MaxItems = 1_000_000,
            MaxTotalAttachmentBytes = 64L * 1024 * 1024
        };

    private static string CreateEmailSummary(EmailStoreItemSummary summary) {
        var parts = new List<string>();
        if (!string.IsNullOrWhiteSpace(summary.Subject)) parts.Add(summary.Subject!);
        if (summary.From != null) parts.Add("From: " + summary.From);
        DateTimeOffset? timestamp = summary.ReceivedAt ?? summary.SentAt;
        if (timestamp.HasValue) parts.Add(timestamp.Value.ToString("O"));
        if (summary.HasAttachments == true) parts.Add("Has attachments");
        return string.Join(" | ", parts);
    }

    private static void AddMetadata(
        ICollection<AgentMetadataSummary> metadata,
        string name,
        string? value) {
        if (string.IsNullOrWhiteSpace(value)) return;
        metadata.Add(new AgentMetadataSummary {
            Name = name,
            Value = AgentJson.Limit(value, 256)
        });
    }

    // An omitted or blank folder searches the whole mailbox.
    private static EmailStoreFolderId? FolderScope(string? folderId) =>
        EmailStoreFolderId.TryParse(folderId, out EmailStoreFolderId id) ? id : null;
}
