namespace OfficeIMO.Email.Store;

/// <summary>Checked copy of a query, so that changing the query cannot affect a search that has started.</summary>
internal sealed class EmailStoreSearchPlan {
    private readonly EmailStoreQuery _query;
    private readonly string? _projectorIdentity;

    internal EmailStoreSearchPlan(EmailStoreQuery query) {
        ArgumentNullException.ThrowIfNull(query);
        _query = query.Clone();
        if (_query.Since > _query.Before) throw new ArgumentException("The query start must not be later than its end.", nameof(query));
        if (_query.Scope.FolderId is { IsEmpty: true }) throw new ArgumentException("The folder identifier cannot be empty.", nameof(query));
        if (string.IsNullOrWhiteSpace(_query.SubjectContains)) _query.SubjectContains = null;
        if (string.IsNullOrWhiteSpace(_query.SenderContains)) _query.SenderContains = null;
        Terms = NormalizeTerms(_query.Terms);
        Sort = CompleteSort(_query.Sort);
        if (Terms.Count > 0) {
            if (_query.TextFields == EmailStoreTextFields.None || (_query.TextFields & ~EmailStoreTextFields.All) != 0) {
                throw new ArgumentException("A text search needs at least one known text field.", nameof(query));
            }
            if (!Enum.IsDefined(typeof(EmailSearchMatchMode), _query.MatchMode)) {
                throw new ArgumentException("The match mode is unknown.", nameof(query));
            }
            _projectorIdentity = _query.BodyTextProjector?.Identity;
            if (_query.BodyTextProjector != null && (string.IsNullOrWhiteSpace(_projectorIdentity) || _projectorIdentity!.Length > 256)) {
                throw new ArgumentException("Body projection requires a stable policy identity of at most 256 characters.", nameof(query));
            }
        }
        Signature = CreateSignature();
    }

    internal EmailStoreScope Scope => _query.Scope;
    internal IReadOnlyList<string> Terms { get; }
    /// <summary>Requested order with the folder and item identifiers that make it unique, or empty for store order.</summary>
    internal IReadOnlyList<EmailStoreSort> Sort { get; }
    internal EmailStoreTextFields TextFields => _query.TextFields;
    internal EmailSearchMatchMode MatchMode => _query.MatchMode;
    internal int SnippetCharacters => _query.SnippetCharacters;
    internal IEmailStoreBodyTextProjector? BodyTextProjector => _query.BodyTextProjector;
    internal long MaxDecodedPropertyBytesPerItem => _query.MaxDecodedPropertyBytesPerItem;
    internal int MaxSearchableCharactersPerItem => _query.MaxSearchableCharactersPerItem;
    internal int MaxItemsScanned => _query.MaxItemsScanned;
    internal int MaxResults => _query.MaxResults;
    internal EmailStoreSearchCheckpoint? ContinueFrom => _query.ContinueFrom;
    internal bool ContinueOnError => _query.ContinueOnError;
    internal bool Resumable => _query.Resumable || ContinueFrom != null;
    internal string Signature { get; }

    internal bool Matches(EmailStoreQueryRow row) {
        EmailStoreItemSummary summary = row.Summary;
        if (_query.ItemKind.HasValue && summary.OutlookItemKind != _query.ItemKind.Value) return false;
        if (_query.SubjectContains != null && !Contains(summary.Subject, _query.SubjectContains)) return false;
        if (_query.SenderContains != null && !AddressContains(summary.From, _query.SenderContains) &&
            !AddressContains(summary.Sender, _query.SenderContains)) return false;
        DateTimeOffset? timestamp = summary.ReceivedAt ?? summary.SentAt;
        if (_query.Since.HasValue && (!timestamp.HasValue || timestamp.Value < _query.Since.Value)) return false;
        if (_query.Before.HasValue && (!timestamp.HasValue || timestamp.Value >= _query.Before.Value)) return false;
        if (_query.HasAttachments.HasValue && summary.HasAttachments != _query.HasAttachments) return false;
        if (_query.IsRead.HasValue && summary.IsRead != _query.IsRead) return false;
        return _query.Filter == null || _query.Filter.Evaluate(row);
    }

    internal int Compare(EmailStoreQueryRow left, EmailStoreQueryRow right) {
        foreach (EmailStoreSort sort in Sort) {
            int result = sort.Compare(left, right);
            if (result != 0) return result;
        }
        return 0;
    }

    private static IReadOnlyList<string> NormalizeTerms(IList<string> terms) {
        if (terms.Count == 0) return Array.Empty<string>();
        string[] normalized = terms
            .Where(term => !string.IsNullOrWhiteSpace(term))
            .Select(term => term.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        if (normalized.Length == 0 || normalized.Length > 32) {
            throw new ArgumentException("A text search requires between 1 and 32 non-empty terms.", nameof(terms));
        }
        if (normalized.Any(term => term.Length > 1024)) {
            throw new ArgumentException("A search term cannot exceed 1,024 characters.", nameof(terms));
        }
        return normalized;
    }

    private static IReadOnlyList<EmailStoreSort> CompleteSort(IList<EmailStoreSort> requested) {
        if (requested.Count == 0) return Array.Empty<EmailStoreSort>();
        if (requested.Any(sort => sort == null)) throw new ArgumentException("Sort cannot contain null.", nameof(requested));
        string? duplicate = requested.GroupBy(sort => sort.Field.Key, StringComparer.Ordinal)
            .FirstOrDefault(group => group.Count() > 1)?.Key;
        if (duplicate != null) throw new ArgumentException(string.Concat("Sort field '", duplicate, "' is duplicated."), nameof(requested));
        var complete = requested.ToList();
        foreach (EmailStoreField field in new EmailStoreField[] { EmailStoreFields.FolderId, EmailStoreFields.ItemId }) {
            if (!complete.Any(sort => sort.Field.Key == field.Key)) complete.Add(new EmailStoreSort(field));
        }
        return complete;
    }

    /// <summary>Hash of everything that decides which items match and in which order.</summary>
    private string CreateSignature() {
        var value = new StringBuilder("OfficeIMO.EmailStoreQuery.v3");
        Append(value, EmailStoreScalarCodec.Signature(Scope.FolderId));
        AppendFlags(value, Scope.IncludeDescendants, Scope.IncludeRegularItems, Scope.IncludeAssociatedItems, Scope.IncludeOrphanedItems);
        Append(value, _query.ItemKind?.ToString());
        Append(value, _query.SubjectContains);
        Append(value, _query.SenderContains);
        Append(value, _query.Since?.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture));
        Append(value, _query.Before?.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture));
        Append(value, _query.HasAttachments?.ToString());
        Append(value, _query.IsRead?.ToString());
        Append(value, _query.Filter?.Signature);
        AppendFlags(value, ContinueOnError);
        Append(value, Terms.Count.ToString(CultureInfo.InvariantCulture));
        if (Terms.Count > 0) {
            foreach (string term in Terms) Append(value, term);
            Append(value, ((int)TextFields).ToString(CultureInfo.InvariantCulture));
            Append(value, ((int)MatchMode).ToString(CultureInfo.InvariantCulture));
            Append(value, MaxDecodedPropertyBytesPerItem.ToString(CultureInfo.InvariantCulture));
            Append(value, MaxSearchableCharactersPerItem.ToString(CultureInfo.InvariantCulture));
            Append(value, SnippetCharacters.ToString(CultureInfo.InvariantCulture));
            Append(value, _projectorIdentity);
        }
        Append(value, Sort.Count.ToString(CultureInfo.InvariantCulture));
        if (Sort.Count > 0) {
            foreach (EmailStoreSort sort in Sort) Append(value, sort.Signature);
            // The bound decides which items take part in the order. In store order it only decides where a page ends.
            Append(value, MaxItemsScanned.ToString(CultureInfo.InvariantCulture));
        }
        return EmailHashing.ComputeSha256HexLower(value.ToString());
    }

    private static void AppendFlags(StringBuilder builder, params bool[] flags) =>
        Append(builder, string.Concat(flags.Select(flag => flag ? "1" : "0")));

    private static void Append(StringBuilder builder, string? value) {
        if (value == null) {
            builder.Append("-:");
            return;
        }
        builder.Append(value.Length.ToString(CultureInfo.InvariantCulture)).Append(':').Append(value);
    }

    private static bool AddressContains(EmailAddress? address, string value) =>
        address != null && (Contains(address.Address, value) || Contains(address.DisplayName, value) || Contains(address.RawValue, value));

    private static bool Contains(string? text, string value) =>
        text != null && text.IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;
}
