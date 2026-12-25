using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    private IReadOnlyList<SearchFieldText> ReadSearchFields(
        EmailStoreItemReference reference,
        EmailStoreItemSummary summary,
        EmailStoreSearchPlan plan,
        CancellationToken cancellationToken) {
        var fields = new List<SearchFieldText>();
        int remaining = plan.MaxSearchableCharactersPerItem;
        if ((plan.TextFields & EmailStoreTextFields.Subject) != 0) {
            AddField(fields, EmailStoreTextFields.Subject, summary.Subject, ref remaining);
        }
        if ((plan.TextFields & EmailStoreTextFields.Sender) != 0) {
            AddAddressField(fields, EmailStoreTextFields.Sender, summary.From, ref remaining);
            AddAddressField(fields, EmailStoreTextFields.Sender, summary.Sender, ref remaining);
        }

        EmailStoreTextFields itemFields = plan.TextFields &
            (EmailStoreTextFields.Recipients |
             EmailStoreTextFields.Bodies |
             EmailStoreTextFields.AttachmentNames);
        if (itemFields == EmailStoreTextFields.None || remaining <= 0) {
            return fields;
        }

        EmailStoreItemReadParts parts = EmailStoreItemReadParts.Metadata;
        if ((itemFields & EmailStoreTextFields.Bodies) != 0) parts |= EmailStoreItemReadParts.Bodies;
        if ((itemFields & EmailStoreTextFields.Recipients) != 0) parts |= EmailStoreItemReadParts.Recipients;
        if ((itemFields & EmailStoreTextFields.AttachmentNames) != 0) {
            parts |= EmailStoreItemReadParts.AttachmentMetadata;
        }
        EmailStoreItem item = ReadItem(reference,
            new EmailStoreItemReadOptions {
                Parts = parts,
                MaxDecodedPropertyBytes = plan.MaxDecodedPropertyBytesPerItem,
                DecodedPropertyLimitName = nameof(plan.MaxDecodedPropertyBytesPerItem)
            },
            cancellationToken);
        EmailDocument document = item.Document;

        if ((plan.TextFields & EmailStoreTextFields.Recipients) != 0) {
            foreach (EmailRecipient recipient in document.Recipients) {
                AddAddressField(fields, EmailStoreTextFields.Recipients,
                    recipient.Address, ref remaining);
            }
        }
        if ((plan.TextFields & EmailStoreTextFields.TextBody) != 0) {
            if (plan.BodyTextProjector == null) AddField(fields, EmailStoreTextFields.TextBody, document.Body.Text, ref remaining);
            else AddProjectedBody(EmailStoreTextFields.TextBody);
        }
        if ((plan.TextFields & EmailStoreTextFields.HtmlBody) != 0 && remaining > 0) {
            if (plan.BodyTextProjector == null) {
                string text = EmailStoreSearchText.HtmlToText(document.Body.Html, remaining);
                AddNormalizedField(fields, EmailStoreTextFields.HtmlBody, text, ref remaining);
            } else AddProjectedBody(EmailStoreTextFields.HtmlBody);
        }
        if ((plan.TextFields & EmailStoreTextFields.RtfBody) != 0) {
            if (plan.BodyTextProjector == null) {
                string text = EmailStoreSearchText.RtfToText(document.Body.Rtf, remaining, cancellationToken);
                AddNormalizedField(fields, EmailStoreTextFields.RtfBody, text, ref remaining);
            } else AddProjectedBody(EmailStoreTextFields.RtfBody);
        }
        if ((plan.TextFields & EmailStoreTextFields.AttachmentNames) != 0) {
            foreach (EmailAttachment attachment in document.Attachments) {
                AddField(fields, EmailStoreTextFields.AttachmentNames,
                    attachment.FileName, ref remaining);
                AddField(fields, EmailStoreTextFields.AttachmentNames,
                    attachment.ContentId, ref remaining);
                AddField(fields, EmailStoreTextFields.AttachmentNames,
                    attachment.ContentLocation, ref remaining);
            }
        }
        return fields;

        void AddProjectedBody(EmailStoreTextFields field) {
            if (remaining <= 0) return;
            cancellationToken.ThrowIfCancellationRequested();
            string text = plan.BodyTextProjector!.Project(document, field, remaining, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            if (text == null || text.Length > remaining) throw new InvalidDataException("Body text projection exceeded the searchable-character bound.");
            AddNormalizedField(fields, field, text, ref remaining);
        }
    }

    private static bool TryMatch(IReadOnlyList<SearchFieldText> fields,
        EmailStoreSearchPlan plan,
        out EmailStoreTextFields matchedFields,
        out string? snippet) {
        var matchedTerms = new bool[plan.Terms.Count];
        matchedFields = EmailStoreTextFields.None;
        string? snippetSource = null;
        foreach (SearchFieldText field in fields) {
            bool fieldMatched = false;
            for (int termIndex = 0; termIndex < plan.Terms.Count; termIndex++) {
                if (field.Text.IndexOf(plan.Terms[termIndex], StringComparison.OrdinalIgnoreCase) < 0) continue;
                matchedTerms[termIndex] = true;
                fieldMatched = true;
            }
            if (!fieldMatched) continue;
            matchedFields |= field.Field;
            if (snippetSource == null) snippetSource = field.Text;
        }

        bool match = plan.MatchMode == EmailSearchMatchMode.AnyTerm
            ? matchedTerms.Any(value => value)
            : matchedTerms.All(value => value);
        snippet = match && snippetSource != null
            ? EmailStoreSearchText.CreateSnippet(
                snippetSource, plan.Terms, plan.SnippetCharacters)
            : null;
        return match;
    }

    private static void AddAddressField(List<SearchFieldText> fields,
        EmailStoreTextFields field, EmailAddress? address, ref int remaining) {
        if (address == null) return;
        AddField(fields, field, address.DisplayName, ref remaining);
        AddField(fields, field, address.Address, ref remaining);
        AddField(fields, field, address.RawValue, ref remaining);
    }

    private static void AddField(List<SearchFieldText> fields,
        EmailStoreTextFields field, string? value, ref int remaining) {
        if (remaining <= 0 || string.IsNullOrEmpty(value)) return;
        string normalized = EmailStoreSearchText.Normalize(value, remaining);
        AddNormalizedField(fields, field, normalized, ref remaining);
    }

    private static void AddNormalizedField(List<SearchFieldText> fields,
        EmailStoreTextFields field, string value, ref int remaining) {
        if (remaining <= 0 || value.Length == 0) return;
        string bounded = value.Length <= remaining ? value : value.Substring(0, remaining);
        fields.Add(new SearchFieldText(field, bounded));
        remaining -= bounded.Length;
    }

    private readonly struct SearchFieldText {
        internal SearchFieldText(EmailStoreTextFields field, string text) {
            Field = field;
            Text = text;
        }
        internal EmailStoreTextFields Field { get; }
        internal string Text { get; }
    }
}
