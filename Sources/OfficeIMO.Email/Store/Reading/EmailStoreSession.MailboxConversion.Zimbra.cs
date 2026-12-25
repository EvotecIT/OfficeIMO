using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    private bool ConvertToZimbraArchive(string staging, string destination, EmailStoreMailboxConversionOptions options,
        EmailStoreExportBudget budget, List<EmailStoreMailboxConversionFolder> results, CancellationToken cancellationToken) {
        var folders = new ZimbraFolderPaths(Folders);
        var writer = new EmailDocumentWriter(options.CreateMessageOptions());
        int remaining = options.MaxItems;
        int attempted = 0;
        bool stopped = false;
        bool truncated = false;
        using var output = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        // Every member states its size before its content, so each item is written here first.
        using FileStream content = OfficeTemporaryFile.CreateHandleOnly("officeimo-zimbra-", ".tmp", 64 * 1024, FileOptions.None);
        // The limit covers the archive itself, with its headers and compression.
        using var archive = new ZimbraArchiveWriter(new EmailBoundedWriteStream(output, options.MaxOutputBytes));
        foreach (EmailStoreFolderInfo folder in Folders) {
            cancellationToken.ThrowIfCancellationRequested();
            if (folder.IsSearchFolder) continue;
            string path = folders.GetPath(folder);
            var diagnostics = new List<EmailStoreDiagnostic>();
            int succeeded = 0;
            int failed = 0;
            long bytes = 0;
            if (path.Length > 0) archive.WriteDirectory(path);
            if (stopped || remaining == 0) truncated |= (folder.ItemCount ?? 1) > 0;
            else {
                string? view = ZimbraFolderPaths.GetView(folder);
                foreach (EmailStoreItemReference reference in EnumerateItems(new EmailStoreEnumerationOptions { FolderId = folder.Id }, cancellationToken)) {
                    if (stopped || remaining == 0) { truncated = true; break; }
                    remaining--;
                    attempted++;
                    long written = WriteZimbraItem(reference, folder, path, attempted, ref view, archive, content, writer,
                        diagnostics, cancellationToken);
                    if (written >= 0) {
                        budget.Add(written);
                        succeeded++;
                        bytes += written;
                    } else {
                        failed++;
                        stopped = !options.ContinueOnError;
                    }
                    budget.ReportItem(options, attempted, destination);
                }
            }
            results.Add(new EmailStoreMailboxConversionFolder(folder.Id.Value, folder.ParentId?.Value, folder.Name,
                path.Length == 0 ? destination : string.Concat(destination, "/", path), succeeded, failed, bytes, diagnostics));
        }
        archive.Complete();
        return truncated;
    }

    /// <summary>Returns the item bytes written, or -1 when the item is not in the archive.</summary>
    private long WriteZimbraItem(EmailStoreItemReference reference, EmailStoreFolderInfo folder, string path, int number,
        ref string? view, ZimbraArchiveWriter archive, FileStream content, EmailDocumentWriter writer,
        List<EmailStoreDiagnostic> diagnostics, CancellationToken cancellationToken) {
        string location = string.Concat("item/", reference.Id.Value);
        EmailDocument document;
        string? extension;
        try {
            EmailStoreItem item = ReadItem(reference, cancellationToken);
            document = item.Document;
            AddOstContentAvailabilityDiagnostic(item, "export-zimbra", diagnostics);
            extension = ZimbraFolderPaths.GetExtension(document, folder);
            if (extension == null) {
                diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_ZIMBRA_ITEM_KIND_UNSUPPORTED",
                    "Zimbra's import has no file form for this kind of item, so it was not written.",
                    OfficeDiagnosticSeverity.Error, location));
                return -1;
            }
            content.SetLength(0);
            content.Position = 0;
            IEnumerable<EmailDiagnostic> reported;
            if (extension == ".eml") {
                EmailSaveReport result = writer.Write(document, content, EmailFileFormat.Eml);
                foreach (EmailDiagnostic diagnostic in result.NativeDiagnostics) diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id.Value));
                if (result.HasErrors) return -1;
            } else {
                var export = new EmailPortableContentExportOptions { LossPolicy = OfficeLossPolicy.Report };
                byte[] bytes;
                if (extension == ".vcf") {
                    EmailPortableContentExportResult<VCardDocument> result = EmailPortableContentExport.ToVCard(document, export, cancellationToken);
                    bytes = result.ToBytes();
                    reported = result.Diagnostics;
                    if (document.Properties.Keys.Any(static key => key.StartsWith(ZimbraContactProjection.UnmappedPrefix, StringComparison.Ordinal))) {
                        diagnostics.Add(ZimbraLoss("EMAIL_STORE_ZIMBRA_CONTACT_FIELDS_NOT_WRITTEN",
                            "The contact has Zimbra fields that a vCard has no place for, so they were not written.", location));
                    }
                } else {
                    EmailPortableContentExportResult<IcsDocument> result = EmailPortableContentExport.ToCalendar(document, export, cancellationToken);
                    bytes = result.ToBytes();
                    reported = result.Diagnostics;
                }
                foreach (EmailDiagnostic diagnostic in reported) diagnostics.Add(ConvertDiagnostic(diagnostic, reference.Id.Value));
                if (document.Attachments.Any(static attachment => !attachment.IsProjectedSemanticContent)) {
                    diagnostics.Add(ZimbraLoss("EMAIL_STORE_ZIMBRA_ATTACHMENTS_NOT_WRITTEN",
                        "A contact or calendar file has no room for attachments, so they were not written.", location));
                }
                content.Write(bytes, 0, bytes.Length);
            }
        } catch (OfficeLimitExceededException exception) when (exception.Owner is OfficeLimitOwners.EmailStore or OfficeLimitOwners.Email) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_ITEM_LIMIT", exception.Message,
                OfficeDiagnosticSeverity.Error, location));
            return -1;
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or IOException or
            UnauthorizedAccessException or OfficeConversionException) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_EXPORT_ITEM_FAILED", exception.Message,
                OfficeDiagnosticSeverity.Error, location));
            return -1;
        }
        AddZimbraStateDiagnostics(document, extension, folder, ref view, location, diagnostics);
        DateTimeOffset? date = document.ReceivedDate ?? document.Date ?? document.MessageMetadata.ModifiedDate;
        if (date == null && extension == ".eml" || date?.ToUnixTimeSeconds() is <= 0 or > OfficeTarFormat.OctalSizeLimit) {
            diagnostics.Add(ZimbraLoss("EMAIL_STORE_ZIMBRA_DATE_NOT_WRITTEN",
                "The item has no date, or one outside the years 1970 to 2242 that the archive can hold; Zimbra may show it as received on 1 January 1970.",
                location));
        }
        string name = EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(document.Subject, 80, 160, "item");
        string member = string.Concat(path, path.Length == 0 ? string.Empty : "/",
            number.ToString("D10", CultureInfo.InvariantCulture), "-", name, extension);
        // An error from here on damages the archive itself, so it ends the conversion instead of the item.
        archive.WriteItem(member, content, date, document.MessageMetadata.IsRead != false, cancellationToken);
        return content.Length;
    }

    private static void AddZimbraStateDiagnostics(EmailDocument document, string extension, EmailStoreFolderInfo folder,
        ref string? view, string location, List<EmailStoreDiagnostic> diagnostics) {
        bool isMessage = extension == ".eml";
        var state = new List<string>();
        if (isMessage && MboxStatusFlags.IsAnswered(document)) state.Add("answered");
        if (isMessage && MboxStatusFlags.IsForwarded(document)) state.Add("forwarded");
        if (MboxStatusFlags.IsFlagged(document)) state.Add("flagged");
        if (isMessage && MboxStatusFlags.IsSet(document, MboxStatusFlags.DeletedProperty)) state.Add("deleted");
        if (isMessage && document.MessageMetadata.IsDraft && folder.SpecialFolderKind != EmailStoreSpecialFolderKind.Drafts) state.Add("draft");
        if (isMessage && document.MessageMetadata.Categories.Count > 0) state.Add("tags");
        if (state.Count > 0) {
            diagnostics.Add(ZimbraLoss("EMAIL_STORE_ZIMBRA_STATE_NOT_WRITTEN",
                string.Concat("Zimbra's import reads only the date and the read state of an item; not written: ", string.Join(", ", state), "."),
                location));
        }
        if (document.Task != null && !isMessage) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_ZIMBRA_TASK_PLACEMENT",
                "Zimbra's import takes calendar files for appointments and may refuse a task in a task folder.",
                OfficeDiagnosticSeverity.Warning, location));
            return;
        }
        view ??= extension;
        if (view != extension) {
            diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_ZIMBRA_FOLDER_MIXED",
                "A Zimbra folder holds one kind of item, so the import may refuse this one.",
                OfficeDiagnosticSeverity.Warning, location));
        }
    }

    private static EmailStoreDiagnostic ZimbraLoss(string code, string message, string location) =>
        new EmailStoreDiagnostic(code, message, OfficeDiagnosticSeverity.Warning, location, "export-zimbra", byteOffset: null,
            limitName: null, actualValue: null, maximumValue: null, EmailDiagnosticDisposition.Skipped, EmailDataLossRisk.Confirmed,
            suggestedAction: null);
}
