using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

/// <summary>Reads calendar entries, tasks, contacts and groups, and the calendar content of meeting notices.</summary>
internal sealed partial class NsfMessageReader {
    private enum CalendarState { None, Complete, Incomplete }

    private const int RejectedState = 8;

    private static readonly string[] DescribingFields = { "Subject", "Topic", "Location", "StartTimeZone", "Chair", "RequiredAttendees",
        "OptionalAttendees", "FYIAttendees", "Room", "RequiredResources", "Categories", "ApptUNIDURL" };

    private CalendarState _calendarState;

    /// <param name="notes">Notes of the item.</param>
    /// <param name="maximumDecodedBytes">Most bytes the values of all notes may have together.</param>
    /// <param name="skipOverLimit">Leaves out values over the limit instead of failing, for a summary.</param>
    /// <param name="content">The note with the text of the item.</param>
    /// <param name="parent">The note of a repeating entry whose own dates are not in the calendar, or null.</param>
    /// <returns>The notes with dates. The first one has the most.</returns>
    private List<NsfCalendarNote> ReadNotes(IReadOnlyList<NsfNote> notes, long maximumDecodedBytes, bool skipOverLimit, out NsfCalendarNote content,
        out NsfCalendarNote? parent) {
        var result = new List<NsfCalendarNote>(notes.Count);
        foreach (NsfNote note in notes) {
            if (result.Count > 0) note.ShareLimit(notes[0]);
            NsfFields fields = CreateFields(note, maximumDecodedBytes);
            if (skipOverLimit) fields.SkipOverLimit();
            result.Add(new NsfCalendarNote(note, fields));
        }
        content = result[0];
        parent = null;
        if (notes.Count == 1) return result;
        NsfCalendarNote last = result[result.Count - 1];
        if (!NsfCalendarIndex.HasValue(last.Note, "CalendarDateTime")) parent = last;
        if (parent != null) result.Remove(parent);
        content = result.OrderByDescending(note => note.Fields.Times("StartDateTime").Count).First();
        result.Remove(content);
        result.Insert(0, content);
        if (parent != null && !HasText(content.Note) && (HasText(parent.Note) || !HasFiles(content.Note))) content = parent;
        return result;
    }

    /// <summary>True when a note has a text of its own, also one that is encrypted or not in the database.</summary>
    private bool HasText(NsfNote note) => note.Items.Any(item => item.Is("$SealData") || item.Is(_bodyField) && (item.HasContent || item.IsPlaceholder));

    private static bool HasFiles(NsfNote note) => note.Items.Any(item => item.Is("$FILE") && (item.HasContent || item.IsPlaceholder));

    /// <param name="content">Text and MIME attachments of the item.</param>
    /// <param name="notes">Notes of the item.</param>
    /// <param name="contentNote">The note that the text comes from.</param>
    /// <param name="parent">The note of a repeating entry that has no dates in the calendar.</param>
    /// <param name="pictures">Pictures inside the text.</param>
    /// <param name="attachments">Files of the item, to which those of its other notes are added.</param>
    /// <param name="options">Parts to read, or null for a summary without texts and pictures.</param>
    /// <param name="maximumDecodedBytes">Most bytes the values of the item may have.</param>
    /// <param name="findAddress">Finds the internet address of a contact by its Notes name.</param>
    private EmailDocument ReadOther(EmailDocument content, List<NsfCalendarNote> notes, NsfCalendarNote contentNote, NsfCalendarNote? parent,
        IReadOnlyList<NsfRichTextImage> pictures, List<NsfAttachment> attachments, EmailStoreItemReadOptions? options, long maximumDecodedBytes, Func<string, EmailAddress?> findAddress) {
        var document = new EmailDocument();
        NsfFields fields = notes[0].Fields;
        if (_kind == NsfNoteKind.Contact) {
            NsfContactProjection.ApplyContact(document, fields, ReportLoss);
            if (options != null && !attachments.Any(IsContactPhoto)) ReadPhotograph(document, fields, options, maximumDecodedBytes);
        } else if (_kind == NsfNoteKind.Group) {
            NsfContactProjection.ApplyGroup(document, fields, findAddress, ReportLoss);
        } else {
            notes[0].Text = content.Body.Text;
            notes[0].Html = content.Body.Html;
            if ((notes.Count > 1 || parent != null) && options != null) {
                List<EmailAttachment> inline = InlineFiles(content).Concat(pictures.Select(ToAttachment)).ToList();
                int entryFiles = attachments.Count;
                long length = 0;
                bool hasOtherFiles = false;
                foreach (NsfCalendarNote note in WithParent(notes, parent).Where(note => note != contentNote)) {
                    hasOtherFiles |= ReadOccurrenceContent(note, notes[0], inline, attachments, entryFiles, options, maximumDecodedBytes);
                    if (HasText(note.Note)) length += (note.Text?.Length ?? 0L) + (note.Html?.Length ?? 0L);
                    if (length > _options.MaxMessageBytes)
                        throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxMessageBytes), length, _options.MaxMessageBytes);
                }
                if (hasOtherFiles) ReportLoss("EMAIL_STORE_NSF_OCCURRENCE_FILES",
                    "Some occurrences of a repeating entry have other files. The files of all occurrences are listed together.");
            }
            if (parent != null) ReportParent(parent, notes);
            ReadCalendar(document, notes);
        }
        document.Body.Text = content.Body.Text ?? document.Body.Text;
        document.Body.Html = content.Body.Html;
        document.Body.Rtf = content.Body.Rtf;
        foreach (EmailAttachment attachment in content.Attachments)
            if (!attachment.IsProjectedSemanticContent) document.AttachmentList.Add(attachment);
        ApplyMetadata(document, notes[0].Note, fields);
        return document;
    }

    private static IEnumerable<NsfCalendarNote> WithParent(List<NsfCalendarNote> notes, NsfCalendarNote? parent) =>
        parent == null ? notes : notes.Append(parent);

    /// <summary>The occurrences have the values that count. Reports what only the parent has.</summary>
    private void ReportParent(NsfCalendarNote parent, List<NsfCalendarNote> notes) {
        if (!string.IsNullOrWhiteSpace(parent.Text) && !notes.Any(note => note.Text == parent.Text))
            ReportUnavailable("The parent of a repeating entry has another text than its occurrences, which was left out.");
        string[] names = DescribingFields.Where(name => !notes.Any(note => note.Fields.Has(name)) && parent.Fields.Text(name) != null).ToArray();
        if (names.Length > 0)
            ReportUnavailable("The parent of a repeating entry has fields that its occurrences do not have. They were left out: " + string.Join(", ", names) + ".");
    }

    private bool IsContactPhoto(NsfAttachment attachment) =>
        _kind == NsfNoteKind.Contact && string.Equals(attachment.Name, "ContactPhoto", StringComparison.OrdinalIgnoreCase);

    /// <summary>Reads the picture that older versions have in a rich text field instead of a file.</summary>
    private void ReadPhotograph(EmailDocument document, NsfFields fields, EmailStoreItemReadOptions options, long maximumDecodedBytes) {
        if (IsPhotographMissing(fields)) ReportUnavailable("The picture of a contact is encrypted or not in the database.", attachmentsIncomplete: true);
        NsfRichText? field = ReadRichTextItems(fields, "Photograph", maximumDecodedBytes, out _);
        if (field == null) return;
        if (field.Images.Count > 0) {
            long length = field.Images[0].Content.Length;
            if (length > _options.MaxAttachmentBytes)
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachmentBytes), length, _options.MaxAttachmentBytes);
            EmailAttachment photo = CreatePicture(field.Images[0], options.Includes(EmailStoreItemReadParts.AttachmentContent), workspace: null);
            photo.IsInline = photo.IsMimeRelated = false;
            photo.IsContactPhoto = true;
            document.AttachmentList.Add(photo);
        }
        if (field.Images.Count > 1 || field.UnsupportedImageCount > 0 || field.IsDamaged || !string.IsNullOrWhiteSpace(field.GetText()))
            ReportUnavailable("The picture field of a contact has other content or a picture that cannot be read, which was left out.", attachmentsIncomplete: true);
    }

    private static bool IsPhotographMissing(NsfFields fields) => fields.Named("Photograph").Any(item => item.IsEncrypted || item.IsPlaceholder);

    private void ReadCalendar(EmailDocument document, List<NsfCalendarNote> notes) {
        bool isTask = _kind == NsfNoteKind.Task;
        var projection = CreateProjection(notes, isTask, NsfCalendarMethod.None);
        string? calendar = projection.Create();
        if (calendar == null) ReportUnavailable("A calendar entry has no readable date.");
        else if (Project(document, calendar)) AddPeople(document, projection);
        if (isTask) {
            document.Task ??= new OutlookTask();
            if (projection.HasAssumedStart) document.Task.Start = null;
        } else document.Appointment ??= new OutlookAppointment();
        document.Subject ??= notes[0].Fields.Text("Subject") ?? notes[0].Fields.Text("Topic");
        document.OutlookItemKind = isTask ? OutlookItemKind.Task : OutlookItemKind.Appointment;
        document.MessageClass = isTask ? "IPM.Task" : "IPM.Appointment";
        if (!isTask || notes[0].Fields.Integer("DueState") is not { } state) return;
        document.Properties["Nsf:DueState"] = state;
        if (state == RejectedState) ReportLoss("EMAIL_STORE_NSF_TASK_REJECTED", "The task was rejected. Other formats have no such state, and it is kept only as an item property.");
    }

    /// <summary>Reads the text of another note of the entry and adds its files to those of the entry.</summary>
    /// <returns>True when the note has other files than the entry.</returns>
    private bool ReadOccurrenceContent(NsfCalendarNote note, NsfCalendarNote entry, List<EmailAttachment> inline,
        List<NsfAttachment> attachments, int entryFiles, EmailStoreItemReadOptions options, long maximumDecodedBytes) {
        bool hasText = HasText(note.Note);
        if (!hasText) {
            note.Text = entry.Text;
            note.Html = entry.Html;
            if (!HasFiles(note.Note)) return false;
        }
        List<NsfAttachment> files = ReadAttachments(note.Fields, out bool isComplete);
        var parts = new List<NsfValue>();
        bool hasOtherContent = ReadMimeParts(note.Note, note.Fields, parts);
        bool hasOtherInline;
        if (parts.Count > 0) {
            if (hasOtherContent) ReportOtherContent();
            using EmailReadResult result = ReadMimeMessage(note.Note, note.Fields, parts, files, options, maximumDecodedBytes);
            note.Text = result.Document.Body.Text;
            note.Html = result.Document.Body.Html;
            hasOtherInline = InlineFiles(result.Document).Any(IsNew);
        } else if (!hasText) {
            hasOtherInline = false;
        } else {
            var document = new EmailDocument();
            hasOtherInline = ReadRichText(document, note.Fields, maximumDecodedBytes).Select(ToAttachment).Any(IsNew);
            note.Text = document.Body.Text;
            note.Html = document.Body.Html;
        }
        // The files of all occurrences are together, because the shared model has them only for the entry.
        List<NsfAttachment> added = files.Where(file => file.Length > _options.MaxAttachmentBytes ||
            !attachments.Any(known => known.IsSameFile(file, _cancellationToken))).ToList();
        attachments.AddRange(added);
        if (attachments.Count > _options.MaxAttachments)
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachments), attachments.Count, _options.MaxAttachments);
        if (!isComplete) ReportUnavailable("The description of a file is damaged.", attachmentsIncomplete: true);
        if (note.Note.Items.Any(IsMissingContent) || IsBodyEncrypted(note.Note, parts.Count > 0))
            ReportUnavailable("The text or a file of an occurrence is encrypted or not in the database.", attachmentsIncomplete: true);
        if (hasOtherInline) ReportUnavailable("Pictures or files inside another text of a repeating entry were left out.", attachmentsIncomplete: true);
        return added.Count > 0 || files.Count != entryFiles;

        bool IsNew(EmailAttachment file) => !inline.Any(known => IsSameContent(known, file));
    }

    private static IEnumerable<EmailAttachment> InlineFiles(EmailDocument document) =>
        document.Attachments.Where(attachment => !attachment.IsProjectedSemanticContent);

    private static EmailAttachment ToAttachment(NsfRichTextImage picture) => CreatePicture(picture, includeContent: true, workspace: null);

    /// <summary>Compares two files. Without their content, which a caller can leave out, only the names and sizes are known.</summary>
    private static bool IsSameContent(EmailAttachment left, EmailAttachment right) {
        if (left.EmbeddedDocument != null || right.EmbeddedDocument != null || left.FileName != right.FileName || left.Length != right.Length) return false;
        using Stream leftStream = left.OpenContentStream();
        using Stream rightStream = right.OpenContentStream();
        using SHA256 hash = SHA256.Create();
        return hash.ComputeHash(leftStream).SequenceEqual(hash.ComputeHash(rightStream));
    }

    /// <summary>Adds the calendar content of an invitation, update, cancellation or answer to its message.</summary>
    private void ApplyNotice(EmailDocument document, NsfCalendarNote note) {
        string? type = note.Fields.Text("NoticeType");
        if (NsfCalendarProjection.GetMethod(type) is not { } method) {
            if (type != null) {
                _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_NOTICE_AS_MESSAGE",
                    "A calendar notice of type " + type + " has no equivalent in other calendars and is read as a message.",
                    OfficeDiagnosticSeverity.Information, _location));
            }
            return;
        }
        note.Text = document.Body.Text;
        var projection = CreateProjection(new[] { note }, isTask: false, method);
        if (projection.Create() is { } calendar) {
            string? messageClass = document.MessageClass;
            document.MessageClass = null;
            if (Project(document, calendar)) AddPeople(document, projection);
            document.MessageClass ??= messageClass;
        } else {
            ReportLoss("EMAIL_STORE_NSF_NOTICE_WITHOUT_DATE", "A calendar notice has no date that can be read. It is read as a message.");
        }
    }

    private NsfCalendarProjection CreateProjection(IReadOnlyList<NsfCalendarNote> notes, bool isTask, NsfCalendarMethod method) =>
        new NsfCalendarProjection(notes, isTask, method, _options.MaxMessageBytes, Report, _cancellationToken);

    private bool Project(EmailDocument document, string calendar) {
        var diagnostics = new List<EmailDiagnostic>();
        bool isProjected = IcsCalendarCodec.TryProject(calendar, document, diagnostics, "calendar",
            limits: ContentLineLoadOptions.ForOwnOutput(Encoding.UTF8.GetByteCount(calendar)));
        IcsCalendarCodec.CompleteProjection(document);
        CopyDiagnostics(diagnostics);
        if (!isProjected) return false;
        IcsCalendarItems.AddSource(document, calendar, "text/calendar");
        _calendarState = CalendarState.Complete;
        return true;
    }

    /// <summary>Adds the people of whom only the Notes name is known, because a calendar file names them by their address.</summary>
    private void AddPeople(EmailDocument document, NsfCalendarProjection projection) {
        if (projection.Organizer is { } organizer && EmailSmtpAddress.NormalizeValue(organizer.Address) == null) {
            _calendarState = CalendarState.Incomplete;
            if (document.From == null) document.From = organizer;
            else if (!IsSame(document.From, organizer) && document.Appointment != null) document.Appointment.Organizer = organizer;
        }
        EmailRecipient[] unknown = projection.Attendees.Where(attendee => EmailSmtpAddress.NormalizeValue(attendee.Address.Address) == null).ToArray();
        if (unknown.Length == 0) return;
        _calendarState = CalendarState.Incomplete;
        foreach (EmailRecipient attendee in unknown)
            if (!document.Recipients.Any(known => IsSame(known.Address, attendee.Address))) document.RecipientList.Add(attendee);
        if (document.Appointment is not { } appointment) return;
        appointment.RequiredAttendees = Join(EmailRecipientKind.To);
        appointment.OptionalAttendees = Join(EmailRecipientKind.Cc);
        appointment.AllAttendees = Join(EmailRecipientKind.To, EmailRecipientKind.Cc);

        string? Join(params EmailRecipientKind[] kinds) {
            string names = string.Join("; ", kinds.SelectMany(kind => projection.Attendees.Where(attendee => attendee.Kind == kind))
                .Select(attendee => attendee.Address.DisplayName ?? attendee.Address.Address));
            return names.Length == 0 ? null : names;
        }
    }

    private static bool IsSame(EmailAddress left, EmailAddress right) => left.RawValue != null
        ? string.Equals(left.RawValue, right.RawValue, StringComparison.OrdinalIgnoreCase)
        : string.Equals(left.DisplayName, right.DisplayName, StringComparison.OrdinalIgnoreCase);

    private void ReportLoss(string code, string message) => Report(code, message, isLoss: true);

    /// <summary>Reports what the item does not have, or something unusual that it has as it is.</summary>
    private void Report(string code, string message, bool isLoss) => _report(isLoss
        ? EmailDiagnostic.ForStore(code, message, OfficeDiagnosticSeverity.Warning, _location, OfficeConversionLossKind.Approximation, operation: "read-item")
        : EmailDiagnostic.ForStore(code, message, OfficeDiagnosticSeverity.Information, _location));
}
