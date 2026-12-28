using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed partial class OlmStoreReader {
    private EmailDocument ProjectItem(XElement item, OutlookItemKind kind, string id,
        string folderId, string entryPath, string location) {
        var document = new EmailDocument {
            Format = EmailFileFormat.Unknown,
            OutlookItemKind = kind,
            MessageClass = GetMessageClass(kind)
        };
        document.Properties["EmailStore:Format"] = EmailStoreFormat.Olm.ToString();
        document.Properties["EmailStore:ItemId"] = id;
        document.Properties["EmailStore:FolderId"] = folderId;
        document.Properties["Olm:EntryPath"] = entryPath;
        document.Properties["Olm:ElementName"] = item.Name.LocalName;
        PreserveScalarProperties(document, item);
        ApplyCategories(document, item);

        switch (kind) {
            case OutlookItemKind.Message:
                ProjectMessage(document, item, location);
                break;
            case OutlookItemKind.Appointment:
                ProjectAppointment(document, item, location);
                break;
            case OutlookItemKind.Contact:
                ProjectContact(document, item, location);
                break;
            case OutlookItemKind.Task:
                ProjectTask(document, item);
                break;
            case OutlookItemKind.Note:
                ProjectNote(document, item);
                break;
        }
        return document;
    }

    private void ProjectMessage(EmailDocument document, XElement item, string location) {
        document.Subject = Value(item, "OPFMessageCopySubject");
        document.MessageId = Value(item, "OPFMessageCopyMessageID");
        document.Body.Text = Value(item, "OPFMessageCopyBody");
        document.Body.Html = Value(item, "OPFMessageCopyHTMLBody");
        document.Date = DateValue(item, "OPFMessageCopySentTime");
        document.ReceivedDate = DateValue(item, "OPFMessageCopyReceivedTime");
        document.MessageMetadata.ModifiedDate = DateValue(item, "OPFMessageCopyModDate");
        document.MessageMetadata.ConversationTopic = Value(item, "OPFMessageCopyThreadTopic");
        document.MessageMetadata.InReplyToId = Value(item, "OPFMessageCopyInReplyTo");
        document.MessageMetadata.InternetReferences = Value(item, "OPFMessageCopyReferences");
        document.MessageMetadata.IsRead = BooleanValue(item, "OPFMessageGetIsRead");
        document.MessageMetadata.Priority = PriorityValue(item, "OPFMessageGetPriority");
        document.MessageMetadata.IsDraft = location.IndexOf("/Drafts/", StringComparison.OrdinalIgnoreCase) >= 0;

        EmailAddress? from = FirstAddress(item, "OPFMessageCopyFromAddresses");
        EmailAddress? sender = FirstAddress(item, "OPFMessageCopySenderAddress");
        document.From = from ?? sender;
        document.Sender = sender;
        string? receivedRepresenting = Value(item, "OPFMessageCopyReceivedRepresentingName");
        if (!string.IsNullOrWhiteSpace(receivedRepresenting)) {
            document.ReceivedRepresenting = new EmailAddress(null, receivedRepresenting);
        }

        AddRecipients(document, item, "OPFMessageCopyToAddresses", EmailRecipientKind.To);
        AddRecipients(document, item, "OPFMessageCopyCCAddresses", EmailRecipientKind.Cc);
        AddRecipients(document, item, "OPFMessageCopyBCCAddresses", EmailRecipientKind.Bcc);
        AddRecipients(document, item, "OPFMessageCopyReplyToAddresses", EmailRecipientKind.ReplyTo);
        AddAttachments(document, item, "OPFMessageCopyAttachmentList", location);

        string? meetingData = Value(item, "OPFMessageCopyMeetingData");
        if (meetingData != null && meetingData.Trim().Length > 0 &&
            meetingData.EndsWith(".ics", StringComparison.OrdinalIgnoreCase)) {
            AddAttachment(document, meetingData, "meeting.ics", "text/calendar", null, location);
        }
    }

    private void ProjectAppointment(EmailDocument document, XElement item, string location) {
        document.Subject = Value(item, "OPFCalendarEventCopySummary");
        document.MessageId = Value(item, "OPFCalendarEventCopyUUID");
        document.Body.Text = Value(item, "OPFCalendarEventCopyDescriptionPlain");
        document.Body.Html = Value(item, "OPFCalendarEventCopyDescription");
        document.Date = DateValue(item, "OPFCalendarEventCopyStartTime");
        document.MessageMetadata.ModifiedDate = DateValue(item, "OPFCalendarEventCopyModDate");
        document.Appointment = new OutlookAppointment {
            Start = DateValue(item, "OPFCalendarEventCopyStartTime"),
            End = DateValue(item, "OPFCalendarEventCopyEndTime"),
            Location = Value(item, "OPFCalendarEventCopyLocation"),
            IsAllDay = BooleanValue(item, "OPFCalendarEventGetIsAllDayEvent"),
            BusyStatus = IntegerValue(item, "OPFCalendarEventCopyFreeBusyStatus"),
            ResponseStatus = IntegerValue(item, "OPFCalendarEventGetAcceptStatus"),
            IsRecurring = BooleanValue(item, "OPFCalendarEventIsRecurring"),
            ReminderIsSet = BooleanValue(item, "OPFCalendarEventGetHasReminder"),
            ReminderTime = DateValue(item, "OPFCalendarEventCopyReminderTime"),
            TimeZoneDescription = Value(item, "OPFCalendarEventCopyStartTimeZone")
        };
        if (document.Appointment.Start.HasValue && document.Appointment.End.HasValue) {
            double minutes = (document.Appointment.End.Value - document.Appointment.Start.Value).TotalMinutes;
            if (minutes >= 0 && minutes <= int.MaxValue) document.Appointment.DurationMinutes = (int)minutes;
        }
        ProjectAppointmentCalendar(document, item, location);

        AddAppointmentRecipients(document, item);
        string? organizer = Value(item, "OPFCalendarEventCopyOrganizer");
        if (organizer != null) {
            document.From = organizer.IndexOf('@') >= 0
                ? new EmailAddress(organizer, rawValue: organizer)
                : new EmailAddress(null, organizer, organizer);
        }
        AddAttachments(document, item, "OPFCalendarEventCopyAttachmentList", location);
    }

    private void ProjectContact(EmailDocument document, XElement item, string location) {
        var contact = new OutlookContact {
            DisplayName = Value(item, "OPFContactCopyDisplayName"),
            Prefix = Value(item, "OPFContactCopyTitle"),
            GivenName = Value(item, "OPFContactCopyFirstName"),
            MiddleName = Value(item, "OPFContactCopyMiddleName"),
            Surname = Value(item, "OPFContactCopyLastName"),
            Generation = Value(item, "OPFContactCopySetNameSuffix"),
            CompanyName = Value(item, "OPFContactCopyBusinessCompany"),
            JobTitle = Value(item, "OPFContactCopyBusinessTitle"),
            Department = Value(item, "OPFContactCopyBusinessDepartment"),
            NickName = Value(item, "OPFContactCopyNickName"),
            SpouseName = Value(item, "OPFContactCopySpousesName"),
            OfficeLocation = Value(item, "OPFContactCopyBusinessOffice"),
            Birthday = DateValue(item, "OPFContactCopyBirthday"),
            WeddingAnniversary = DateValue(item, "OPFContactCopyAnniversary"),
            HasPicture = BooleanValue(item, "OPFContactCopyContactImage"),
            BusinessHomePage = Value(item, "OPFContactCopyBusinessHomePage"),
            PersonalHomePage = Value(item, "OPFContactCopyHomeWebPage"),
            InstantMessagingAddress = Value(item, "OPFContactCopyDefaultIMAddress")
        };
        document.Contact = contact;
        document.Subject = contact.DisplayName;
        document.Body.Text = Value(item, "OPFContactCopyNotesPlain");
        document.Body.Html = Value(item, "OPFContactCopyNotes");
        document.MessageMetadata.ModifiedDate = DateValue(item, "OPFContactCopyModDate");
        if (contact.HasPicture == true) {
            RecordProjectionIssue(document, "EMAIL_STORE_OLM_CONTACT_PICTURE_UNAVAILABLE",
                "The OLM contact declares a picture, but no picture payload is available through the supported source mapping.", location);
        }

        contact.BusinessAddress.Street = Value(item, "OPFContactCopyBusinessStreetAddress");
        contact.BusinessAddress.City = Value(item, "OPFContactCopyBusinessCity");
        contact.BusinessAddress.StateOrProvince = Value(item, "OPFContactCopyBusinessState");
        contact.BusinessAddress.PostalCode = Value(item, "OPFContactCopyBusinessZip");
        contact.BusinessAddress.Country = Value(item, "OPFContactCopyBusinessCountry");
        contact.HomeAddress.Street = Value(item, "OPFContactCopyHomeStreetAddress");
        contact.HomeAddress.City = Value(item, "OPFContactCopyHomeCity");
        contact.HomeAddress.StateOrProvince = Value(item, "OPFContactCopyHomeState");
        contact.HomeAddress.PostalCode = Value(item, "OPFContactCopyHomeZip");
        contact.HomeAddress.Country = Value(item, "OPFContactCopyHomeCountry");
        contact.OtherAddress.Street = Value(item, "OPFContactCopyOtherStreetAddress");
        contact.OtherAddress.City = Value(item, "OPFContactCopyOtherCity");
        contact.OtherAddress.StateOrProvince = Value(item, "OPFContactCopyOtherState");
        contact.OtherAddress.PostalCode = Value(item, "OPFContactCopyOtherZip");
        contact.OtherAddress.Country = Value(item, "OPFContactCopyOtherCountry");

        contact.Phones.Business = Value(item, "OPFContactCopyBusinessPhone");
        contact.Phones.Business2 = Value(item, "OPFContactCopyBusinessPhone2");
        contact.Phones.Home = Value(item, "OPFContactCopyHomePhone");
        contact.Phones.Home2 = Value(item, "OPFContactCopyHomePhone2");
        contact.Phones.Mobile = Value(item, "OPFContactCopyCellPhone");
        contact.Phones.Other = Value(item, "OPFContactCopyOtherPhone");
        contact.Phones.BusinessFax = Value(item, "OPFContactCopyBusinessFax");
        contact.Phones.HomeFax = Value(item, "OPFContactCopyHomeFax");
        contact.Phones.Other = contact.Phones.Other ?? Value(item, "OPFContactCopyRadioPhone");
        contact.Phones.Pager = Value(item, "OPFContactCopyPager");
        contact.Phones.Assistant = Value(item, "OPFContactCopyAssistantPhone");
        contact.Phones.CompanyMain = Value(item, "OPFContactMainPhone");

        IReadOnlyList<EmailAddress> addresses = Addresses(item, "OPFContactCopyEmailAddressList")
            .Concat(Addresses(item, "OPFContactCopyEmailAddressList1"))
            .Concat(Addresses(item, "OPFContactCopyEmailAddressList2"))
            .GroupBy(address => string.Concat(address.Address, "\u001f", address.DisplayName), StringComparer.OrdinalIgnoreCase)
            .Select(group => group.First())
            .Take(3)
            .ToList();
        for (int index = 0; index < addresses.Count; index++) {
            OutlookContactEmailAddress target = index == 0 ? contact.Email1 : index == 1 ? contact.Email2 : contact.Email3;
            target.Address = addresses[index].Address;
            target.DisplayName = addresses[index].DisplayName;
            target.AddressType = addresses[index].AddressType;
        }
    }

    private static void ProjectTask(EmailDocument document, XElement item) {
        document.Subject = Value(item, "OPFTaskCopyName");
        document.Body.Text = Value(item, "OPFTaskCopyNotePlain");
        document.Body.Html = Value(item, "OPFTaskCopyNote");
        document.Date = DateValue(item, "OPFTaskCopyStartDateTime");
        document.MessageMetadata.ModifiedDate = DateValue(item, "OPFTaskCopyModDate");
        document.MessageMetadata.Priority = PriorityValue(item, "OPFTaskGetPriority");
        document.Task = new OutlookTask {
            Start = DateValue(item, "OPFTaskCopyStartDateTime"),
            Due = DateValue(item, "OPFTaskCopyDueDateTime"),
            CompletedAt = DateValue(item, "OPFTaskCopyCompletedDateTime"),
            ReminderTime = DateValue(item, "OPFTaskCopyReminderTime"),
            ReminderIsSet = DateValue(item, "OPFTaskCopyReminderTime").HasValue
        };
    }

    private static void ProjectNote(EmailDocument document, XElement item) {
        document.Subject = Value(item, "OPFNoteCopyTitle");
        document.Body.Text = Value(item, "OPFNoteCopyText");
        document.Date = DateValue(item, "OPFNoteCopyCreationDate");
        document.MessageMetadata.CreatedDate = DateValue(item, "OPFNoteCopyCreationDate");
        document.MessageMetadata.ModifiedDate = DateValue(item, "OPFNoteCopyModDate");
        document.Note = new OutlookNote();
    }

    private void AddAttachments(EmailDocument document, XElement item, string containerName, string location) {
        XElement? container = Child(item, containerName);
        if (container == null) return;
        // An attachment record with a blank or absent path is still an attachment; it is kept so its missing
        // content is reported.
        foreach (XElement attachment in container.Descendants().Where(element => element.Attributes().Any(candidate =>
                     string.Equals(candidate.Name.LocalName, "OPFAttachmentURL", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(candidate.Name.LocalName, "OPFAttachmentName", StringComparison.OrdinalIgnoreCase)))) {
            string? path = Attribute(attachment, "OPFAttachmentURL");
            string? name = Attribute(attachment, "OPFAttachmentName");
            string? type = Attribute(attachment, "OPFAttachmentContentType");
            string? contentId = Attribute(attachment, "OPFAttachmentContentID");
            AddAttachment(document, path, name, type, contentId, location);
        }
        EmailAttachmentPlacement.Apply(document);
        foreach (EmailAttachment attachment in document.Attachments) attachment.IsMimeRelated = attachment.IsInline;
    }

    private void AddAttachment(EmailDocument document, string? sourcePath, string? fileName,
        string? contentType, string? contentId, string location) {
        if (document.Attachments.Count >= _options.MaxAttachments) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachments),
                document.Attachments.Count + 1L, _options.MaxAttachments);
        }

        var attachment = new EmailAttachment {
            FileName = fileName,
            ContentType = contentType,
            ContentId = TrimContentId(contentId),
            ContentLocation = sourcePath
        };
        document.AttachmentList.Add(attachment);
        if (sourcePath == null || sourcePath.Trim().Length == 0) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_OLM_ATTACHMENT_PATH_MISSING",
                "An attachment has no archive entry path.",
                OfficeDiagnosticSeverity.Warning,
                location));
            return;
        }
        if (!TryNormalizeArchivePath(sourcePath, out string normalized)) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_OLM_ATTACHMENT_PATH_UNSAFE",
                "An attachment path was rejected because it is not archive-root relative.",
                OfficeDiagnosticSeverity.Warning,
                location));
            return;
        }
        if (!_entries.TryGetValue(normalized, out ZipArchiveEntry? entry)) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_OLM_ATTACHMENT_MISSING",
                "The attachment entry referenced by the item is absent from the archive.",
                OfficeDiagnosticSeverity.Warning,
                normalized));
            return;
        }

        attachment.Length = entry.Length;
        if (attachment.Length > _options.MaxAttachmentBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachmentBytes),
                attachment.Length, _options.MaxAttachmentBytes);
        }
        _totalAttachmentBytes = AddBounded(_totalAttachmentBytes, attachment.Length,
            nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes), _options.MaxTotalAttachmentBytes);
        bool includeContent = _catalogItem == null && (_readOptions?.Includes(EmailStoreItemReadParts.AttachmentContent) ?? _options.RetainAttachmentContent);
        if (includeContent && _workspace != null) {
            string key = "olm:attachment:" + document.Attachments.Count.ToString(CultureInfo.InvariantCulture);
            using (Stream source = OpenDecodedEntry(entry, _options.MaxAttachmentBytes, nameof(EmailStoreReaderOptions.MaxAttachmentBytes)))
            using (Stream destination = _workspace.OpenExternalDestination(key, entry.Length)) {
                var buffer = new byte[81920];
                while (true) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    int read = source.Read(buffer, 0, buffer.Length);
                    if (read == 0) break;
                    destination.Write(buffer, 0, read);
                }
                if (destination.Length != entry.Length) throw new InvalidDataException("The OLM attachment length differs from its ZIP directory declaration.");
            }
            attachment.ContentSource = _workspace.GetSources()[key];
        } else if (includeContent) {
            byte[] content = ReadEntryBytes(entry);
            if (content.LongLength > attachment.Length) {
                _totalAttachmentBytes = AddBounded(
                    _totalAttachmentBytes, content.LongLength - attachment.Length,
                    nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes),
                    _options.MaxTotalAttachmentBytes);
            }
            attachment.Length = content.LongLength;
            attachment.Content = content;
        }
    }

    private byte[] ReadEntryBytes(ZipArchiveEntry entry) {
        long maximumBytes = Math.Min(_options.MaxAttachmentBytes, int.MaxValue);
        if (entry.Length > maximumBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachmentBytes),
                entry.Length, maximumBytes);
        }
        using (Stream stream = OpenDecodedEntry(entry, maximumBytes,
            nameof(EmailStoreReaderOptions.MaxAttachmentBytes)))
        using (var output = new MemoryStream(
            entry.Length > 0 ? checked((int)entry.Length) : 0)) {
            var buffer = new byte[81920];
            while (true) {
                _cancellationToken.ThrowIfCancellationRequested();
                int read = stream.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                output.Write(buffer, 0, read);
            }
            return output.ToArray();
        }
    }

    private static void AddRecipients(EmailDocument document, XElement item,
        string containerName, EmailRecipientKind kind) {
        foreach (EmailAddress address in Addresses(item, containerName)) {
            document.RecipientList.Add(new EmailRecipient(kind, address));
        }
    }

    private static void AddAppointmentRecipients(EmailDocument document, XElement item) {
        XElement? container = Child(item, "OPFCalendarEventCopyAttendeeList");
        if (container == null) return;
        var all = new List<string>();
        var required = new List<string>();
        var optional = new List<string>();
        foreach (XElement attendee in container.Descendants().Where(element =>
                     string.Equals(element.Name.LocalName, "appointmentAttendee", StringComparison.OrdinalIgnoreCase))) {
            string? address = Attribute(attendee, "OPFCalendarAttendeeAddress");
            string? name = Attribute(attendee, "OPFCalendarAttendeeName");
            if (address == null && name == null) continue;
            int attendeeType = ParseInteger(Attribute(attendee, "OPFCalendarAttendeeType")) ?? 1;
            EmailRecipientKind kind = attendeeType == 2 ? EmailRecipientKind.Cc
                : attendeeType == 3 ? EmailRecipientKind.Resource
                : EmailRecipientKind.To;
            document.RecipientList.Add(new EmailRecipient(kind, new EmailAddress(address, name)));
            string display = name ?? address ?? string.Empty;
            all.Add(display);
            if (kind == EmailRecipientKind.Cc) optional.Add(display);
            else if (kind == EmailRecipientKind.To) required.Add(display);
        }
        OutlookAppointment? appointment = document.Appointment;
        if (appointment == null) return;
        appointment.AllAttendees = all.Count == 0 ? null : string.Join("; ", all);
        appointment.RequiredAttendees = required.Count == 0 ? null : string.Join("; ", required);
        appointment.OptionalAttendees = optional.Count == 0 ? null : string.Join("; ", optional);
    }

    private static EmailAddress? FirstAddress(XElement item, string containerName) {
        return Addresses(item, containerName).FirstOrDefault();
    }

    private static IReadOnlyList<EmailAddress> Addresses(XElement item, string containerName) {
        XElement? container = Child(item, containerName);
        if (container == null) return Array.Empty<EmailAddress>();
        return container.Descendants().Where(element =>
                string.Equals(element.Name.LocalName, "emailAddress", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(element.Name.LocalName, "contactEmailAddress", StringComparison.OrdinalIgnoreCase))
            .Select(element => new EmailAddress(
                Attribute(element, "OPFContactEmailAddressAddress"),
                Attribute(element, "OPFContactEmailAddressName")) {
                AddressType = GetAddressType(element)
            })
            .Where(address => !string.IsNullOrWhiteSpace(address.Address) ||
                              !string.IsNullOrWhiteSpace(address.DisplayName))
            .ToList();
    }

    private static string? GetAddressType(XElement element) {
        string? type = Attribute(element, "OPFContactEmailAddressType");
        string? address = Attribute(element, "OPFContactEmailAddressAddress");
        return address != null && address.Trim().Length > 0 && address.IndexOf('@') >= 0 ? "SMTP" : type;
    }

    private static void ApplyCategories(EmailDocument document, XElement item) {
        foreach (XElement category in item.Descendants().Where(element =>
                     string.Equals(element.Name.LocalName, "category", StringComparison.OrdinalIgnoreCase))) {
            string? name = Attribute(category, "OPFCategoryCopyName");
            if (name != null && name.Trim().Length > 0 &&
                !document.MessageMetadata.Categories.Contains(name, StringComparer.OrdinalIgnoreCase)) {
                document.MessageMetadata.Categories.Add(name);
            }
        }
    }

    private static void PreserveScalarProperties(EmailDocument document, XElement item) {
        if (item.HasAttributes) {
            var attributes = new XElement(item.Name, item.Attributes());
            // Without the prefix that the collection declares, the name can need the default namespace the item declares otherwise.
            if (item.Parent != null) _ = new XElement(item.Parent.Name, item.Parent.Attributes().Where(attribute => attribute.IsNamespaceDeclaration), attributes);
            document.Properties["Olm:ItemAttributes"] = attributes.ToString(SaveOptions.DisableFormatting);
        }
        var repeatedNames = new HashSet<string>(item.Elements().GroupBy(element => element.Name.LocalName,
            StringComparer.OrdinalIgnoreCase).Where(group => group.Count() > 1).Select(group => group.Key), StringComparer.OrdinalIgnoreCase);
        // Outlook marks a body with xml:space, which says nothing about the message. A second copy of the text would double
        // what a long message takes.
        string[] structured = item.Elements().Where(element => element.HasElements || repeatedNames.Contains(element.Name.LocalName) ||
            element.HasAttributes && !(IsProjectedLargeBody(element.Name.LocalName, document.OutlookItemKind) &&
                element.Attributes().All(attribute => attribute.Name == XNamespace.Xml + "space"))).Select(element => element.ToString(SaveOptions.DisableFormatting)).ToArray();
        if (structured.Length > 0) document.Properties["Olm:StructuredProperties"] = structured;
        foreach (XElement element in item.Elements().Where(element => !element.HasElements)) {
            string name = element.Name.LocalName;
            if (IsProjectedLargeBody(name, document.OutlookItemKind) || string.IsNullOrEmpty(element.Value)) continue;
            document.Properties[string.Concat("Olm:", name)] = element.Value;
        }
    }

    private static bool IsProjectedLargeBody(string name, OutlookItemKind kind) {
        switch (kind) {
            case OutlookItemKind.Message: return Matches("OPFMessageCopyBody", "OPFMessageCopyHTMLBody");
            case OutlookItemKind.Appointment: return Matches("OPFCalendarEventCopyDescription", "OPFCalendarEventCopyDescriptionPlain");
            case OutlookItemKind.Contact: return Matches("OPFContactCopyNotes", "OPFContactCopyNotesPlain");
            case OutlookItemKind.Task: return Matches("OPFTaskCopyNote", "OPFTaskCopyNotePlain");
            case OutlookItemKind.Note: return Matches("OPFNoteCopyText", "OPFNoteCopyText");
            default: return false;
        }
        bool Matches(string first, string second) => string.Equals(name, first, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, second, StringComparison.OrdinalIgnoreCase);
    }

    private static string GetMessageClass(OutlookItemKind kind) {
        switch (kind) {
            case OutlookItemKind.Appointment: return "IPM.Appointment";
            case OutlookItemKind.Contact: return "IPM.Contact";
            case OutlookItemKind.Task: return "IPM.Task";
            case OutlookItemKind.Note: return "IPM.StickyNote";
            default: return "IPM.Note";
        }
    }

    private static XElement? Child(XElement item, string name) {
        return item.Elements().FirstOrDefault(element =>
            string.Equals(element.Name.LocalName, name, StringComparison.OrdinalIgnoreCase));
    }

    private static string? Value(XElement item, string name) {
        string? value = Child(item, name)?.Value;
        return string.IsNullOrEmpty(value) ? null : value;
    }

    private static string? Attribute(XElement item, string name) {
        XAttribute? attribute = item.Attributes().FirstOrDefault(candidate =>
            string.Equals(candidate.Name.LocalName, name, StringComparison.OrdinalIgnoreCase));
        return attribute == null || attribute.Value.Length == 0 ? null : attribute.Value;
    }

    private static DateTimeOffset? DateValue(XElement item, string name) {
        string? value = Value(item, name);
        if (value == null) return null;
        if (DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture,
                DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal,
                out DateTimeOffset result)) return result;
        return null;
    }

    private static int? IntegerValue(XElement item, string name) {
        return ParseInteger(Value(item, name));
    }

    private static int? ParseInteger(string? value) {
        if (value == null) return null;
        if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int result)) return result;
        if (decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal floating) &&
            floating >= int.MinValue && floating <= int.MaxValue && decimal.Truncate(floating) == floating) return (int)floating;
        return null;
    }

    private static bool? BooleanValue(XElement item, string name) {
        string? value = Value(item, name);
        if (value == null) return null;
        if (bool.TryParse(value, out bool boolean)) return boolean;
        if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
            return Math.Abs(number) > double.Epsilon;
        }
        return null;
    }

    private static EmailMessagePriority? PriorityValue(XElement item, string name) {
        int? priority = IntegerValue(item, name);
        if (!priority.HasValue) return null;
        return priority.Value < 3 ? EmailMessagePriority.Urgent
            : priority.Value > 3 ? EmailMessagePriority.NonUrgent
            : EmailMessagePriority.Normal;
    }

    private static string? TrimContentId(string? value) {
        return value == null || value.Trim().Length == 0 ? null : value.Trim().Trim('<', '>');
    }
}
