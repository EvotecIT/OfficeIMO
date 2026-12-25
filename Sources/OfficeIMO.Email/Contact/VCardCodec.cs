namespace OfficeIMO.Email;

internal static partial class VCardCodec {
    /// <summary>
    /// Reads a card as the contact of the document. The text comes from a message unless limits are given. Without the photo
    /// content the picture is still listed, with its type and length.
    /// </summary>
    internal static bool TryProject(string text, EmailDocument document, IList<EmailDiagnostic> diagnostics,
        string location, ContentLineLoadOptions? limits = null, bool includePhotoContent = true) {
        int projectionDiagnosticStart = diagnostics.Count;
        List<VCardProperty> properties;
        List<VCardProperty> repeated;
        try {
            properties = NormalizeVendorProperties(Parse(text.TrimStart('\uFEFF'), diagnostics, location, limits), out repeated);
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
            diagnostics.Add(exception is OfficeLimitExceededException limit
                ? EmailLimit.PartNotRead("EMAIL_VCARD_LIMIT_EXCEEDED", limit, "vCard", "contact", location)
                : new EmailDiagnostic("EMAIL_VCARD_PARSE_INVALID", exception.Message, OfficeDiagnosticSeverity.Warning, location));
            document.MimeSemanticProjectionIsIncomplete = true;
            return false;
        }
        if (!properties.Any(property => property.Name == "BEGIN" &&
            property.Value.Equals("VCARD", StringComparison.OrdinalIgnoreCase))) return false;
        VCardProjectionDetails details = GetDetails(document);
        if (diagnostics.Skip(projectionDiagnosticStart).Any(diagnostic =>
            diagnostic.Code == "EMAIL_MIME_QUOTED_PRINTABLE_INVALID" ||
            diagnostic.Code == "EMAIL_MIME_CHARSET_UNSUPPORTED")) details.AddLost("text that could not be decoded");
        AssessProperties(properties, details);
        foreach (VCardProperty property in repeated) AssessParameters(property, details);

        var contact = document.Contact ?? new OutlookContact();
        document.Contact = contact;
        document.OutlookItemKind = OutlookItemKind.Contact;
        document.MessageClass = "IPM.Contact";

        string[] name = SplitEscaped(GetValue(properties, "N"), ';');
        contact.Surname = ValueAt(name, 0);
        contact.GivenName = ValueAt(name, 1);
        contact.MiddleName = ValueAt(name, 2);
        contact.Prefix = ValueAt(name, 3);
        contact.Generation = ValueAt(name, 4);
        if (name.Skip(5).Any(value => !string.IsNullOrWhiteSpace(value))) details.AddLost("N (more than five parts)");
        contact.DisplayName = Unescape(GetValue(properties, "FN"));
        string[] nickNames = SplitEscaped(GetValue(properties, "NICKNAME"), ',');
        contact.NickName = ValueAt(nickNames, 0);
        if (nickNames.Skip(1).Any(value => !string.IsNullOrWhiteSpace(value))) details.AddLost("NICKNAME (more than one)");
        if (string.IsNullOrWhiteSpace(contact.DisplayName)) {
            // An older card can have the name in parts only.
            string fullName = string.Join(" ", new[] { contact.Prefix, contact.GivenName, contact.MiddleName, contact.Surname, contact.Generation }
                .Where(value => value != null));
            contact.DisplayName = fullName.Length > 0 ? fullName : ValueAt(SplitEscaped(GetValue(properties, "ORG"), ';'), 0) ?? string.Empty;
        }
        if (string.IsNullOrWhiteSpace(document.Subject)) document.Subject = contact.DisplayName;

        string[] organization = SplitEscaped(GetValue(properties, "ORG"), ';');
        contact.CompanyName = ValueAt(organization, 0);
        contact.Department = ValueAt(organization, 1);
        if (organization.Skip(2).Any(value => !string.IsNullOrWhiteSpace(value))) details.AddLost("ORG (more than two units)");
        contact.JobTitle = Unescape(GetValue(properties, "TITLE"));
        contact.Profession = Unescape(GetValue(properties, "ROLE"));
        contact.Language = Unescape(GetValue(properties, "LANG"));
        contact.InstantMessagingAddress = GetValue(properties, "IMPP") is { } instantMessagingAddress ? Unescape(instantMessagingAddress) : null;
        string? birthday = GetValue(properties, "BDAY");
        string? anniversary = GetValue(properties, "ANNIVERSARY");
        contact.Birthday = ReadDate(properties, "BDAY");
        contact.WeddingAnniversary = ReadDate(properties, "ANNIVERSARY");
        if (!string.IsNullOrWhiteSpace(birthday) && !contact.Birthday.HasValue) details.AddLost("BDAY");
        if (!string.IsNullOrWhiteSpace(anniversary) && !contact.WeddingAnniversary.HasValue) details.AddLost("ANNIVERSARY");
        string? classification = GetValue(properties, "CLASS");
        int? sensitivity = ParseVCardSensitivity(classification);
        if (!string.IsNullOrWhiteSpace(classification) && !sensitivity.HasValue) details.AddLost("CLASS");
        string? kind = GetValue(properties, "KIND")?.Trim();
        if (!string.IsNullOrEmpty(kind) && !kind!.Equals("individual", StringComparison.OrdinalIgnoreCase)) details.AddLost("KIND");
        contact.IsPrivate = sensitivity.HasValue ? sensitivity.Value != 0 : (bool?)null;
        if (sensitivity.HasValue) document.MessageMetadata.Sensitivity = sensitivity;

        ApplyEmails(properties, contact, details);
        ApplyPhones(properties, contact.Phones, details);
        ApplyAddresses(properties, contact);
        ApplyUrls(properties, contact);
        ApplyExtensions(properties, contact);
        if (!ApplyPhoto(properties, document, includePhotoContent)) {
            if (IsPhotoAddress(GetValue(properties, "PHOTO"))) details.HasPhotoAddress = true;
            else details.AddLost("PHOTO");
        }
        HashSet<string>? categories = null;
        foreach (VCardProperty property in properties.Where(property => property.Name == "CATEGORIES")) {
            categories ??= new HashSet<string>(document.MessageMetadata.Categories, StringComparer.OrdinalIgnoreCase);
            foreach (string category in SplitEscaped(property.Value, ',')) {
                if (!string.IsNullOrWhiteSpace(category) && !categories.Contains(category)) {
                    document.MessageMetadata.Categories.Add(category);
                    // The collection keeps the name trimmed.
                    categories.Add(category.Trim());
                }
            }
        }
        string? note = Unescape(GetValue(properties, "NOTE"));
        document.MimeSemanticSourceHasTextBody |= !string.IsNullOrWhiteSpace(note);
        if (!string.IsNullOrWhiteSpace(note)) {
            if (document.Body.Text == null) document.Body.Text = note;
            else if (!string.Equals(document.Body.Text, note, StringComparison.Ordinal)) {
                details.AddLost("NOTE");
            }
        }
        document.MimeSemanticProjectionIsIncomplete |= details.Lost.Count > 0;
        return true;
    }

    internal static EmailAttachment? FindSemanticAttachment(EmailDocument document) {
        if (document.OutlookItemKind != OutlookItemKind.Contact) return null;
        return document.Attachments.FirstOrDefault(attachment => attachment.IsProjectedSemanticContent &&
            IsVCardContentType(attachment.ContentType,
                attachment.ContentTypeParameters.TryGetValue("profile", out string? profile) ? profile : null));
    }

    internal static EmailAttachment CreateAttachment(EmailDocument document, EmailAttachment? source = null, long maxOutputBytes = long.MaxValue, CancellationToken cancellationToken = default) {
        if (source != null) return source;
        byte[] content = Create(document, maxOutputBytes, cancellationToken);
        var attachment = new EmailAttachment {
            ContentType = "text/vcard",
            Content = content,
            Length = content.LongLength,
            IsProjectedSemanticContent = true,
            IsMimeBodyPart = true
        };
        attachment.ContentTypeParameters["charset"] = "utf-8";
        return attachment;
    }

    internal static bool HasOpaqueContactState(OutlookContact contact) =>
        HasOpaqueAddress(contact.Email1) || HasOpaqueAddress(contact.Email2) || HasOpaqueAddress(contact.Email3);

    private static bool HasOpaqueAddress(OutlookContactEmailAddress address) =>
        address.OriginalEntryId != null && string.IsNullOrWhiteSpace(address.Address) ||
        !string.IsNullOrWhiteSpace(address.Address) && !string.IsNullOrWhiteSpace(address.AddressType) &&
        !string.Equals(address.AddressType, "SMTP", StringComparison.OrdinalIgnoreCase);

    internal static bool IsVCardContentType(string? contentType, string? profile = null) =>
        string.Equals(contentType, "text/vcard", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(contentType, "text/x-vcard", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(contentType, "application/vcard", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(contentType, "text/directory", StringComparison.OrdinalIgnoreCase) &&
        string.Equals(profile, "vcard", StringComparison.OrdinalIgnoreCase);

    /// <summary>Writes the card without reading the picture.</summary>
    internal static byte[] CreateWithoutPhoto(EmailDocument document, long maxOutputBytes) =>
        Create(document, maxOutputBytes, CancellationToken.None, includePhoto: false);

    private static byte[] Create(EmailDocument document, long maxOutputBytes, CancellationToken cancellationToken, bool includePhoto = true) {
        OutlookContact contact = document.Contact ?? new OutlookContact();
        var output = new EmailContentLineOutput(maxOutputBytes, cancellationToken);
        AppendLine(output, "BEGIN:VCARD");
        AppendLine(output, "VERSION:3.0");
        AppendLine(output, string.Concat("N:", Escape(contact.Surname), ";", Escape(contact.GivenName), ";",
            Escape(contact.MiddleName), ";", Escape(contact.Prefix), ";", Escape(contact.Generation)));
        string displayName = contact.DisplayName ?? document.Subject ?? string.Join(" ",
            new[] { contact.GivenName, contact.Surname }.Where(value => !string.IsNullOrWhiteSpace(value)));
        AppendText(output, "FN", displayName);
        AppendText(output, "NICKNAME", contact.NickName);
        if (!string.IsNullOrWhiteSpace(contact.CompanyName) || !string.IsNullOrWhiteSpace(contact.Department)) {
            AppendLine(output, string.Concat("ORG:", Escape(contact.CompanyName), ";", Escape(contact.Department)));
        }
        AppendText(output, "TITLE", contact.JobTitle);
        AppendText(output, "ROLE", contact.Profession);
        AppendText(output, "LANG", contact.Language);
        WriteDate(output, "BDAY", contact.Birthday);
        WriteDate(output, "ANNIVERSARY", contact.WeddingAnniversary);
        if (document.MessageMetadata.Sensitivity == 3) AppendLine(output, "CLASS:CONFIDENTIAL");
        else if (document.MessageMetadata.Sensitivity == 1 || document.MessageMetadata.Sensitivity == 2 ||
            contact.IsPrivate == true) AppendLine(output, "CLASS:PRIVATE");
        else if (document.MessageMetadata.Sensitivity == 0 || contact.IsPrivate == false) {
            AppendLine(output, "CLASS:PUBLIC");
        }

        WriteEmail(output, contact.Email1, "WORK", true);
        WriteEmail(output, contact.Email2, "HOME", false);
        WriteEmail(output, contact.Email3, "OTHER", false);
        WritePhones(output, contact.Phones);
        WriteAddresses(output, contact);
        if (!string.IsNullOrWhiteSpace(contact.BusinessHomePage)) AppendLine(output,
            string.Concat("URL;TYPE=WORK:", EscapeUri(contact.BusinessHomePage!)));
        if (!string.IsNullOrWhiteSpace(contact.PersonalHomePage)) AppendLine(output,
            string.Concat("URL;TYPE=HOME:", EscapeUri(contact.PersonalHomePage!)));
        if (!string.IsNullOrWhiteSpace(contact.InstantMessagingAddress)) AppendLine(output,
            string.Concat("IMPP:", EscapeUri(contact.InstantMessagingAddress!)));

        AppendText(output, "X-MS-MANAGER", contact.ManagerName);
        AppendText(output, "X-MS-ASSISTANT", contact.AssistantName);
        AppendText(output, "X-MS-SPOUSE", contact.SpouseName);
        foreach (string child in contact.Children) AppendText(output, "X-MS-CHILD", child);
        AppendText(output, "X-MS-LOCATION", contact.Location);
        AppendText(output, "X-MS-OFFICE", contact.OfficeLocation);
        AppendText(output, "X-MS-FILE-AS", contact.FileAs);
        AppendText(output, "X-MS-INITIALS", contact.Initials);
        AppendText(output, "X-MS-HTML", contact.Html);
        WriteEmailMetadata(output, contact.Email1, 1);
        WriteEmailMetadata(output, contact.Email2, 2);
        WriteEmailMetadata(output, contact.Email3, 3);
        WriteAddressMetadata(output, contact.BusinessAddress, "BUSINESS");
        WriteAddressMetadata(output, contact.HomeAddress, "HOME");
        WriteAddressMetadata(output, contact.OtherAddress, "OTHER");
        WriteAddressMetadata(output, contact.WorkAddress, "WORK");
        if (document.MessageMetadata.Categories.Count > 0) AppendLine(output, string.Concat("CATEGORIES:",
            string.Join(",", document.MessageMetadata.Categories.Where(category => !string.IsNullOrWhiteSpace(category))
                .Select(Escape))));
        AppendText(output, "NOTE", document.Body.Text);
        if (includePhoto) WritePhoto(output, document, maxOutputBytes, cancellationToken);
        AppendLine(output, "END:VCARD");
        return Encoding.UTF8.GetBytes(output.ToString());
    }

    private static void ApplyEmails(IEnumerable<VCardProperty> properties, OutlookContact contact, VCardProjectionDetails details) {
        VCardProperty[] emails = properties.Where(property => property.Name == "EMAIL").ToArray();
        OutlookContactEmailAddress[] targets = { contact.Email1, contact.Email2, contact.Email3 };
        var used = new bool[targets.Length];
        foreach (VCardProperty email in emails) {
            string types = GetTypes(email);
            int preferredIndex = ContainsType(types, "HOME") ? 1 : ContainsType(types, "OTHER") ? 2 :
                ContainsType(types, "WORK") ? 0 : -1;
            int index = preferredIndex >= 0 && !used[preferredIndex]
                ? preferredIndex
                : Array.FindIndex(used, value => !value);
            if (index < 0) {
                string address = Unescape(email.Value);
                if (targets.All(target => target.Address != address)) details.AddLost("EMAIL (more than three)");
                continue;
            }
            if (index == 0) AssessTypes(email, details, "INTERNET", "WORK", "PREF");
            else AssessTypes(email, details, "INTERNET", index == 1 ? "HOME" : "OTHER");
            used[index] = true;
            targets[index].Address = Unescape(email.Value);
            targets[index].AddressType = "SMTP";
            string prefix = string.Concat("X-OFFICEIMO-EMAIL",
                (index + 1).ToString(CultureInfo.InvariantCulture));
            targets[index].DisplayName = UnescapeOrNull(GetValue(properties,
                string.Concat(prefix, "-DISPLAY-NAME"))) ?? contact.DisplayName;
            targets[index].OriginalDisplayName = UnescapeOrNull(GetValue(properties,
                string.Concat(prefix, "-ORIGINAL-DISPLAY-NAME")));
        }
    }

    private static void ApplyPhones(IEnumerable<VCardProperty> properties, OutlookContactPhones phones, VCardProjectionDetails details) {
        var numbers = new Dictionary<VCardPhoneSlot, List<string>>();
        foreach (VCardProperty property in properties.Where(property => property.Name == "TEL")) {
            string types = property.Parameters.TryGetValue("TYPE", out string? type) ? type : string.Empty;
            string value = ReadPhone(property.Value);
            VCardPhoneSlot slot = GetPhoneSlot(types);
            // The second number without a known type goes to the field for other numbers.
            if (slot == VCardPhoneSlot.General && numbers.ContainsKey(slot)) slot = VCardPhoneSlot.Other;
            AssessTypes(property, details, GetExpressedPhoneTypes(slot));
            if (!numbers.TryGetValue(slot, out List<string>? known)) numbers.Add(slot, known = new List<string>());
            if (known.Count >= (slot is VCardPhoneSlot.Home or VCardPhoneSlot.Work ? 2 : 1)) {
                if (known.Contains(value)) continue;
                details.AddLost("TEL (more numbers of a type than a contact has)");
                known[known.Count - 1] = value;
            } else known.Add(value);
            int count = known.Count;
            switch (slot) {
                case VCardPhoneSlot.Mobile: phones.Mobile = value; break;
                case VCardPhoneSlot.Assistant: phones.Assistant = value; break;
                case VCardPhoneSlot.Company: phones.CompanyMain = value; break;
                case VCardPhoneSlot.Car: phones.Car = value; break;
                case VCardPhoneSlot.Radio: phones.Radio = value; break;
                case VCardPhoneSlot.Callback: phones.Callback = value; break;
                case VCardPhoneSlot.Telex: phones.Telex = value; break;
                case VCardPhoneSlot.Text: phones.TextTelephone = value; break;
                case VCardPhoneSlot.Isdn: phones.Isdn = value; break;
                case VCardPhoneSlot.PrimaryFax: phones.PrimaryFax = value; break;
                case VCardPhoneSlot.HomeFax: phones.HomeFax = value; break;
                case VCardPhoneSlot.BusinessFax: phones.BusinessFax = value; break;
                case VCardPhoneSlot.Home:
                    if (count == 1) phones.Home = value;
                    else phones.Home2 = value;
                    break;
                case VCardPhoneSlot.Pager: phones.Pager = value; break;
                case VCardPhoneSlot.Other: phones.Other = value; break;
                case VCardPhoneSlot.Work:
                    if (count == 1) phones.Business = value;
                    else phones.Business2 = value;
                    break;
                default: phones.Primary = value; break;
            }
        }
    }

    private static VCardPhoneSlot GetPhoneSlot(string types) {
        if (ContainsType(types, "CELL")) return VCardPhoneSlot.Mobile;
        if (ContainsType(types, "X-ASSISTANT")) return VCardPhoneSlot.Assistant;
        if (ContainsType(types, "X-COMPANY")) return VCardPhoneSlot.Company;
        if (ContainsType(types, "CAR")) return VCardPhoneSlot.Car;
        if (ContainsType(types, "X-RADIO")) return VCardPhoneSlot.Radio;
        if (ContainsType(types, "X-CALLBACK")) return VCardPhoneSlot.Callback;
        if (ContainsType(types, "X-TELEX")) return VCardPhoneSlot.Telex;
        if (ContainsType(types, "TEXT")) return VCardPhoneSlot.Text;
        if (ContainsType(types, "ISDN")) return VCardPhoneSlot.Isdn;
        if (ContainsType(types, "FAX") && ContainsType(types, "PREF")) return VCardPhoneSlot.PrimaryFax;
        if (ContainsType(types, "FAX") && ContainsType(types, "HOME")) return VCardPhoneSlot.HomeFax;
        if (ContainsType(types, "FAX")) return VCardPhoneSlot.BusinessFax;
        if (ContainsType(types, "HOME")) return VCardPhoneSlot.Home;
        if (ContainsType(types, "PAGER")) return VCardPhoneSlot.Pager;
        if (ContainsType(types, "OTHER")) return VCardPhoneSlot.Other;
        if (ContainsType(types, "WORK")) return VCardPhoneSlot.Work;
        return VCardPhoneSlot.General;
    }

    private static void ApplyAddresses(IReadOnlyList<VCardProperty> properties, OutlookContact contact) {
        Dictionary<string, string> countryCodes = IndexByGroup(properties, "X-ABADR");
        foreach (KeyValuePair<VCardProperty, VCardAddressSlot> item in AssignAddresses(properties)) {
            VCardProperty property = item.Key;
            OutlookPostalAddress target = GetAddress(contact, item.Value);
            if (property.Name == "LABEL") {
                target.Formatted = Unescape(property.Value);
                continue;
            }
            // Apple keeps the country code of an address in the same group.
            if (property.Group != null && countryCodes.TryGetValue(property.Group, out string? countryCode)) {
                target.CountryCode = Unescape(countryCode).Trim().ToUpperInvariant();
            }
            string[] values = SplitEscaped(property.Value, ';');
            target.PostOfficeBox = ValueAt(values, 0);
            target.Street = ValueAt(values, 2);
            target.City = ValueAt(values, 3);
            target.StateOrProvince = ValueAt(values, 4);
            target.PostalCode = ValueAt(values, 5);
            target.Country = ValueAt(values, 6);
            if (property.Parameters.TryGetValue("LABEL", out string? label)) target.Formatted = Unescape(label);
        }
        if (GetMailingSlot(properties) is { } mailing) {
            contact.BusinessAddress.CopyLocationFrom(GetAddress(contact, mailing));
            if (GetValue(properties, MailingLabelProperty) is { } label) contact.BusinessAddress.Formatted = Unescape(label);
        }
        contact.BusinessAddress.CountryCode = Unescape(GetValue(properties, "X-OFFICEIMO-BUSINESS-COUNTRY-CODE") ?? contact.BusinessAddress.CountryCode);
        contact.HomeAddress.CountryCode = Unescape(GetValue(properties, "X-OFFICEIMO-HOME-COUNTRY-CODE") ?? contact.HomeAddress.CountryCode);
        contact.OtherAddress.CountryCode = Unescape(GetValue(properties, "X-OFFICEIMO-OTHER-COUNTRY-CODE") ?? contact.OtherAddress.CountryCode);
        contact.WorkAddress.CountryCode = Unescape(GetValue(properties, "X-OFFICEIMO-WORK-COUNTRY-CODE") ?? contact.WorkAddress.CountryCode);
    }

    private static void ApplyUrls(IEnumerable<VCardProperty> properties, OutlookContact contact) {
        foreach (VCardProperty property in properties.Where(property => property.Name == "URL")) {
            string types = property.Parameters.TryGetValue("TYPE", out string? type) ? type : string.Empty;
            if (ContainsType(types, "HOME")) contact.PersonalHomePage = Unescape(property.Value);
            else contact.BusinessHomePage = Unescape(property.Value);
        }
    }

    private static void ApplyExtensions(IEnumerable<VCardProperty> properties, OutlookContact contact) {
        contact.ManagerName = Unescape(GetValue(properties, "X-MS-MANAGER"));
        contact.AssistantName = Unescape(GetValue(properties, "X-MS-ASSISTANT"));
        contact.SpouseName = Unescape(GetValue(properties, "X-MS-SPOUSE"));
        contact.Location = Unescape(GetValue(properties, "X-MS-LOCATION"));
        contact.OfficeLocation = Unescape(GetValue(properties, "X-MS-OFFICE"));
        contact.FileAs = Unescape(GetValue(properties, "X-MS-FILE-AS"));
        contact.Initials = Unescape(GetValue(properties, "X-MS-INITIALS"));
        contact.Html = Unescape(GetValue(properties, "X-MS-HTML"));
        contact.HasPicture = ParseBoolean(GetValue(properties, "X-OFFICEIMO-HAS-PICTURE"));
        foreach (VCardProperty child in properties.Where(property => property.Name == "X-MS-CHILD")) {
            contact.Children.Add(Unescape(child.Value));
        }
    }

    private static void WriteEmail(EmailContentLineOutput output, OutlookContactEmailAddress email, string type, bool preferred) {
        if (string.IsNullOrWhiteSpace(email.Address)) return;
        AppendLine(output, string.Concat("EMAIL;TYPE=", type, preferred ? ",PREF:" : ":", Escape(email.Address)));
    }

    private static void WriteEmailMetadata(EmailContentLineOutput output, OutlookContactEmailAddress email, int index) {
        string prefix = string.Concat("X-OFFICEIMO-EMAIL", index.ToString(CultureInfo.InvariantCulture));
        AppendText(output, string.Concat(prefix, "-DISPLAY-NAME"), email.DisplayName);
        AppendText(output, string.Concat(prefix, "-ORIGINAL-DISPLAY-NAME"), email.OriginalDisplayName);
    }

    private static void WritePhones(EmailContentLineOutput output, OutlookContactPhones phones) {
        WritePhone(output, phones.Business, "WORK,VOICE");
        WritePhone(output, phones.Business2, "WORK,VOICE");
        WritePhone(output, phones.Home, "HOME,VOICE");
        WritePhone(output, phones.Home2, "HOME,VOICE");
        WritePhone(output, phones.Mobile, "CELL,VOICE");
        WritePhone(output, phones.Other, "OTHER,VOICE");
        WritePhone(output, phones.Primary, "PREF,VOICE");
        WritePhone(output, phones.BusinessFax, "WORK,FAX");
        WritePhone(output, phones.HomeFax, "HOME,FAX");
        WritePhone(output, phones.PrimaryFax, "PREF,FAX");
        WritePhone(output, phones.Assistant, "X-ASSISTANT");
        WritePhone(output, phones.CompanyMain, "WORK,X-COMPANY");
        WritePhone(output, phones.Car, "CAR");
        WritePhone(output, phones.Radio, "X-RADIO");
        WritePhone(output, phones.Pager, "PAGER");
        WritePhone(output, phones.Callback, "X-CALLBACK");
        WritePhone(output, phones.Telex, "X-TELEX");
        WritePhone(output, phones.TextTelephone, "TEXT");
        WritePhone(output, phones.Isdn, "ISDN");
    }

    private static void WritePhone(EmailContentLineOutput output, string? value, string type) {
        if (!string.IsNullOrWhiteSpace(value)) AppendLine(output,
            string.Concat("TEL;TYPE=", type, ":", Escape(value)));
    }

    private static void WriteAddress(EmailContentLineOutput output, OutlookPostalAddress address, string type) {
        if (IsEmpty(address)) return;
        AppendLine(output, string.Concat("ADR;TYPE=", type, ":", Escape(address.PostOfficeBox), ";;",
            Escape(address.Street), ";", Escape(address.City), ";", Escape(address.StateOrProvince), ";",
            Escape(address.PostalCode), ";", Escape(address.Country)));
        if (!string.IsNullOrWhiteSpace(address.Formatted)) AppendText(output, string.Concat("LABEL;TYPE=", type), address.Formatted);
    }

    private static void WriteAddressMetadata(EmailContentLineOutput output, OutlookPostalAddress address, string type) =>
        AppendText(output, string.Concat("X-OFFICEIMO-", type, "-COUNTRY-CODE"), address.CountryCode);

    private static bool IsEmpty(OutlookPostalAddress address) => new[] { address.Formatted, address.Street,
        address.City, address.StateOrProvince, address.PostalCode, address.Country, address.PostOfficeBox,
        address.CountryCode }
        .All(string.IsNullOrWhiteSpace);

    private static List<VCardProperty> Parse(string text, IList<EmailDiagnostic> diagnostics, string location, ContentLineLoadOptions? limits) {
        var result = new List<VCardProperty>();
        foreach (ContentLineComponent root in VCardDocument.Parse(text, limits).Cards) {
            result.Add(new VCardProperty("BEGIN", root.Name, null));
            bool isLegacy = root.GetFirstProperty("VERSION")?.Value.Trim() == "2.1";
            foreach (ContentLineProperty source in root.Properties) {
                VCardProperty property = ProjectProperty(source, diagnostics, location);
                if (isLegacy) property.Value = EscapeLegacyBackslashes(property.Value);
                result.Add(property);
            }
            result.Add(new VCardProperty("END", root.Name, null));
        }
        return result;
    }

    // vCard 2.1 escapes only the separators. Any other backslash is part of the text, as in a file path.
    private static string EscapeLegacyBackslashes(string value) {
        if (value.IndexOf('\\') < 0) return value;
        var result = new StringBuilder(value.Length + 8);
        for (int index = 0; index < value.Length; index++) {
            result.Append(value[index]);
            if (value[index] == '\\' && (index + 1 == value.Length || value[index + 1] is not (';' or ','))) result.Append('\\');
        }
        return result.ToString();
    }

    internal static string ReadTextValue(ContentLineProperty source, IList<EmailDiagnostic> diagnostics, string location) =>
        Unescape(ProjectProperty(source, diagnostics, location).Value);

    private static VCardProperty ProjectProperty(ContentLineProperty source, IList<EmailDiagnostic> diagnostics, string location) {
        var property = new VCardProperty(source.Name.ToUpperInvariant(), source.Value, source.Group);
        foreach (ContentLineParameter parameter in source.Parameters) {
            // vCard 2.1 also writes a type or an encoding without its parameter name.
            string parameterName = parameter.Values.Count > 0 ? parameter.Name
                : parameter.Name.ToUpperInvariant() is "QUOTED-PRINTABLE" or "BASE64" or "8BIT" or "7BIT" ? "ENCODING" : "TYPE";
            string parameterValue = parameter.Values.Count == 0
                ? parameter.Name
                : string.Join(",", parameter.Values);
            if (property.Parameters.TryGetValue(parameterName, out string? prior))
                property.Parameters[parameterName] = string.Concat(prior, ",", parameterValue);
            else property.Parameters[parameterName] = parameterValue;
        }
        DecodePropertyValue(property, diagnostics, location);
        return property;
    }

    private static void DecodePropertyValue(VCardProperty property, IList<EmailDiagnostic> diagnostics,
        string location) {
        if (!property.Parameters.TryGetValue("ENCODING", out string? encoding) ||
            !(encoding.Equals("QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase) ||
              encoding.Equals("QP", StringComparison.OrdinalIgnoreCase))) return;
        byte[] decoded = MimeTextCodec.DecodeQuotedPrintable(Encoding.ASCII.GetBytes(property.Value), false,
            diagnostics, string.Concat(location, "/", property.Name));
        property.Parameters.TryGetValue("CHARSET", out string? charset);
        property.Value = MimeTextCodec.DecodeText(decoded, charset, diagnostics,
            string.Concat(location, "/", property.Name));
    }

    private static string? GetValue(IEnumerable<VCardProperty> properties, string name) =>
        properties.FirstOrDefault(property => property.Name == name)?.Value;

    private static DateTimeOffset? ParseDate(string? value) {
        if (DateTime.TryParseExact(value, new[] { "yyyyMMdd", "yyyy-MM-dd" }, CultureInfo.InvariantCulture,
            DateTimeStyles.None, out DateTime date)) return new DateTimeOffset(date, TimeSpan.Zero);
        return null;
    }

    private static bool? ParseBoolean(string? value) =>
        string.Equals(value, "TRUE", StringComparison.OrdinalIgnoreCase) ? true :
        string.Equals(value, "FALSE", StringComparison.OrdinalIgnoreCase) ? false : (bool?)null;

    private static int? ParseVCardSensitivity(string? value) =>
        string.Equals(value, "PUBLIC", StringComparison.OrdinalIgnoreCase) ? 0 :
        string.Equals(value, "PRIVATE", StringComparison.OrdinalIgnoreCase) ? 2 :
        string.Equals(value, "CONFIDENTIAL", StringComparison.OrdinalIgnoreCase) ? 3 : (int?)null;

    private static string FormatDate(DateTimeOffset value) => value.Date.ToString("yyyyMMdd", CultureInfo.InvariantCulture);

    private static bool ContainsType(string types, string type) => types.Split(',')
        .Any(value => value.Trim().Equals(type, StringComparison.OrdinalIgnoreCase));

    private static string[] SplitEscaped(string? value, char separator) {
        if (value == null) return Array.Empty<string>();
        var result = new List<string>();
        var current = new StringBuilder();
        bool escaped = false;
        foreach (char character in value) {
            if (escaped) {
                current.Append('\\').Append(character);
                escaped = false;
            } else if (character == '\\') escaped = true;
            else if (character == separator) {
                result.Add(Unescape(current.ToString()));
                current.Clear();
            } else current.Append(character);
        }
        if (escaped) current.Append('\\');
        result.Add(Unescape(current.ToString()));
        return result.ToArray();
    }

    private static string? ValueAt(string[] values, int index) => index < values.Length &&
        !string.IsNullOrWhiteSpace(values[index]) ? values[index] : null;

    private static void AppendText(EmailContentLineOutput output, string name, string? value) {
        if (!string.IsNullOrWhiteSpace(value)) AppendLine(output, string.Concat(name, ":", Escape(value)));
    }

    private static void AppendLine(EmailContentLineOutput output, string line) {
        const int maximumOctets = 75;
        var current = new StringBuilder();
        int octets = 0;
        for (int index = 0; index < line.Length;) {
            int length = char.IsHighSurrogate(line[index]) && index + 1 < line.Length &&
                char.IsLowSurrogate(line[index + 1]) ? 2 : 1;
            string character = line.Substring(index, length);
            int bytes = Encoding.UTF8.GetByteCount(character);
            if (current.Length > 0 && octets + bytes > maximumOctets) {
                output.Append(current).Append("\r\n "); current.Clear(); octets = 1;
            }
            current.Append(character); octets += bytes; index += length;
        }
        output.Append(current).Append("\r\n");
    }

    private static string Escape(string? value) => (value ?? string.Empty).Replace("\\", "\\\\")
        .Replace(";", "\\;").Replace(",", "\\,").Replace("\r\n", "\\n").Replace("\r", "\\n").Replace("\n", "\\n");

    private static string Unescape(string? value) {
        if (string.IsNullOrEmpty(value)) return string.Empty;
        var result = new StringBuilder(value!.Length);
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (character != '\\' || index + 1 >= value.Length) {
                result.Append(character);
                continue;
            }
            char escaped = value[++index];
            if (escaped == 'n' || escaped == 'N') result.Append('\n');
            // Google and older Apple cards also escape the colon, mostly in web addresses.
            else if (escaped is ',' or ';' or ':' or '\\') result.Append(escaped);
            else result.Append('\\').Append(escaped);
        }
        return result.ToString();
    }

    private static string? UnescapeOrNull(string? value) => string.IsNullOrWhiteSpace(value)
        ? null
        : Unescape(value);

    private static string EscapeUri(string value) => value.Replace("\r", string.Empty).Replace("\n", string.Empty);

    private sealed class VCardProperty {
        internal VCardProperty(string name, string value, string? group) {
            Name = name;
            Value = value;
            Group = group;
        }
        internal string Name { get; }
        internal string Value { get; set; }
        internal string? Group { get; }
        internal IDictionary<string, string> Parameters { get; } =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    }

    private enum VCardPhoneSlot {
        General,
        Work,
        Home,
        Mobile,
        PrimaryFax,
        HomeFax,
        BusinessFax,
        Assistant,
        Company,
        Car,
        Radio,
        Pager,
        Other,
        Callback,
        Telex,
        Text,
        Isdn
    }
}
