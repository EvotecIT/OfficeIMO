using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Maps the field list of a Zimbra contact to the shared contact and distribution-list models.</summary>
internal static class ZimbraContactProjection {
    internal const string UnmappedPrefix = "Zimbra:Contact:";

    /// <summary>Contact fields by name. Early exports store them directly instead of under <c>fld</c>.</summary>
    internal static IReadOnlyDictionary<string, ZimbraEncodedValue> Fields(ZimbraEncodedValue metadata) =>
        metadata["fld"].IsMap ? metadata["fld"].Members : metadata.Members;

    internal static void Apply(EmailDocument document, ZimbraEncodedValue metadata,
        Func<string, EmailAddress?> findAddress, Action<string, string> report) {
        var fields = new FieldReader(Fields(metadata));
        string? notes = fields.Take("notes");
        document.Body.Text = notes ?? document.Body.Text;
        document.MessageMetadata.Sensitivity = null;
        if (string.Equals(fields.Take("type"), "group", StringComparison.OrdinalIgnoreCase)) {
            ApplyGroup(document, fields, findAddress, report);
        } else {
            ApplyContact(document, fields, report);
        }
        foreach (KeyValuePair<string, string> field in fields.Remaining()) {
            document.Properties[UnmappedPrefix + field.Key] = field.Value;
        }
    }

    private static void ApplyContact(EmailDocument document, FieldReader fields, Action<string, string> report) {
        var contact = document.Contact ?? new OutlookContact();
        document.OutlookItemKind = OutlookItemKind.Contact;
        document.MessageClass = "IPM.Contact";
        document.Contact = contact;
        contact.GivenName = fields.Take("firstName");
        contact.MiddleName = fields.Take("middleName");
        contact.Surname = fields.Take("lastName");
        contact.Prefix = fields.Take("namePrefix");
        contact.Generation = fields.Take("nameSuffix");
        contact.Initials = fields.Take("initials");
        contact.NickName = fields.Take("nickname");
        contact.CompanyName = fields.Take("company");
        contact.Department = fields.Take("department");
        contact.JobTitle = fields.Take("jobTitle");
        contact.OfficeLocation = fields.Take("office");
        contact.Profession = fields.Take("otherProfession");
        contact.ManagerName = fields.Take("otherMgrName");
        contact.AssistantName = fields.Take("otherAsstName");
        contact.Birthday = Date(fields, "birthday", report);
        contact.WeddingAnniversary = Date(fields, "anniversary", report);

        ApplyAddress(contact.BusinessAddress, fields, "work");
        ApplyAddress(contact.HomeAddress, fields, "home");
        ApplyAddress(contact.OtherAddress, fields, "other");
        contact.Phones.Business = fields.Take("workPhone");
        contact.Phones.Business2 = fields.Take("workPhone2");
        contact.Phones.BusinessFax = fields.Take("workFax");
        contact.Phones.Home = fields.Take("homePhone");
        contact.Phones.Home2 = fields.Take("homePhone2");
        contact.Phones.HomeFax = fields.Take("homeFax");
        contact.Phones.Mobile = fields.Take("mobilePhone") ?? fields.Take("workMobile");
        contact.Phones.Other = fields.Take("otherPhone");
        contact.Phones.Pager = fields.Take("pager");
        contact.Phones.Car = fields.Take("carPhone");
        contact.Phones.Assistant = fields.Take("assistantPhone");
        contact.Phones.CompanyMain = fields.Take("companyPhone");
        contact.Phones.Callback = fields.Take("callbackPhone");
        contact.BusinessHomePage = fields.Take("workURL");
        contact.PersonalHomePage = fields.Take("homeURL");
        contact.InstantMessagingAddress = fields.Take("imAddress1") ?? fields.Take("imAddress");

        string? name = fields.Take("fullName") ?? Join(" ", contact.GivenName, contact.MiddleName, contact.Surname) ?? contact.CompanyName;
        int slot = 0;
        foreach (string address in fields.TakeEmails(3)) {
            OutlookContactEmailAddress target = slot == 0 ? contact.Email1 : slot == 1 ? contact.Email2 : contact.Email3;
            target.Address = address;
            target.AddressType = "SMTP";
            target.DisplayName = name;
            slot++;
        }
        contact.DisplayName = name ?? contact.Email1.Address;
        contact.FileAs = FileAs(fields.Take("fileAs"), contact);
        document.Subject = contact.DisplayName;
    }

    private static void ApplyGroup(EmailDocument document, FieldReader fields,
        Func<string, EmailAddress?> findAddress, Action<string, string> report) {
        var list = new OutlookDistributionList { Name = fields.Take("nickname") ?? fields.Take("fullName") ?? fields.Take("fileAs") };
        document.OutlookItemKind = OutlookItemKind.DistributionList;
        document.MessageClass = "IPM.DistList";
        document.Contact = null;
        document.DistributionList = list;
        document.Subject = list.Name;
        foreach (EmailAddress address in MimeAddressParser.ParseMany(fields.Take("dlist"))) list.Add(address);
        // Newer servers keep members as typed references: inline addresses, contacts and directory entries.
        ZimbraEncodedValue? members = fields.TakeMap("groupMember", out bool malformed);
        if (malformed) {
            report("EMAIL_STORE_ZIMBRA_GROUP_MEMBERS_INVALID",
                "The member list of a contact group could not be read; its text is kept as an item property.");
        }
        if (members == null) return;
        foreach (ZimbraEncodedValue member in members["m"].Items) {
            string? value = member["v"].Text;
            if (string.IsNullOrWhiteSpace(value)) continue;
            EmailAddress? address = null;
            if (member["t"].Text == "I") address = MimeAddressParser.ParseMany(value).FirstOrDefault();
            else if (member["t"].Text == "C") address = findAddress(value!);
            if (address != null) list.Add(address);
            else {
                report("EMAIL_STORE_ZIMBRA_GROUP_MEMBER_UNRESOLVED",
                    "A contact group member refers to an entry that is not in the export, so its address is unknown.");
            }
        }
    }

    /// <summary>The first email address of a contact that a group refers to.</summary>
    internal static EmailAddress? AddressOf(ZimbraEncodedValue contact) {
        var fields = new FieldReader(Fields(contact));
        string? mailbox = fields.TakeEmails(1).FirstOrDefault();
        return mailbox == null ? null : new EmailAddress(mailbox, fields.Take("fullName") ??
            Join(" ", fields.Take("firstName"), fields.Take("lastName")));
    }

    private static void ApplyAddress(OutlookPostalAddress address, FieldReader fields, string prefix) {
        address.Street = fields.Take(prefix + "Street");
        address.City = fields.Take(prefix + "City");
        address.StateOrProvince = fields.Take(prefix + "State");
        address.PostalCode = fields.Take(prefix + "PostalCode");
        address.Country = fields.Take(prefix + "Country");
    }

    private static DateTimeOffset? Date(FieldReader fields, string name, Action<string, string> report) {
        string? value = fields.Peek(name);
        if (value == null) return null;
        if (DateTime.TryParseExact(value.Trim(), new[] { "yyyy-MM-dd", "yyyyMMdd" }, CultureInfo.InvariantCulture,
                DateTimeStyles.None, out DateTime date)) {
            fields.Take(name);
            return new DateTimeOffset(date, TimeSpan.Zero);
        }
        report("EMAIL_STORE_ZIMBRA_CONTACT_DATE_UNSUPPORTED",
            "A contact date has no year or an unknown form; its text is kept as an item property.");
        return null;
    }

    /// <summary>Zimbra stores a rule number, or 8 followed by the chosen text.</summary>
    private static string? FileAs(string? value, OutlookContact contact) => value switch {
        null => null,
        "1" => Join(", ", contact.Surname, contact.GivenName),
        "2" => Join(" ", contact.GivenName, contact.Surname),
        "3" => contact.CompanyName,
        _ when value.StartsWith("8:", StringComparison.Ordinal) => value.Substring(2),
        _ => null
    };

    private static string? Join(string separator, params string?[] parts) {
        string joined = string.Join(separator, parts.Where(static part => !string.IsNullOrWhiteSpace(part)));
        return joined.Length == 0 ? null : joined;
    }

    /// <summary>Hands out each field once, so whatever is left has no place in the shared model.</summary>
    private sealed class FieldReader {
        private readonly IReadOnlyDictionary<string, ZimbraEncodedValue> _fields;
        private readonly HashSet<string> _taken = new HashSet<string>(StringComparer.Ordinal);

        internal FieldReader(IReadOnlyDictionary<string, ZimbraEncodedValue> fields) => _fields = fields;

        internal string? Peek(string name) => _fields.TryGetValue(name, out ZimbraEncodedValue? value) &&
            !string.IsNullOrWhiteSpace(value.Text) ? value.Text : null;

        internal string? Take(string name) {
            string? value = Peek(name);
            if (value != null) _taken.Add(name);
            return value;
        }

        /// <summary>Reads a nested map. A malformed one stays among the remaining fields.</summary>
        internal ZimbraEncodedValue? TakeMap(string name, out bool malformed) {
            malformed = false;
            if (!_fields.TryGetValue(name, out ZimbraEncodedValue? value) || value.Text?.Length == 0) return null;
            ZimbraEncodedValue? map = value.IsMap ? value : ZimbraEncodedValue.TryParse(value.Text, 100_000);
            malformed = map is not { IsMap: true };
            if (malformed) return null;
            _taken.Add(name);
            return map;
        }

        internal IEnumerable<string> TakeEmails(int maximum) {
            foreach (string prefix in new[] { "email", "workEmail", "homeEmail" }) {
                foreach (string name in _fields.Keys.Where(name => IsNumbered(name, prefix))
                             .OrderBy(static name => name.Length).ThenBy(static name => name, StringComparer.Ordinal).ToArray()) {
                    if (maximum == 0) yield break;
                    string? value = Take(name);
                    if (value == null) continue;
                    maximum--;
                    yield return value.Trim();
                }
            }
        }

        internal IEnumerable<KeyValuePair<string, string>> Remaining() => _fields
            .Where(field => !_taken.Contains(field.Key) && !string.IsNullOrWhiteSpace(field.Value.Text))
            .Select(static field => new KeyValuePair<string, string>(field.Key, field.Value.Text!));

        private static bool IsNumbered(string name, string prefix) => name.StartsWith(prefix, StringComparison.Ordinal) &&
            name.Skip(prefix.Length).All(static character => character is >= '0' and <= '9');
    }
}
