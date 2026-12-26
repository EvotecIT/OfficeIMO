namespace OfficeIMO.Email.Store;

/// <summary>Maps the fields of a Notes contact or group to the shared contact and distribution-list models.</summary>
internal static class NsfContactProjection {
    internal const string UnmappedPrefix = "Nsf:Contact:";

    // The three fields for telephone numbers without a type hold mail addresses in the contact form.
    private static readonly string[] MailFields = {
        "InternetAddress", "MailAddress", "email_1", "mobileEmail", "miscPhone1", "miscPhone2", "miscPhone3", "email_5"
    };
    // Fields of the contact form without a place in the shared model.
    private static readonly string[] OtherFields = { "AltFullName", "Blogsite", "Custom1", "Custom2", "Custom3" };

    internal static void ApplyContact(EmailDocument document, NsfFields fields, Action<string, string> report) {
        var contact = new OutlookContact();
        var unmapped = new List<string>();
        document.OutlookItemKind = OutlookItemKind.Contact;
        document.MessageClass = "IPM.Contact";
        document.Contact = contact;
        contact.Prefix = fields.Text("Title");
        contact.GivenName = fields.Text("FirstName");
        contact.MiddleName = fields.Text("MiddleInitial");
        contact.Surname = fields.Text("LastName");
        contact.Generation = fields.Text("Suffix");
        contact.NickName = fields.Text("ShortName");
        contact.CompanyName = fields.Text("CompanyName");
        contact.JobTitle = fields.Text("JobTitle");
        contact.Department = fields.Text("Department");
        contact.OfficeLocation = fields.Text("Location");
        contact.ManagerName = fields.Text("Manager") is { } manager ? NsfMessageReader.Abbreviate(manager) : null;
        contact.AssistantName = fields.Text("Assistant") is { } assistant ? NsfMessageReader.Abbreviate(assistant) : null;
        contact.SpouseName = fields.Text("Spouse");
        foreach (string child in fields.Texts("Children")) if (!string.IsNullOrWhiteSpace(child)) contact.Children.Add(child.Trim());
        contact.Birthday = Date("Birthday");
        contact.WeddingAnniversary = Date("Anniversary");
        contact.BusinessHomePage = fields.Text("WebSite");
        contact.InstantMessagingAddress = fields.Text("SametimeLogin");

        ApplyAddress(contact.BusinessAddress, fields, "Office");
        ApplyAddress(contact.HomeAddress, fields, string.Empty);
        ApplyAddress(contact.OtherAddress, fields, "Other");
        contact.Phones.Business = fields.Text("OfficePhoneNumber");
        contact.Phones.Business2 = fields.Text("PhoneNumber_9");
        contact.Phones.BusinessFax = fields.Text("OfficeFAXPhoneNumber");
        contact.Phones.Home = fields.Text("PhoneNumber");
        contact.Phones.Home2 = fields.Text("PhoneNumber_10");
        contact.Phones.HomeFax = fields.Text("HomeFAXPhoneNumber");
        contact.Phones.Mobile = fields.Text("CellPhoneNumber");
        contact.Phones.Other = fields.Text("PersPager");
        contact.Phones.Pager = fields.Text("PhoneNumber_6");
        contact.Phones.Assistant = fields.Text("PhoneNumber_8");

        string? fullName = fields.Text("FullName");
        contact.DisplayName = Join(contact.GivenName, contact.MiddleName, contact.Surname) ??
            (fullName == null ? null : NsfMessageReader.Abbreviate(fullName)) ?? contact.CompanyName;
        ApplyMail();
        contact.DisplayName ??= contact.Email1.Address;
        document.Subject = contact.DisplayName;

        foreach (string name in OtherFields) if (fields.Text(name) is { } value) Keep(name, value);
        if (unmapped.Count > 0) {
            report("EMAIL_STORE_NSF_CONTACT_FIELDS_UNMAPPED", "Fields of a contact have no place in other formats and are kept only as item properties: " +
                string.Join(", ", unmapped) + ".");
        }

        void Keep(string name, string value) {
            document.Properties[UnmappedPrefix + name] = value;
            unmapped.Add(name);
        }

        void ApplyMail() {
            var known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var slots = new Queue<OutlookContactEmailAddress>(new[] { contact.Email1, contact.Email2, contact.Email3 });
            var native = new List<(string Name, string Value)>();
            foreach ((string name, string value, string? address) in ReadMail(fields)) {
                if (address == null) {
                    native.Add((name, value));
                    continue;
                }
                if (!known.Add(address)) continue;
                if (slots.Count == 0) {
                    Keep(name, value);
                    continue;
                }
                OutlookContactEmailAddress slot = slots.Dequeue();
                slot.Address = address;
                slot.AddressType = "SMTP";
                slot.DisplayName = contact.DisplayName;
            }
            // An address in a Notes domain only works on a Domino server, so it is no loss next to an internet address.
            foreach ((string name, string value) in native) {
                if (known.Count > 0) document.Properties[UnmappedPrefix + name] = value;
                else Keep(name, value);
            }
        }

        DateTimeOffset? Date(string name) {
            List<NsfTime> times = fields.Times(name);
            if (times.Count > 0 && times[0].ToDate(null) is { } date) return new DateTimeOffset(date, TimeSpan.Zero);
            if (times.Count > 0) Keep(name, times[0].Utc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture));
            else if (fields.Text(name) is { } text) Keep(name, text);
            return null;
        }
    }

    internal static void ApplyGroup(EmailDocument document, NsfFields fields, Func<string, EmailAddress?> findAddress, Action<string, string> report) {
        var list = new OutlookDistributionList { Name = fields.Text("ListName") };
        document.OutlookItemKind = OutlookItemKind.DistributionList;
        document.MessageClass = "IPM.DistList";
        document.DistributionList = list;
        document.Subject = list.Name;
        document.Body.Text ??= fields.Text("ListDescription");
        int unresolved = 0;
        foreach (string member in fields.Texts("Members")) {
            if (string.IsNullOrWhiteSpace(member)) continue;
            EmailAddress address = NsfMessageReader.CreateAddress(member.Trim(), null);
            if (EmailSmtpAddress.NormalizeValue(address.Address) == null) {
                if (findAddress(member.Trim()) is { } known) address = known;
                else unresolved++;
            }
            list.Add(address);
        }
        if (unresolved > 0) {
            report("EMAIL_STORE_NSF_GROUP_MEMBER_UNRESOLVED", "Only the names of some members of a contact group are kept, because this database has no internet address for them: " +
                unresolved.ToString(CultureInfo.InvariantCulture) + ".");
        }
    }

    /// <summary>The first internet address of a contact.</summary>
    internal static string? FindAddress(NsfFields fields) => ReadMail(fields).Select(field => field.Address).FirstOrDefault(address => address != null);

    /// <summary>Reads the fields with mail addresses. The address is null when a field has none for the internet.</summary>
    private static IEnumerable<(string Name, string Value, string? Address)> ReadMail(NsfFields fields) {
        foreach (string name in MailFields) {
            if (fields.Text(name) is { } value)
                yield return (name, value, EmailSmtpAddress.NormalizeValue(NsfMessageReader.CreateAddress(value, null).Address));
        }
    }

    private static void ApplyAddress(OutlookPostalAddress address, NsfFields fields, string prefix) {
        address.Street = fields.Text(prefix + "StreetAddress");
        address.City = fields.Text(prefix + "City");
        address.StateOrProvince = fields.Text(prefix + "State");
        address.PostalCode = fields.Text(prefix + "Zip");
        address.Country = fields.Text(prefix + "Country");
    }

    private static string? Join(params string?[] parts) {
        string joined = string.Join(" ", parts.Where(part => part != null));
        return joined.Length == 0 ? null : joined;
    }
}
