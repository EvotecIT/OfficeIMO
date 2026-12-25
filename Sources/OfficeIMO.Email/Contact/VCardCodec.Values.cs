namespace OfficeIMO.Email;

internal static partial class VCardCodec {
    // Apple writes a birthday without a year as 1604, a leap year, and says so in this parameter.
    private const string OmitYearParameter = "X-APPLE-OMIT-YEAR";
    private const int UnknownYear = 1604;
    private const string MailingAddressProperty = "X-OFFICEIMO-MAILING-ADDRESS";
    private const string NoMailingAddress = "NONE";
    private const string MailingLabelProperty = "X-OFFICEIMO-MAILING-LABEL";

    private static void WriteDate(EmailContentLineOutput output, string name, DateTimeOffset? value) {
        if (value is not { } date) return;
        AppendLine(output, date.Year == UnknownYear
            ? string.Concat(name, ";", OmitYearParameter, "=1604:", date.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))
            : string.Concat(name, ":", FormatDate(date)));
    }

    private static DateTimeOffset? ReadDate(IEnumerable<VCardProperty> properties, string name) =>
        ReadDate(properties.FirstOrDefault(item => item.Name == name));

    private static DateTimeOffset? ReadDate(VCardProperty? property) {
        string? value = property?.Value.Trim();
        if (string.IsNullOrEmpty(value)) return null;
        // vCard 4.0 leaves an unknown year out: --0506 and, in cards that extend the older syntax, --05-06.
        if (value!.StartsWith("--", StringComparison.Ordinal)) {
            string monthAndDay = value.Substring(2).Replace("-", string.Empty);
            return monthAndDay.Length == 4 ? ParseDate(UnknownYear.ToString(CultureInfo.InvariantCulture) + monthAndDay) : null;
        }
        DateTimeOffset? date = ParseDate(value);
        return date.HasValue && OmitsYear(property!, date.Value) && ParseDate(UnknownYear.ToString(CultureInfo.InvariantCulture) +
            date.Value.ToString("MMdd", CultureInfo.InvariantCulture)) is { } withoutYear ? withoutYear : date;
    }

    private static bool OmitsYear(VCardProperty property, DateTimeOffset date) =>
        property.Parameters.TryGetValue(OmitYearParameter, out string? year) &&
        year.Trim().Equals(date.Year.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal);

    /// <summary>
    /// Returns the number of a TEL value. RFC 3966 URIs carry an extension as a parameter. A URI with other parameters is
    /// kept as it is, because a local number means nothing without its phone-context.
    /// </summary>
    private static string ReadPhone(string value) {
        string text = Unescape(value).Trim();
        if (!text.StartsWith("tel:", StringComparison.OrdinalIgnoreCase)) return text;
        string[] parts = text.Substring(4).Split(';');
        if (parts.Length > 2 || parts.Skip(1).Any(part => part.Length > 0 && !part.StartsWith("ext=", StringComparison.OrdinalIgnoreCase))) return text;
        string? extension = parts.Skip(1).FirstOrDefault(part => part.Length > 0);
        string number = Uri.UnescapeDataString(parts[0]);
        return extension is { Length: > 4 } ? string.Concat(number, " ext. ", Uri.UnescapeDataString(extension.Substring(4))) : number;
    }

    /// <summary>
    /// Writes each address once. Outlook stores the mailing address, which is the business address of the model, as a copy of
    /// the work, home or other address, so a copy is written as a reference to the address it repeats.
    /// </summary>
    private static void WriteAddresses(EmailContentLineOutput output, OutlookContact contact) {
        string? mailing = FindRepeatedAddress(contact);
        if (mailing == null) WriteAddress(output, contact.BusinessAddress, "WORK");
        WriteAddress(output, contact.HomeAddress, "HOME");
        WriteAddress(output, contact.OtherAddress, "OTHER");
        WriteAddress(output, contact.WorkAddress, "WORK");
        if (mailing == null) {
            // Without a business address before it, the work address would be read as the business address.
            if (IsEmpty(contact.BusinessAddress) && !IsEmpty(contact.WorkAddress)) AppendLine(output, string.Concat(MailingAddressProperty, ":", NoMailingAddress));
            return;
        }
        AppendLine(output, string.Concat(MailingAddressProperty, ":", mailing));
        string? label = (mailing == "WORK" ? contact.WorkAddress : mailing == "HOME" ? contact.HomeAddress : contact.OtherAddress).Formatted;
        if (!string.Equals(contact.BusinessAddress.Formatted, label, StringComparison.Ordinal)) {
            AppendText(output, MailingLabelProperty, contact.BusinessAddress.Formatted);
        }
    }

    private static string? FindRepeatedAddress(OutlookContact contact) {
        OutlookPostalAddress mailing = contact.BusinessAddress;
        return mailing.HasSameLocation(contact.WorkAddress) ? "WORK" :
            mailing.HasSameLocation(contact.HomeAddress) ? "HOME" :
            mailing.HasSameLocation(contact.OtherAddress) ? "OTHER" : null;
    }

    /// <summary>Returns the address that the mailing address repeats. Without the reference the first work address is used.</summary>
    private static VCardAddressSlot? GetMailingSlot(IEnumerable<VCardProperty> properties) =>
        GetValue(properties, MailingAddressProperty)?.Trim().ToUpperInvariant() switch {
            "WORK" => VCardAddressSlot.Work,
            "HOME" => VCardAddressSlot.Home,
            "OTHER" => VCardAddressSlot.Other,
            _ => null
        };

    private static OutlookPostalAddress GetAddress(OutlookContact contact, VCardAddressSlot slot) => slot switch {
        VCardAddressSlot.Home => contact.HomeAddress,
        VCardAddressSlot.Business => contact.BusinessAddress,
        VCardAddressSlot.Work => contact.WorkAddress,
        _ => contact.OtherAddress
    };

    /// <summary>
    /// Says which address of the contact every ADR and LABEL fills. Reading the card and reporting what does not fit both
    /// use this, so an address that replaces another one is always reported.
    /// </summary>
    private static List<KeyValuePair<VCardProperty, VCardAddressSlot>> AssignAddresses(IReadOnlyList<VCardProperty> properties) {
        VCardProperty[] entries = properties.Where(property => property.Name is "ADR" or "LABEL").ToArray();
        var slots = new VCardAddressSlot[entries.Length];
        // With a reference to the mailing address, a work address is always the work address itself.
        bool hasReference = GetMailingSlot(properties) != null ||
            string.Equals(GetValue(properties, MailingAddressProperty)?.Trim(), NoMailingAddress, StringComparison.OrdinalIgnoreCase);
        VCardAddressSlot firstWork = hasReference ? VCardAddressSlot.Work : VCardAddressSlot.Business;
        VCardAddressSlot nextAddress = firstWork;
        // A group names an address only when it holds just one.
        var groups = new Dictionary<string, int?>(StringComparer.OrdinalIgnoreCase);
        for (int index = 0; index < entries.Length; index++) {
            if (entries[index].Name != "ADR") continue;
            slots[index] = GetSlot(entries[index], nextAddress);
            if (IsWork(entries[index])) nextAddress = VCardAddressSlot.Work;
            if (entries[index].Group is { } group) groups[group] = groups.ContainsKey(group) ? null : index;
        }

        // A label belongs to the address of its group. Only the other labels go by type and order.
        var labelled = new HashSet<VCardAddressSlot>();
        var workLabels = new List<int>();
        for (int index = 0; index < entries.Length; index++) {
            if (entries[index].Name == "ADR") continue;
            if (entries[index].Group is { } group && groups.TryGetValue(group, out int? address) && address.HasValue) {
                slots[index] = slots[address.Value];
                labelled.Add(slots[index]);
            } else if (IsWork(entries[index])) workLabels.Add(index);
            else slots[index] = GetSlot(entries[index], firstWork);
        }
        VCardAddressSlot nextLabel = labelled.Contains(firstWork) ? VCardAddressSlot.Work : firstWork;
        if (workLabels.Count == 1) {
            // A single label for two work addresses belongs to the address before it.
            for (int index = 0; index < workLabels[0]; index++) {
                if (entries[index].Name == "ADR" && IsWork(entries[index]) && !labelled.Contains(slots[index])) nextLabel = slots[index];
            }
        }
        foreach (int index in workLabels) {
            slots[index] = nextLabel;
            nextLabel = VCardAddressSlot.Work;
        }
        return entries.Select((property, index) => new KeyValuePair<VCardProperty, VCardAddressSlot>(property, slots[index])).ToList();

        static VCardAddressSlot GetSlot(VCardProperty property, VCardAddressSlot work) => ContainsType(GetTypes(property), "HOME")
            ? VCardAddressSlot.Home
            : IsWork(property) ? work : VCardAddressSlot.Other;

        static bool IsWork(VCardProperty property) => !ContainsType(GetTypes(property), "HOME") && ContainsType(GetTypes(property), "WORK");
    }

    private enum VCardAddressSlot {
        Home,
        Business,
        Work,
        Other
    }
}
