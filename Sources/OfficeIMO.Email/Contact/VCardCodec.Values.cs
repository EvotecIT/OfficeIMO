namespace OfficeIMO.Email;

internal static partial class VCardCodec {
    // Apple writes a birthday without a year as 1604, a leap year, and says so in this parameter.
    private const string OmitYearParameter = "X-APPLE-OMIT-YEAR";
    private const int UnknownYear = 1604;
    private const string MailingAddressProperty = "X-OFFICEIMO-MAILING-ADDRESS";
    private const string MailingLabelProperty = "X-OFFICEIMO-MAILING-LABEL";

    private static void WriteDate(EmailContentLineOutput output, string name, DateTimeOffset? value) {
        if (value is not { } date) return;
        AppendLine(output, date.Year == UnknownYear
            ? string.Concat(name, ";", OmitYearParameter, "=1604:", date.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))
            : string.Concat(name, ":", FormatDate(date)));
    }

    private static DateTimeOffset? ReadDate(IEnumerable<VCardProperty> properties, string name) {
        VCardProperty? property = properties.FirstOrDefault(item => item.Name == name);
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
        if (mailing == null) return;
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

    /// <summary>Restores the mailing address from the address it repeats. Without the reference the first work address is used.</summary>
    private static OutlookPostalAddress? GetMailingAddress(IEnumerable<VCardProperty> properties, OutlookContact contact) =>
        GetValue(properties, MailingAddressProperty)?.Trim().ToUpperInvariant() switch {
            "WORK" => contact.WorkAddress,
            "HOME" => contact.HomeAddress,
            "OTHER" => contact.OtherAddress,
            _ => null
        };
}
