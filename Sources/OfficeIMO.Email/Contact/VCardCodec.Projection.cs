namespace OfficeIMO.Email;

internal static partial class VCardCodec {
    private static readonly HashSet<string> RepeatableProjectedVCardProperties = new HashSet<string>(
        StringComparer.OrdinalIgnoreCase) {
            "ADR", "CATEGORIES", "EMAIL", "LABEL", "TEL", "URL", "X-MS-CHILD"
        };

    private static readonly HashSet<string> ProjectedVCardExtensions = new HashSet<string>(
        StringComparer.OrdinalIgnoreCase) {
            "X-MS-ASSISTANT", "X-MS-CHILD", "X-MS-FILE-AS", "X-MS-HTML", "X-MS-INITIALS",
            "X-MS-LOCATION", "X-MS-MANAGER", "X-MS-OFFICE", "X-MS-SPOUSE",
            "X-OFFICEIMO-HAS-PICTURE", MailingAddressProperty,
            "X-OFFICEIMO-EMAIL1-DISPLAY-NAME", "X-OFFICEIMO-EMAIL1-ORIGINAL-DISPLAY-NAME",
            "X-OFFICEIMO-EMAIL2-DISPLAY-NAME", "X-OFFICEIMO-EMAIL2-ORIGINAL-DISPLAY-NAME",
            "X-OFFICEIMO-EMAIL3-DISPLAY-NAME", "X-OFFICEIMO-EMAIL3-ORIGINAL-DISPLAY-NAME",
            "X-OFFICEIMO-BUSINESS-COUNTRY-CODE", "X-OFFICEIMO-HOME-COUNTRY-CODE",
            "X-OFFICEIMO-OTHER-COUNTRY-CODE", "X-OFFICEIMO-WORK-COUNTRY-CODE"
        };

    private static readonly HashSet<string> ProjectedVCardProperties = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "ADR", "ANNIVERSARY", "BDAY", "CATEGORIES", "CLASS", "EMAIL", "FN", "IMPP", "KIND", "LABEL", "LANG", "N", "NICKNAME",
        "NOTE", "ORG", "PHOTO", "ROLE", "TEL", "TITLE", "URL", "VERSION"
    };

    /// <summary>Names the properties of a card that have no field on a contact.</summary>
    internal static string[] FindUnprojectedProperties(ContentLineComponent card) => card.Properties
        .Select(property => property.Name.ToUpperInvariant())
        .Where(name => !ProjectedVCardProperties.Contains(name) && !ProjectedVCardExtensions.Contains(name))
        .Distinct(StringComparer.Ordinal).ToArray();

    private static bool HasUnprojectedExtension(IEnumerable<VCardProperty> properties) =>
        properties.Any(property => IsExtensionPropertyName(property.Name) &&
            !ProjectedVCardExtensions.Contains(property.Name));

    private static bool IsExtensionPropertyName(string name) =>
        name.StartsWith("X-", StringComparison.OrdinalIgnoreCase) ||
        name.IndexOf(".X-", StringComparison.OrdinalIgnoreCase) >= 0;

    private static bool HasDuplicateVCardSingletons(IEnumerable<VCardProperty> properties) =>
        properties.Where(property => !RepeatableProjectedVCardProperties.Contains(property.Name))
            .GroupBy(property => property.Name, StringComparer.OrdinalIgnoreCase)
            .Any(group => group.Skip(1).Any());

    private static bool HasUnpreservedPropertyParameters(IEnumerable<VCardProperty> properties) =>
        properties.Any(property => {
            if (property.Parameters.Count == 0 || property.Name == "EMAIL" || property.Name == "TEL" ||
                property.Name == "ADR" || property.Name == "LABEL" || property.Name == "URL" ||
                HasOnlyDateParameters(property)) return false;
            if (property.Name == "PHOTO") return HasUnsupportedPhotoParameters(property);
            bool decodedQuotedPrintable = property.Parameters.TryGetValue("ENCODING", out string? encoding) &&
                (encoding.Equals("QUOTED-PRINTABLE", StringComparison.OrdinalIgnoreCase) ||
                 encoding.Equals("QP", StringComparison.OrdinalIgnoreCase));
            return !decodedQuotedPrintable || property.Parameters.Keys.Any(parameter =>
                !parameter.Equals("ENCODING", StringComparison.OrdinalIgnoreCase) &&
                !parameter.Equals("CHARSET", StringComparison.OrdinalIgnoreCase));
        });

    private static bool HasUnsupportedEmailSlot(VCardProperty property, int index, string types) {
        bool preferred = ContainsType(types, "PREF") || property.Parameters.ContainsKey("PREF");
        bool expectedSlot = index == 0
            ? ContainsType(types, "WORK") && preferred
            : index == 1
                ? ContainsType(types, "HOME") && !preferred
                : ContainsType(types, "OTHER") && !preferred;
        string[] allowedTypes = index == 0
            ? new[] { "WORK", "PREF", "INTERNET" }
            : index == 1
                ? new[] { "HOME", "INTERNET" }
                : new[] { "OTHER", "INTERNET" };
        return !expectedSlot || HasUnsupportedParameters(property, "TYPE", "PREF") ||
            HasUnsupportedTypeTokens(types, allowedTypes);
    }

    private static bool HasUnsupportedPhoneSlot(VCardProperty property, VCardPhoneSlot slot, int count,
        string types) {
        if (HasUnsupportedParameters(property, "TYPE", "PREF")) return true;
        bool preferred = ContainsType(types, "PREF") || property.Parameters.ContainsKey("PREF");
        string[] allowedTypes;
        bool requiredTypePresent;
        switch (slot) {
            case VCardPhoneSlot.Mobile:
                allowedTypes = new[] { "CELL", "VOICE" }; requiredTypePresent = ContainsType(types, "CELL"); break;
            case VCardPhoneSlot.Assistant:
                allowedTypes = new[] { "X-ASSISTANT" }; requiredTypePresent = ContainsType(types, "X-ASSISTANT"); break;
            case VCardPhoneSlot.Company:
                allowedTypes = new[] { "WORK", "X-COMPANY" }; requiredTypePresent = ContainsType(types, "X-COMPANY"); break;
            case VCardPhoneSlot.Car:
                allowedTypes = new[] { "CAR" }; requiredTypePresent = ContainsType(types, "CAR"); break;
            case VCardPhoneSlot.Radio:
                allowedTypes = new[] { "X-RADIO" }; requiredTypePresent = ContainsType(types, "X-RADIO"); break;
            case VCardPhoneSlot.Callback:
                allowedTypes = new[] { "X-CALLBACK" }; requiredTypePresent = ContainsType(types, "X-CALLBACK"); break;
            case VCardPhoneSlot.Telex:
                allowedTypes = new[] { "X-TELEX" }; requiredTypePresent = ContainsType(types, "X-TELEX"); break;
            case VCardPhoneSlot.Text:
                allowedTypes = new[] { "TEXT" }; requiredTypePresent = ContainsType(types, "TEXT"); break;
            case VCardPhoneSlot.Isdn:
                allowedTypes = new[] { "ISDN" }; requiredTypePresent = ContainsType(types, "ISDN"); break;
            case VCardPhoneSlot.PrimaryFax:
                allowedTypes = new[] { "PREF", "FAX" }; requiredTypePresent = preferred && ContainsType(types, "FAX"); break;
            case VCardPhoneSlot.HomeFax:
                allowedTypes = new[] { "HOME", "FAX" }; requiredTypePresent = ContainsType(types, "HOME") && ContainsType(types, "FAX"); break;
            case VCardPhoneSlot.BusinessFax:
                allowedTypes = new[] { "WORK", "FAX" }; requiredTypePresent = ContainsType(types, "WORK") && ContainsType(types, "FAX"); break;
            case VCardPhoneSlot.Home:
                allowedTypes = new[] { "HOME", "VOICE" }; requiredTypePresent = ContainsType(types, "HOME") && !preferred; break;
            case VCardPhoneSlot.Pager:
                allowedTypes = new[] { "PAGER" }; requiredTypePresent = ContainsType(types, "PAGER"); break;
            case VCardPhoneSlot.Other:
                allowedTypes = new[] { "OTHER", "VOICE" }; requiredTypePresent = ContainsType(types, "OTHER") && !preferred; break;
            case VCardPhoneSlot.Work:
                allowedTypes = new[] { "WORK", "VOICE" }; requiredTypePresent = ContainsType(types, "WORK") && !preferred; break;
            default:
                allowedTypes = new[] { "PREF", "VOICE" }; requiredTypePresent = preferred && count == 1; break;
        }
        return !requiredTypePresent || HasUnsupportedTypeTokens(types, allowedTypes);
    }

    private static bool HasAddressSlotOverflow(IEnumerable<VCardProperty> properties) =>
        HasAddressSlotOverflow(properties, "ADR") || HasAddressSlotOverflow(properties, "LABEL");

    private static bool HasUnprojectedAddressComponents(IEnumerable<VCardProperty> properties) =>
        properties.Where(property => property.Name == "ADR").Any(property => {
            string[] values = SplitEscaped(property.Value, ';');
            return !string.IsNullOrWhiteSpace(ValueAt(values, 1));
        });

    private static bool HasUnsupportedAddressTypes(IEnumerable<VCardProperty> properties) =>
        properties.Where(property => property.Name == "ADR" || property.Name == "LABEL").Any(property => {
            string types = property.Parameters.TryGetValue("TYPE", out string? type) ? type : string.Empty;
            int addressTypes = new[] { "HOME", "WORK", "OTHER" }.Count(value => ContainsType(types, value));
            string[] allowedParameters = property.Name == "ADR" ? new[] { "TYPE", "LABEL" } : new[] { "TYPE" };
            return addressTypes > 1 || HasUnsupportedParameters(property, allowedParameters) ||
                HasUnsupportedTypeTokens(types, "HOME", "WORK", "OTHER");
        });

    private static bool HasAddressSlotOverflow(IEnumerable<VCardProperty> properties, string propertyName) {
        int homeCount = 0;
        int workCount = 0;
        int otherCount = 0;
        foreach (VCardProperty property in properties.Where(property => property.Name == propertyName)) {
            string types = property.Parameters.TryGetValue("TYPE", out string? type) ? type : string.Empty;
            if (ContainsType(types, "HOME")) homeCount++;
            else if (ContainsType(types, "WORK")) workCount++;
            else otherCount++;
        }
        return homeCount > 1 || workCount > 2 || otherCount > 1;
    }

    private static bool HasUrlSlotOverflow(IEnumerable<VCardProperty> properties) {
        int homeCount = 0;
        int workCount = 0;
        foreach (VCardProperty property in properties.Where(property => property.Name == "URL")) {
            string types = property.Parameters.TryGetValue("TYPE", out string? type) ? type : string.Empty;
            if (ContainsType(types, "HOME")) homeCount++;
            else workCount++;
        }
        return homeCount > 1 || workCount > 1;
    }

    private static bool HasUnsupportedUrlTypes(IEnumerable<VCardProperty> properties) =>
        properties.Where(property => property.Name == "URL").Any(property => {
            string types = property.Parameters.TryGetValue("TYPE", out string? type) ? type : string.Empty;
            return HasUnsupportedParameters(property, "TYPE") ||
                HasUnsupportedTypeTokens(types, "HOME", "WORK") ||
                ContainsType(types, "HOME") && ContainsType(types, "WORK");
        });

    private static bool HasUnsupportedParameters(VCardProperty property, params string[] allowed) =>
        property.Parameters.Keys.Any(parameter => !allowed.Any(value =>
            value.Equals(parameter, StringComparison.OrdinalIgnoreCase)));

    private static bool HasUnsupportedTypeTokens(string types, params string[] allowed) => types.Split(',')
        .Select(value => value.Trim()).Where(value => value.Length > 0)
        .Any(value => !allowed.Any(allowedType => allowedType.Equals(value, StringComparison.OrdinalIgnoreCase)));
}
