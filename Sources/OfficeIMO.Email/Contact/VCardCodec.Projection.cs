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
            "X-OFFICEIMO-HAS-PICTURE", MailingAddressProperty, MailingLabelProperty,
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

    /// <summary>The types that writing the number again from its field repeats.</summary>
    private static string[] GetExpressedPhoneTypes(VCardPhoneSlot slot) => slot switch {
        VCardPhoneSlot.Mobile => new[] { "CELL", "VOICE" },
        VCardPhoneSlot.Assistant => new[] { "X-ASSISTANT" },
        VCardPhoneSlot.Company => new[] { "WORK", "X-COMPANY" },
        VCardPhoneSlot.Car => new[] { "CAR" },
        VCardPhoneSlot.Radio => new[] { "X-RADIO" },
        VCardPhoneSlot.Callback => new[] { "X-CALLBACK" },
        VCardPhoneSlot.Telex => new[] { "X-TELEX" },
        VCardPhoneSlot.Text => new[] { "TEXT" },
        VCardPhoneSlot.Isdn => new[] { "ISDN" },
        VCardPhoneSlot.PrimaryFax => new[] { "PREF", "FAX" },
        VCardPhoneSlot.HomeFax => new[] { "HOME", "FAX" },
        VCardPhoneSlot.BusinessFax => new[] { "WORK", "FAX" },
        VCardPhoneSlot.Home => new[] { "HOME", "VOICE" },
        VCardPhoneSlot.Pager => new[] { "PAGER" },
        VCardPhoneSlot.Other => new[] { "OTHER", "VOICE" },
        VCardPhoneSlot.Work => new[] { "WORK", "VOICE" },
        _ => new[] { "PREF", "VOICE" }
    };
}
