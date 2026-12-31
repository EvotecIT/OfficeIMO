using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using System.Globalization;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects and compares XLSB workbook protection.</summary>
    internal static class XlsbWorkbookProtectionProjector {
        internal const string ElementName = "workbookProtection";
        internal const string WorkbookPrefix = "workbook", RevisionsPrefix = "revisions";
        private static readonly string[] SupportedAttributes = new[] { "workbookPassword", "revisionsPassword", "lockStructure", "lockWindows", "lockRevision" }
            .Concat(XlsbPasswordHash.AttributesFor(WorkbookPrefix)).Concat(XlsbPasswordHash.AttributesFor(RevisionsPrefix)).ToArray();

        internal static void Apply(OfficeXmlNode workbook, XlsbWorkbookProtection source) {
            if (source.IsEmpty) return;

            OfficeXmlNode protection = XlsbWorkbookMarkup.Add(workbook, ElementName);
            protection.SetBooleanAttribute("lockStructure", source.LockStructure);
            protection.SetBooleanAttribute("lockWindows", source.LockWindows);
            protection.SetBooleanAttribute("lockRevision", source.LockRevision);
            source.WorkbookPassword.Apply(protection, "workbookPassword", WorkbookPrefix);
            source.RevisionsPassword.Apply(protection, "revisionsPassword", RevisionsPrefix);
        }

        internal static bool Matches(OfficeXmlNode actual, XlsbWorkbookProtection? expected) {
            if (expected?.IsEmpty == true && actual.IsNone) return true;
            if (actual.IsNone || expected == null) return actual.IsNone && expected == null;
            if (actual.FirstChild.Exists || UnsupportedAttribute(actual) != null) return false;

            return XlsbPasswordHash.TryFromMarkup(actual, "workbookPassword", WorkbookPrefix) == expected.WorkbookPassword
                && XlsbPasswordHash.TryFromMarkup(actual, "revisionsPassword", RevisionsPrefix) == expected.RevisionsPassword
                && ReadLock(actual, "lockStructure") == expected.LockStructure
                && ReadLock(actual, "lockWindows") == expected.LockWindows
                && ReadLock(actual, "lockRevision") == expected.LockRevision;
        }

        internal static bool ReadLock(OfficeXmlNode protection, string name) =>
            XlsbWorkbookMarkup.ReadBoolean(protection, name) == true;

        internal static bool TryParsePassword(string? value, out ushort password) {
            password = 0;
            return string.IsNullOrWhiteSpace(value)
                || (value!.Length <= 4 && ushort.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out password));
        }

        internal static string? UnsupportedAttribute(OfficeXmlNode protection) => XlsbWorkbookMarkup.UnsupportedAttribute(protection, SupportedAttributes);
    }
}
