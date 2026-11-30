using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.OpenXml;

internal static partial class PowerPointMarkupCompatibility {
    internal static OfficeXmlNode SelectBranch(OfficeXmlNode alternate, params string[] supportedExtensions) =>
        SelectBranch(alternate, uri => Understands(uri, supportedExtensions));

    private static OfficeXmlNode SelectBranch(OfficeXmlNode alternate, Func<string?, bool> understands) {
        const int mc = OfficeXmlNamespaces.MarkupCompatibility;
        foreach (OfficeXmlNode choice in alternate.Children(mc, "Choice")) {
            string? requires = choice.Attribute("Requires");
            if (string.IsNullOrWhiteSpace(requires)) continue;
            string[] prefixes = requires!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            if (prefixes.All(prefix => understands(choice.LookupNamespace(prefix)))) return choice;
        }
        return alternate.Child(mc, "Fallback");
    }

    private static bool Understands(string? uri, string[] supportedExtensions) =>
        uri != null && (Array.IndexOf(supportedExtensions, uri) >= 0 ||
            OfficeXmlNamespaces.TryGetKnownId(uri, out int id) && OfficeXmlNamespaces.IsEcma376(id));
}
