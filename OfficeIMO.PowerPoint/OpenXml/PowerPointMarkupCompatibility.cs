using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.OpenXml;

internal static partial class PowerPointMarkupCompatibility {
    internal static OfficeXmlNode SelectBranch(OfficeXmlNode alternate, params string[] supportedExtensions) =>
        SelectBranch(alternate, uri => Understands(uri, supportedExtensions));

    internal static bool SupportsChoice(OfficeXmlNode choice, string[] supportedExtensions) =>
        SupportsChoice(choice, uri => Understands(uri, supportedExtensions));

    private static OfficeXmlNode SelectBranch(OfficeXmlNode alternate, Func<string?, bool> understands) {
        const int mc = OfficeXmlNamespaces.MarkupCompatibility;
        foreach (OfficeXmlNode choice in alternate.Children(mc, "Choice")) {
            if (SupportsChoice(choice, understands)) return choice;
        }
        return alternate.Child(mc, "Fallback");
    }

    private static bool SupportsChoice(OfficeXmlNode choice, Func<string?, bool> understands) {
        string? requires = choice.Attribute("Requires");
        if (string.IsNullOrWhiteSpace(requires)) return false;
        string[] prefixes = requires!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        return prefixes.All(prefix => understands(choice.LookupNamespace(prefix)));
    }

    private static bool Understands(string? uri, string[] supportedExtensions) =>
        uri != null && (Array.IndexOf(supportedExtensions, uri) >= 0 ||
            OfficeXmlNamespaces.TryGetKnownId(uri, out int id) && OfficeXmlNamespaces.IsEcma376(id));
}
