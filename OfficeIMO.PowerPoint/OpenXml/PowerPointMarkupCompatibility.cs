using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.OpenXml;

internal static partial class PowerPointMarkupCompatibility {
    internal static OfficeXmlNode SelectBranch(OfficeXmlNode alternate, params string[] supportedExtensions) =>
        SelectBranch(alternate, uri => Understands(uri, supportedExtensions));

    internal static bool SupportsChoice(OfficeXmlNode choice, string[] supportedExtensions) =>
        SupportsChoice(choice, uri => Understands(uri, supportedExtensions));

    private static OfficeXmlNode SelectBranch(OfficeXmlNode alternate, Func<string?, bool> understands) =>
        alternate.Tree is { } tree
            ? new OfficeXmlNode(tree, OfficeMarkupCompatibility.SelectBranch(tree, alternate.Node, understands))
            : default;

    private static bool SupportsChoice(OfficeXmlNode choice, Func<string?, bool> understands) =>
        choice.Tree is { } tree && OfficeMarkupCompatibility.SupportsChoice(tree, choice.Node, understands);

    private static bool Understands(string? uri, string[] supportedExtensions) =>
        uri != null && (Array.IndexOf(supportedExtensions, uri) >= 0 || OfficeMarkupCompatibility.IsEcma376(uri));
}
