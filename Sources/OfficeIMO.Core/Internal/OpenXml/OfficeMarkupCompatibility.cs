namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>Selects the branch of an <c>mc:AlternateContent</c> element a consumer reads, for engines that keep the
/// alternatives in the tree and pick one when they walk it.</summary>
internal static class OfficeMarkupCompatibility {
    private const int Mc = OfficeXmlNamespaces.MarkupCompatibility;

    /// <summary>Whether a namespace URI is one of the ECMA-376 namespaces every consumer understands.</summary>
    internal static bool IsEcma376(string? uri) =>
        uri != null && OfficeXmlNamespaces.TryGetKnownId(uri, out int id) && OfficeXmlNamespaces.IsEcma376(id);

    /// <summary>
    /// The first <c>mc:Choice</c> whose required namespaces are all understood, else <c>mc:Fallback</c>, else
    /// <see cref="OfficeXmlTree.NoNode"/>. A choice without <c>Requires</c> is never selected.
    /// <paramref name="undeclaredPrefix"/> names the namespace of a prefix with no binding in scope, for producers that
    /// wrote the conventional prefix without declaring it; a prefix bound in scope always resolves to its binding.
    /// </summary>
    internal static int SelectBranch(OfficeXmlTree tree, int alternate, Func<string?, bool> understands,
        Func<string, string?>? undeclaredPrefix = null) {
        for (int choice = tree.FindChild(alternate, Mc, "Choice"); choice != OfficeXmlTree.NoNode;
            choice = tree.FindNextSibling(choice, Mc, "Choice")) {
            if (SupportsChoice(tree, choice, understands, undeclaredPrefix)) return choice;
        }
        return tree.FindChild(alternate, Mc, "Fallback");
    }

    /// <summary>Whether every prefix in the choice's <c>Requires</c> resolves to an understood namespace.</summary>
    internal static bool SupportsChoice(OfficeXmlTree tree, int choice, Func<string?, bool> understands,
        Func<string, string?>? undeclaredPrefix = null) {
        string? requires = tree.GetAttribute(choice, OfficeXmlNamespaces.None, "Requires");
        if (string.IsNullOrWhiteSpace(requires)) return false;
        foreach (string prefix in requires!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
            string? namespaceUri = tree.LookupNamespace(choice, prefix) ?? undeclaredPrefix?.Invoke(prefix);
            if (!understands(namespaceUri)) return false;
        }
        return true;
    }
}
