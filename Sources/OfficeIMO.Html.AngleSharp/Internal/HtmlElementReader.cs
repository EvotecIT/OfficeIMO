using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>Reads elements and their attributes without the per-call work of the DOM lookup methods.</summary>
internal static class HtmlElementReader {
    /// <summary>
    /// Same value as <see cref="IElement.GetAttribute(string)"/> for a name written in lower case. That method
    /// converts the name on every call, also for the many elements without any attribute.
    /// </summary>
    internal static string? GetLowerCaseNamedAttribute(this IElement element, string lowerCaseName) {
        INamedNodeMap attributes = element.Attributes;
        for (int index = 0; index < attributes.Length; index++) {
            IAttr attribute = attributes[index]!;
            if (string.Equals(attribute.Name, lowerCaseName, StringComparison.Ordinal)) return attribute.Value;
        }

        return null;
    }

    /// <summary>Whether the element has a class, without creating a token list for elements that have none.</summary>
    internal static bool HasClass(this IElement element, string className) =>
        element.GetLowerCaseNamedAttribute("class") != null && element.ClassList.Contains(className);
}

/// <summary>
/// Walks the elements below a node in document order. One child position is kept per open ancestor, and positions
/// advance by index: NextSibling searches the parent's child list, which would make wide lists quadratic.
/// </summary>
internal struct HtmlElementWalk {
    private (INodeList Children, int Index)[] _ancestors;
    private int _depth;

    internal HtmlElementWalk(INode root) {
        _ancestors = new (INodeList Children, int Index)[16];
        _ancestors[0] = (root.ChildNodes, 0);
        _depth = 1;
    }

    /// <summary>Returns the next element, or null when every element was returned.</summary>
    internal IElement? Next() {
        while (_depth > 0) {
            ref (INodeList Children, int Index) level = ref _ancestors[_depth - 1];
            if (level.Index >= level.Children.Length) {
                level = default;
                _depth--;
                continue;
            }

            if (level.Children[level.Index++] is not IElement element) continue;
            INodeList children = element.ChildNodes;
            if (children.Length > 0) {
                if (_depth == _ancestors.Length) Array.Resize(ref _ancestors, _depth * 2);
                _ancestors[_depth++] = (children, 0);
            }

            return element;
        }

        return null;
    }
}
