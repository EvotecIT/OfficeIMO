using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static class WordContentNodes {
    /// <summary>Whether this is a <c>w:</c> element with this name that is a model element: what a typed SDK test matched.</summary>
    internal static bool IsModel(this OfficeXmlNode element, string localName) =>
        element.IsW(localName) && element.IsModelElement();
}
