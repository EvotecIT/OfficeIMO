using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Selects which inline content controls a converter reads as the runs they hold.</summary>
    internal enum WordContentControlExpansion {
        /// <summary>Every content control is one object.</summary>
        None,
        /// <summary>Plain and rich text controls are read as their runs, so their formatting is kept.</summary>
        TextControls,
        /// <summary>Every control except a picture control is read as its runs.</summary>
        AllButPictures
    }

    internal static class WordContentControlExpansions {
        internal static bool Expands(WordContentControlExpansion expansion, OfficeXmlNode control) {
            OfficeXmlNode properties = control.WChild("sdtPr");
            if (!properties.WChild("picture").IsNone) return false;
            return expansion switch {
                WordContentControlExpansion.AllButPictures => true,
                WordContentControlExpansion.TextControls => IsTextControl(properties),
                _ => false
            };
        }

        // A control without a type element is a rich text control; w:text marks a plain text control.
        private static bool IsTextControl(OfficeXmlNode properties) {
            foreach (OfficeXmlNode child in properties.Children()) {
                if (child.NamespaceId == WordXml.W && child.LocalName is "equation" or "comboBox" or "date" or "docPartObj"
                    or "docPartList" or "dropDownList" or "picture" or "citation" or "group" or "bibliography") return false;
            }
            return !properties.Elements(WordXml.W14, "checkbox").Any()
                && !properties.Elements(WordXml.W15, "repeatingSection").Any()
                && !properties.Elements(WordXml.W15, "repeatingSectionItem").Any();
        }
    }
}
