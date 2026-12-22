using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Word {
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class WordTableOfContents {
        private string? _retainedOwnedPlaceholderText;
        internal const string PlaceholderPrefix = "OfficeIMO_TocPlaceholder_";

        private string GetPlaceholderText() {
            const int W = TocNamespace;
            OfficeXmlNode placeholder = GetPlaceholderPart();
            if (placeholder.Exists) return ReadPlaceholderText(placeholder);
            if (_document.IsDisposed && _retainedOwnedPlaceholderText != null) return _retainedOwnedPlaceholderText;

            foreach (OfficeXmlNode paragraph in ContentNode.Children(W, "p")) {
                foreach (OfficeXmlNode field in paragraph.Children(W, "fldSimple")) {
                    if (IsGeneratedListInstruction(field.Attribute(W, "instr"))) return FirstText(field).InnerText;
                }
            }
            return string.Empty;
        }


        private OfficeXmlNode GetPlaceholderPart() {
            const int W = TocNamespace;
            OfficeXmlNode control = SdtNode;

            string? name = control.Child(W, "sdtPr").Child(W, "placeholder").Child(W, "docPart").Attribute(W, "val");
            if (name != null) {
                foreach (OfficeXmlNode part in GetGlossaryRoot(create: false).Child(W, "docParts").Children(W, "docPart")) {
                    if (PlaceholderName(part) == name) return RetainPlaceholderPart(part);
                }
            }
            return RetainPlaceholderPart(default);
        }

        private OfficeXmlNode RetainPlaceholderPart(OfficeXmlNode part) {
            _retainedOwnedPlaceholderText = part.Exists ? ReadPlaceholderText(part) : null;
            return part;
        }

        private static string ReadPlaceholderText(OfficeXmlNode part) =>
            string.Concat(WordFieldInventory.EnumerateFieldContent(part.Child(TocNamespace, "docPartBody"))
                .Where(node => node.Is(TocNamespace, "t")).Select(node => node.InnerText));

        private void SetPlaceholderText(string value) {
            const int W = TocNamespace;
            PreservePlaceholderText(value);
            OfficeXmlNode content = ContentNode;
            foreach (OfficeXmlNode paragraph in content.Children(W, "p")) {
                if (IsGeneratedResultStyle(paragraph.Child(W, "pPr").Child(W, "pStyle").Attribute(W, "val"))) return;
            }

            OfficeXmlNode text = default;
            foreach (OfficeXmlNode field in WordFieldInventory.EnumerateFieldContent(content)) {
                if (!field.Is(W, "fldSimple") || !IsGeneratedListInstruction(field.Attribute(W, "instr"))) continue;
                text = FirstText(field);
                break;
            }

            if (text.IsNone) {
                foreach (OfficeXmlNode paragraph in content.Children(W, "p")) {
                    if (!WordFieldInventory.EnumerateFieldContent(paragraph)
                        .Any(code => code.Is(W, "instrText") && IsGeneratedListInstruction(code.InnerText))) continue;
                    text = FirstText(paragraph);
                    if (text.Exists) break;
                }
            }
            if (text.Exists) text.SetInnerText(value ?? string.Empty);
        }

        private static OfficeXmlNode FirstText(OfficeXmlNode root) =>
            WordFieldInventory.EnumerateFieldContent(root).FirstOrDefault(node => node.Is(TocNamespace, "t"));

        private static bool IsGeneratedListInstruction(string? instruction) {
            WordFieldType? type = string.IsNullOrWhiteSpace(instruction) ? null : WordFieldInventory.ParseInstruction(instruction!).FieldType;
            return type == WordFieldType.TOC || type == WordFieldType.Index;
        }

        internal static string? PlaceholderName(OfficeXmlNode part) =>
            part.Child(TocNamespace, "docPartPr").Child(TocNamespace, "name").Attribute(TocNamespace, "val");

        private void PreservePlaceholderText(string value) {
            // Word's glossary keeps the preference when the field result is replaced.
            const int W = TocNamespace;
            OfficeXmlNode part = GetPlaceholderPart();
            if (PlaceholderName(part)?.StartsWith(PlaceholderPrefix, StringComparison.Ordinal) != true) {
                part = AddPlaceholderPart(GetGlossaryRoot(create: true), out string name);
                OfficeXmlNode sdt = SdtNode.GetOrPrependChild(W, "sdtPr");
                sdt.RemoveChildren(W, "placeholder");
                AppendTocChild(AppendTocChild(sdt, "placeholder"), "docPart").SetAttribute(W, "val", name);
            }
            WritePlaceholderText(part, value);
            RetainPlaceholderPart(part);
            RecordOwnedTocEdit();
        }

        /// <summary>Gives a glossary its own copy of another document's placeholder and returns the name it has there.</summary>
        internal static string ImportPlaceholder(OfficeXmlNode source, OfficeXmlNode glossary) {
            WritePlaceholderText(AddPlaceholderPart(glossary, out string name), ReadPlaceholderText(source));
            return name;
        }

        private static OfficeXmlNode AddPlaceholderPart(OfficeXmlNode glossary, out string name) {
            const int W = TocNamespace;
            OfficeXmlNode parts = glossary.Child(W, "docParts");
            if (parts.IsNone) parts = AppendTocChild(glossary, "docParts");
            name = GetFreePlaceholderName(parts);
            OfficeXmlNode part = AppendTocChild(parts, "docPart");
            OfficeXmlNode properties = AppendTocChild(part, "docPartPr");
            AppendTocChild(properties, "name").SetAttribute(W, "val", name);
            OfficeXmlNode types = AppendTocChild(properties, "types");
            AppendTocChild(types, "type").SetAttribute(W, "val", "bbPlcHdr");
            return part;
        }

        private static void WritePlaceholderText(OfficeXmlNode part, string? value) {
            const int W = TocNamespace;
            OfficeXmlNode oldBody = part.Child(W, "docPartBody");
            OfficeXmlNode newBody = part.InsertBefore(part.CreateElement(W, "docPartBody"), oldBody);
            if (oldBody.Exists) oldBody.Remove();
            OfficeXmlNode paragraph = AppendTocChild(newBody, "p");
            paragraph.Append(CreateTocTextRun(paragraph, "t", value ?? string.Empty, preserveSpace: true));
        }

        /// <summary>
        /// Gets the first <c>OfficeIMO_TocPlaceholder_n</c> name no glossary part has, so refreshing the same document
        /// always writes the same name.
        /// </summary>
        private static string GetFreePlaceholderName(OfficeXmlNode parts) {
            var used = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode part in parts.Children(TocNamespace, "docPart")) {
                string? name = PlaceholderName(part);
                if (name != null) used.Add(name);
            }

            for (int index = 1; ; index++) {
                string name = PlaceholderPrefix + index.ToString(CultureInfo.InvariantCulture);
                if (!used.Contains(name)) return name;
            }
        }

        internal void CopyGeneratedRefreshStateTo(WordTableOfContents clone) {
            clone._entriesWrittenOnSave = _entriesWrittenOnSave;
        }
    }
}
