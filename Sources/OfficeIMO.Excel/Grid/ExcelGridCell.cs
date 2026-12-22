using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>The owned worksheet node for a cell that needs mutable markup or carries more than a plain value.</summary>
    internal sealed class ExcelGridCell {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        internal ExcelGridCell(OfficeXmlNode markup) => Markup = markup;

        internal ExcelGridCell() {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, "c", 4);
            Markup = new OfficeXmlNode(tree, tree.Root);
        }

        internal OfficeXmlNode Markup { get; set; }

        internal ExcelGridRow? Row { get; set; }

        // A cell without a usable coordinate follows any compact cells that preceded it in the source.
        internal int CompactBefore { get; set; } = -1;

        internal string? Reference {
            get => Markup.Attribute("r");
            set {
                Markup.SetAttribute("r", value);
                // The row searches its cells by column while they stay in column order.
                Row?.MarkupCellsChanged();
            }
        }

        internal uint? StyleIndex {
            get => Markup.UInt32Attribute("s");
            set => Markup.SetUInt32Attribute("s", value);
        }

        internal ExcelCellValueType? ValueType {
            get => ParseValueType(Markup.Attribute("t"));
            set => Markup.SetAttribute("t", value?.ToOpenXmlToken());
        }

        internal static ExcelCellValueType? ParseValueType(string? type) => type switch {
            null or "" => null,
            "b" => ExcelCellValueType.Boolean,
            "n" => ExcelCellValueType.Number,
            "e" => ExcelCellValueType.Error,
            "s" => ExcelCellValueType.SharedString,
            "str" => ExcelCellValueType.String,
            "inlineStr" => ExcelCellValueType.InlineString,
            "d" => ExcelCellValueType.Date,
            _ => throw new FormatException($"Unrecognized worksheet cell type '{type}'.")
        };

        internal string? ValueText {
            get {
                OfficeXmlNode value = Markup.Child(Spreadsheet, "v");
                return value.Exists ? value.InnerText : null;
            }
            set {
                OfficeXmlNode element = Markup.Child(Spreadsheet, "v");
                if (value == null) {
                    if (element.Exists) element.Remove();
                    return;
                }
                if (element.IsNone) element = InsertPayload("v");
                element.SetInnerText(value);
            }
        }

        internal ExcelGridFormula? CellFormula {
            get {
                OfficeXmlNode formula = Markup.Child(Spreadsheet, "f");
                return formula.Exists ? new ExcelGridFormula(formula) { Cell = this } : null;
            }
            set {
                OfficeXmlNode current = Markup.Child(Spreadsheet, "f");
                if (value != null) {
                    if (current == value.Markup) return;
                    OfficeXmlNode following = current.Exists ? current : FindPayloadSuccessor("f");
                    value.Markup = Markup.InsertBefore(value.Markup, following);
                    value.Cell = this;
                }
                if (current.Exists) current.Remove();
            }
        }

        internal OfficeXmlNode InlineString {
            get => Markup.Child(Spreadsheet, "is");
            set {
                OfficeXmlNode current = InlineString;
                if (value == current) return;
                if (value.Exists) Markup.InsertBefore(value, current.Exists ? current : FindPayloadSuccessor("is"));
                if (current.Exists) current.Remove();
            }
        }

        internal uint? ValueMetadataIndex {
            get => ReadIndex("vm");
            set => Markup.SetUInt32Attribute("vm", value);
        }

        internal uint? CellMetadataIndex {
            get => ReadIndex("cm");
            set => Markup.SetUInt32Attribute("cm", value);
        }

        internal OfficeXmlNode GetOrCreateFormula() {
            OfficeXmlNode formula = Markup.Child(Spreadsheet, "f");
            return formula.Exists ? formula : InsertPayload("f");
        }

        internal OfficeXmlNode GetOrCreateInlineString() {
            OfficeXmlNode inlineString = InlineString;
            return inlineString.Exists ? inlineString : InsertPayload("is");
        }

        internal ExcelGridCell Clone() => new ExcelGridCell(Markup.Clone());

        internal void Remove() => Row?.RemoveMarkupCell(this);

        private uint? ReadIndex(string name) =>
            Markup.Attribute(name) is { Length: > 0 } value ? XmlConvert.ToUInt32(value) : null;

        private OfficeXmlNode InsertPayload(string name) =>
            Markup.InsertBefore(Markup.CreateElement(Spreadsheet, name), FindPayloadSuccessor(name));

        private OfficeXmlNode FindPayloadSuccessor(string name) {
            int rank = PayloadRank(name);
            foreach (OfficeXmlNode child in Markup.Children()) {
                if (child.IsExtensionMarkup() || (child.NamespaceId == Spreadsheet && PayloadRank(child.LocalName) > rank)) {
                    return child;
                }
            }
            return default;
        }

        private static int PayloadRank(string name) => name switch {
            "f" => 0,
            "v" => 1,
            "is" => 2,
            _ => -1
        };
    }
}
