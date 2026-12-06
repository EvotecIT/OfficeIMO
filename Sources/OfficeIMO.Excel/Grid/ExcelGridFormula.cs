using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Formula text and attributes carried by a cell's owned markup.</summary>
    internal sealed class ExcelGridFormula {
        internal ExcelGridFormula(OfficeXmlNode markup) => Markup = markup;

        internal ExcelGridFormula() {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), OfficeXmlNamespaces.SpreadsheetML, "f", 4);
            Markup = new OfficeXmlNode(tree, tree.Root);
        }

        internal ExcelGridFormula(string text) : this() => Text = text;

        internal OfficeXmlNode Markup { get; set; }

        internal ExcelGridCell? Cell { get; set; }

        internal void Remove() {
            if (Markup.Parent.Exists) Markup.Remove();
            Cell = null;
        }

        internal string Text {
            get => Markup.InnerText;
            set => Markup.SetInnerText(value);
        }

        internal ExcelFormulaKind? FormulaType {
            get => ReadFormulaType(Markup);
            set => Markup.SetAttribute("t", value switch {
                ExcelFormulaKind.Normal => "normal",
                ExcelFormulaKind.Array => "array",
                ExcelFormulaKind.Shared => "shared",
                ExcelFormulaKind.DataTable => "dataTable",
                _ => null
            });
        }

        internal string? Reference {
            get => Markup.Attribute("ref");
            set => Markup.SetAttribute("ref", value);
        }

        internal uint? SharedIndex {
            get => ReadSharedIndex(Markup);
            set => Markup.SetUInt32Attribute("si", value);
        }

        internal bool? CalculateCell {
            get => ReadBoolean(Markup, "ca");
            set => Markup.SetBooleanAttribute("ca", value);
        }

        internal bool? AlwaysCalculateArray {
            get => ReadBoolean(Markup, "aca");
            set => Markup.SetBooleanAttribute("aca", value);
        }

        internal bool? DataTable2D {
            get => ReadBoolean(Markup, "dt2D");
            set => Markup.SetBooleanAttribute("dt2D", value);
        }

        internal bool? DataTableRow {
            get => ReadBoolean(Markup, "dtr");
            set => Markup.SetBooleanAttribute("dtr", value);
        }

        internal bool? Input1Deleted {
            get => ReadBoolean(Markup, "del1");
            set => Markup.SetBooleanAttribute("del1", value);
        }

        internal bool? Input2Deleted {
            get => ReadBoolean(Markup, "del2");
            set => Markup.SetBooleanAttribute("del2", value);
        }

        internal string? R1 {
            get => Markup.Attribute("r1");
            set => Markup.SetAttribute("r1", value);
        }

        internal string? R2 {
            get => Markup.Attribute("r2");
            set => Markup.SetAttribute("r2", value);
        }

        internal ExcelGridFormula Clone() => new ExcelGridFormula(Markup.Clone());

        // The readers below take the f node itself, so callers that only read need no wrapper.
        internal static ExcelFormulaKind? ReadFormulaType(OfficeXmlNode markup) => markup.Attribute("t") switch {
            null or "" => null,
            "normal" => ExcelFormulaKind.Normal,
            "array" => ExcelFormulaKind.Array,
            "shared" => ExcelFormulaKind.Shared,
            "dataTable" => ExcelFormulaKind.DataTable,
            string invalid => throw new FormatException($"Unrecognized worksheet formula type '{invalid}'.")
        };

        internal static uint? ReadSharedIndex(OfficeXmlNode markup) =>
            uint.TryParse(markup.Attribute("si"), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out uint index) ? index : null;

        internal static bool? ReadBoolean(OfficeXmlNode markup, string name) => markup.Attribute(name) switch {
            "1" or "true" => true,
            "0" or "false" => false,
            _ => null
        };
    }
}
