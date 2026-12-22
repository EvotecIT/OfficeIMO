using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Visio;

public partial class VisioDocument {
    private static readonly HashSet<string> NativeTransformCellNames = new(StringComparer.Ordinal) {
        "PinX", "PinY", "Width", "Height", "LocPinX", "LocPinY", "Angle"
    };

    private static readonly HashSet<string> NativeTextBlockCellNames = new(StringComparer.Ordinal) {
        "TxtPinX", "TxtPinY", "TxtWidth", "TxtHeight", "TxtLocPinX", "TxtLocPinY", "TxtAngle"
    };

    private static readonly string[] ConnectionCellOrder = { "X", "Y", "DirX", "DirY" };

    // The model holds these cells as plain numbers. Keep a loaded cell that carries more than its
    // cached value (a formula such as Width*0.5 or Inh, a unit, an error) so it can be written back.
    private static Dictionary<string, XElement>? CaptureNativeFrameCell(Dictionary<string, XElement>? cells, XElement cell, string? name, bool textBlockOnly = false) {
        if (name == null) {
            return cells;
        }

        bool frameCell = NativeTextBlockCellNames.Contains(name) || (!textBlockOnly && NativeTransformCellNames.Contains(name));
        if (!frameCell || !cell.Attributes().Any(_ => !_.IsNamespaceDeclaration && _.Name != "N" && _.Name != "V")) {
            return cells;
        }

        cells ??= new Dictionary<string, XElement>(StringComparer.Ordinal);
        cells[name] = new XElement(cell);
        return cells;
    }

    // While the model still holds the loaded cached value, write the loaded cell so its formula and
    // unit survive. A changed value replaces the cell, as keeping the old formula would undo the edit.
    private static void WriteFrameCell(XmlWriter writer, string ns, IReadOnlyDictionary<string, XElement>? nativeCells, string name, double value) {
        if (nativeCells != null &&
            nativeCells.TryGetValue(name, out XElement? native) &&
            OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(NormalizeCellLiteral((string?)native.Attribute("V")), NumberStyles.Float, CultureInfo.InvariantCulture, out double cached) &&
            IsSameCellValue(cached, value)) {
            native.WriteTo(writer);
            return;
        }

        WriteCell(writer, ns, name, value);
    }

    // A value that equals the master's is not written, except when the loaded shape had its own formula for it.
    private static void WriteLoadedFrameCell(XmlWriter writer, string ns, IReadOnlyDictionary<string, XElement>? nativeCells, string name, double value) {
        if (nativeCells?.ContainsKey(name) == true) {
            WriteFrameCell(writer, ns, nativeCells, name, value);
        }
    }

    // A value recomputed from an unchanged model, such as a connector's text frame, can differ in the last bits.
    private static bool IsSameCellValue(double loaded, double value) =>
        loaded == value || Math.Abs(loaded - value) <= 1e-10;

    // A loaded row keeps its identity, formulas and the cells the model does not hold (Type, AutoGen,
    // Prompt...). Only a coordinate or direction changed through the model replaces its cell's value.
    private static void WriteLoadedConnectionRow(XmlWriter writer, VisioConnectionPoint point, int index) {
        XElement row = new(point.SourceRow!);
        row.SetAttributeValue("IX", XmlConvert.ToString(index));
        UpdateConnectionCell(row, "X", point.XInches, point.IsCellEdited("X"));
        UpdateConnectionCell(row, "Y", point.YInches, point.IsCellEdited("Y"));
        UpdateConnectionCell(row, "DirX", point.DirX, point.IsCellEdited("DirX"));
        UpdateConnectionCell(row, "DirY", point.DirY, point.IsCellEdited("DirY"));
        row.WriteTo(writer);
    }

    private static void UpdateConnectionCell(XElement row, string name, double value, bool edited) {
        XName cellName = row.Name.Namespace + "Cell";
        XElement? cell = row.Elements(cellName).LastOrDefault(_ => (string?)_.Attribute("N") == name);
        // The loader reads a missing cell as zero. It stays missing, so the master's value applies, unless the caller set it.
        double loaded = cell == null ? 0 : ParseDouble((string?)cell.Attribute("V"));
        if (IsSameCellValue(loaded, value) && !(edited && cell == null)) {
            return;
        }

        if (cell == null) {
            cell = new XElement(cellName, new XAttribute("N", name));
            int order = Array.IndexOf(ConnectionCellOrder, name);
            XElement? previous = row.Elements(cellName).LastOrDefault(_ => {
                int index = Array.IndexOf(ConnectionCellOrder, (string?)_.Attribute("N"));
                return index >= 0 && index < order;
            });
            if (previous != null) {
                previous.AddAfterSelf(cell);
            } else if (row.Element(cellName) is XElement first) {
                first.AddBeforeSelf(cell);
            } else {
                row.Add(cell);
            }
        }

        cell.SetAttributeValue("V", ToVisioString(value));
        cell.SetAttributeValue("F", null);
        cell.SetAttributeValue("E", null);
        cell.SetAttributeValue("Err", null);
    }
}
