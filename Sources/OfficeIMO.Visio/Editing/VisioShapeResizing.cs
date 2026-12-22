using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OfficeIMO.Visio;

/// <summary>Prepares detached resize frames and geometry before applying them to the existing object graph.</summary>
internal static partial class VisioShapeResizing {
    private sealed class Node {
        internal VisioShape Source = null!;
        internal VisioShape Candidate = null!;
        internal double X, Y;
    }

    internal static void Resize(VisioPage page, VisioShape shape, double width, double height) {
        if (!Finite(width) || width <= 0) throw new ArgumentOutOfRangeException(nameof(width), "Width must be finite and positive.");
        if (!Finite(height) || height <= 0) throw new ArgumentOutOfRangeException(nameof(height), "Height must be finite and positive.");
        if (!Finite(shape.WidthInches) || !Finite(shape.HeightInches) || shape.WidthInches <= 0 || shape.HeightInches <= 0)
            throw new NotSupportedException("Resizing requires finite positive original shape dimensions.");
        if (width == shape.WidthInches && height == shape.HeightInches) return;
        var nodes = new Dictionary<VisioShape, Node>();
        VisioShape candidate = Prepare(shape, width / shape.WidthInches, height / shape.HeightInches, shape.PinXInches, shape.PinYInches, nodes);
        candidate.Parent = shape.Parent;
        ValidateConnectors(page, nodes);
        foreach (Node node in nodes.Values) Apply(node);
    }

    private static VisioShape Prepare(VisioShape source, double x, double y, double pinX, double pinY,
        IDictionary<VisioShape, Node> nodes, IReadOnlyDictionary<VisioShape, VisioShape>? artwork = null,
        IReadOnlyDictionary<string, string>? geometryReferences = null) {
        var target = new VisioShape(source.Id) {
            WidthInches = source.WidthInches * x, HeightInches = source.HeightInches * y,
            PinXInches = pinX, PinYInches = pinY, LocPinXInches = source.LocPinXInches * x, LocPinYInches = source.LocPinYInches * y,
            Angle = source.Angle, Master = source.Master, MasterShape = source.MasterShape,
            TextStyle = source.TextStyle?.Clone(), NativeCellMetadata = source.NativeCellMetadata?.Clone()
        };
        foreach (double value in new[] { x, y, target.WidthInches, target.HeightInches, pinX, pinY, target.LocPinXInches, target.LocPinYInches, target.Angle })
            if (!Finite(value)) throw new NotSupportedException("Resizing requires finite shape frames and scale factors.");
        if (x <= 0 || y <= 0 || target.WidthInches < 0 || target.HeightInches < 0)
            throw new NotSupportedException("Resizing does not support negative shape dimensions.");
        nodes.Add(source, new Node { Source = source, Candidate = target, X = x, Y = y });
        foreach (XElement cell in source.PreservedCellElements) target.PreservedCellElements.Add(new XElement(cell));
        foreach (var point in source.ConnectionPoints) {
            if (!Finite(point.XInches * x) || !Finite(point.YInches * y)) throw new NotSupportedException("Resizing requires finite connection points.");
            target.ConnectionPointList.Add(new VisioConnectionPoint(point.XInches * x, point.YInches * y, point.DirX, point.DirY));
        }
        ScaleTextFrame(source, target, x, y);
        VisioShape geometrySource = source;
        double geometryX = x, geometryY = y;
        if (artwork != null) {
            geometrySource = artwork[source];
            if (geometrySource.PreservedGeometrySections.Count > 0 || VisioForeignImage.IsForeign(geometrySource)) {
                if (!Finite(geometrySource.WidthInches) || !Finite(geometrySource.HeightInches) || geometrySource.WidthInches <= 0 || geometrySource.HeightInches <= 0)
                    throw new NotSupportedException("Replacement artwork requires finite positive master dimensions.");
                geometryX = target.WidthInches / geometrySource.WidthInches; geometryY = target.HeightInches / geometrySource.HeightInches;
            }
            target.NativeCellMetadata ??= VisioNativeCellMetadata.Empty();
            target.NativeCellMetadata.ReplaceArtworkState(geometrySource.NativeCellMetadata, geometryReferences);
        } else if (source.PreservedGeometrySections.Count == 0 && (source.MasterShape ?? source.Master?.Shape) is VisioShape master && master.PreservedGeometrySections.Count > 0) {
            if (master.WidthInches <= 0 || master.HeightInches <= 0) throw new NotSupportedException("Inherited geometry requires positive master dimensions.");
            geometrySource = master; geometryX = target.WidthInches / master.WidthInches; geometryY = target.HeightInches / master.HeightInches;
        }
        foreach (XElement section in geometrySource.PreservedGeometrySections) target.PreservedGeometrySections.Add(new XElement(section));
        VisioGeometryScaling.Scale(target, geometryX, geometryY, geometrySource);
        if (artwork != null) {
            foreach (XElement cell in target.PreservedCellElements.Where(IsImagePlacementCell).ToArray()) target.PreservedCellElements.Remove(cell);
            VisioForeignImage.ScalePlacement(geometrySource, target, geometryX, geometryY);
            if (geometryReferences != null) {
                // Only new artwork uses the replacement master's Sheet IDs. Existing
                // instance data, text and formulas already refer to the page graph.
                foreach (XAttribute formula in target.PreservedGeometrySections.SelectMany(section => section.DescendantsAndSelf()).Attributes("F")
                    .Concat(target.PreservedCellElements.Where(IsImagePlacementCell).Attributes("F")))
                    formula.Value = VisioShapeFormulaReferences.Rewrite(formula.Value, geometryReferences)!;
            }
        } else VisioForeignImage.ScalePlacement(source, target, x, y);
        foreach (VisioShape child in source.Children) {
            (double childX, double childY) = FrameScale(child.Angle, x, y);
            target.ChildList.Add(Prepare(child, childX, childY, child.PinXInches * x, child.PinYInches * y, nodes, artwork, geometryReferences));
        }
        return target;
    }

    private static void Apply(Node node) {
        VisioShape shape = node.Source, target = node.Candidate;
        DropFormulasOfResizedCells(shape, target);
        shape.PinXInches = target.PinXInches; shape.PinYInches = target.PinYInches;
        shape.WidthInches = target.WidthInches; shape.HeightInches = target.HeightInches;
        shape.LocPinXInches = target.LocPinXInches; shape.LocPinYInches = target.LocPinYInches;
        shape.HasExplicitWidth = true; shape.HasExplicitHeight = true;
        for (int i = 0; i < shape.ConnectionPoints.Count; i++) {
            shape.ConnectionPoints[i].XInches = target.ConnectionPoints[i].XInches;
            shape.ConnectionPoints[i].YInches = target.ConnectionPoints[i].YInches;
        }
        if (shape.TextStyle is VisioTextStyle style && target.TextStyle is VisioTextStyle resized) {
            style.TextPinXInches = resized.TextPinXInches; style.TextPinYInches = resized.TextPinYInches;
            style.TextWidthInches = resized.TextWidthInches; style.TextHeightInches = resized.TextHeightInches;
            style.TextLocPinXInches = resized.TextLocPinXInches; style.TextLocPinYInches = resized.TextLocPinYInches;
        }
        shape.PreservedGeometrySections.Clear();
        foreach (XElement section in target.PreservedGeometrySections) shape.PreservedGeometrySections.Add(section);
        shape.PreservedCellElements.Clear();
        foreach (XElement cell in target.PreservedCellElements) shape.PreservedCellElements.Add(cell);
        // Loaded shapes retain a separate ordered XML view of unmodeled cells.
        // Keep those entries on the same resized values as the primary collection.
        for (int i = 0; i < shape.PreservedShapeChildren.Count; i++) {
            XElement? original = shape.PreservedShapeChildren[i].RawElement;
            if (original?.Name.LocalName != "Cell") continue;
            XElement? resizedCell = target.PreservedCellElements.FirstOrDefault(c => (string?)c.Attribute("N") == (string?)original.Attribute("N"));
            if (resizedCell != null) shape.PreservedShapeChildren[i] = new VisioShape.PreservedShapeChildEntry(new XElement(resizedCell));
            else if (IsImagePlacementCell(original)) { shape.PreservedShapeChildren.RemoveAt(i); i--; }
        }
        shape.NativeCellMetadata = target.NativeCellMetadata;
    }

    // A cell can keep its value while its formula uses a cell that changed, such as a pin at Width*2, a height at
    // Width*0.5 or a pin at LocPinX*2. Visio would recalculate that formula and undo the frame set here.
    private static void DropFormulasOfResizedCells(VisioShape shape, VisioShape target) {
        if (shape.NativeFrameCells is not { } cells) return;
        string[] changed = FrameCells(shape).Zip(FrameCells(target), (before, after) => (before.Name, Changed: before.Value != after.Value))
            .Where(cell => cell.Changed).Select(cell => cell.Name).ToArray();
        if (changed.Length == 0) return;
        // Sheet.5!Width belongs to another shape and TxtWidth is another cell.
        var usesChanged = new Regex(@"(?<![\w!.])(?:" + string.Join("|", changed) + @")(?![\w.])", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        shape.NativeFrameCells = cells.Where(pair => (string?)pair.Value.Attribute("F") is not { } formula || !usesChanged.IsMatch(formula))
            .ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
    }

    private static (string Name, double? Value)[] FrameCells(VisioShape shape) => new (string, double?)[] {
        ("PinX", shape.PinXInches), ("PinY", shape.PinYInches), ("Width", shape.WidthInches), ("Height", shape.HeightInches),
        ("LocPinX", shape.LocPinXInches), ("LocPinY", shape.LocPinYInches),
        ("TxtPinX", shape.TextStyle?.TextPinXInches), ("TxtPinY", shape.TextStyle?.TextPinYInches),
        ("TxtWidth", shape.TextStyle?.TextWidthInches), ("TxtHeight", shape.TextStyle?.TextHeightInches),
        ("TxtLocPinX", shape.TextStyle?.TextLocPinXInches), ("TxtLocPinY", shape.TextStyle?.TextLocPinYInches)
    };

    private static bool Finite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static bool IsImagePlacementCell(XElement cell) => (string?)cell.Attribute("N") is "ImgOffsetX" or "ImgOffsetY" or "ImgWidth" or "ImgHeight";
}
