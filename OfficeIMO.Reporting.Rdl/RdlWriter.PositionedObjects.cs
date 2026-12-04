using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private readonly Dictionary<byte[], XElement> _positionedImages = new();
    private long _positionedImageCharacters;
    private bool _positionedFormatsNumbers;
    private bool _positionedCalculatesNumbers;

    private IReadOnlyList<XElement> WriteBandItems(ReportPositionedBandItem band, double top, double width,
        PositionedBinding binding, PositionedScope scope, int firstZIndex = 0) {
        var items = new List<XElement>(band.Items.Count);
        foreach (var item in band.Items) {
            _token.ThrowIfCancellationRequested();
            var rectangle = item.Rectangle;
            if (rectangle.Left < 0 || rectangle.Top < 0 || rectangle.Left + rectangle.Width > width + 0.001 ||
                rectangle.Top + rectangle.Height > band.Rectangle.Height + 0.001) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", "Crystal band", "A positioned object lies outside the Crystal band.");
            }
            rectangle = rectangle with { Top = rectangle.Top + top };
            var positioned = item switch {
                ReportTextItem text => WritePositionedText(text, rectangle, binding, scope),
                ReportHorizontalRule rule => WritePositionedRule(rule, rectangle),
                ReportImageItem picture => WritePositionedImage(picture, rectangle),
                _ => throw new ReportException("RDL_EXPORT_CRYSTAL_ITEM", "Crystal band", "The positioned object has no qualified RDL translation.")
            };
            positioned.Add(new XElement(_ns + "ZIndex", firstZIndex + items.Count));
            items.Add(positioned);
        }
        return items;
    }

    private XElement WritePositionedText(ReportTextItem text, ReportRectangle rectangle, PositionedBinding binding, PositionedScope scope) {
        string name = AnonymousName("Textbox");
        if (!(text.FontSize >= 1 && text.FontSize <= 200) || text.Runs.Count == 0) {
            throw new ReportException("RDL_EXPORT_TEXTBOX", name, "The Crystal textbox size or content is outside the RDL range.");
        }
        if (text.HasConditionalAppearance) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_APPEARANCE", name, "The Crystal conditional text appearance has no qualified RDL translation.");
        }
        if (text.Appearance.Shadow) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SHADOW", OfficeDiagnosticSeverity.Warning,
                "The Crystal textbox shadow is omitted.", name, lossKind: OfficeConversionLossKind.Omission));
        }
        _positionedFormatsNumbers |= text.NumberFormat is { Length: > 0 } format && format[0] is 'C' or 'F' or 'N' or '0' or '$';
        var runs = text.Runs.Select(run => new XElement(_ns + "TextRun", WritePositionedValue(run, binding, scope, name),
            WritePositionedFont(text, name)));
        var alignment = text.Alignment switch {
            ReportTextAlignment.Left => "Left",
            ReportTextAlignment.Center => "Center",
            _ => "Right"
        };
        var paragraph = new XElement(_ns + "Paragraph", new XElement(_ns + "TextRuns", runs),
            new XElement(_ns + "Style", new XElement(_ns + "TextAlign", alignment)));
        return new XElement(_ns + "Textbox", new XAttribute("Name", name),
            new XElement(_ns + "Paragraphs", paragraph), new XElement(_ns + "CanGrow", false),
            WritePositionedTextBoxStyle(text), WriteRectangle(rectangle, name));
    }

    private XElement WritePositionedFont(ReportTextItem text, string name) =>
        new(_ns + "Style", Size("FontSize", text.FontSize, name, positive: true),
            text.Appearance.FontFamily is { } family ? new XElement(_ns + "FontFamily", family) : null,
            text.Bold ? new XElement(_ns + "FontWeight", "Bold") : null,
            text.Appearance.Italic ? new XElement(_ns + "FontStyle", "Italic") : null,
            text.Decoration.Underline ? new XElement(_ns + "TextDecoration", "Underline") : null,
            text.Appearance.TextRgb is int rgb ? new XElement(_ns + "Color", Color(rgb)) : null,
            text.NumberFormat is { } format ? new XElement(_ns + "Format", format) : null);

    private XElement? WritePositionedTextBoxStyle(ReportTextItem text) {
        var style = new XElement(_ns + "Style");
        if (text.Appearance.BackgroundRgb is int background) style.Add(new XElement(_ns + "BackgroundColor", Color(background)));
        if (text.Appearance.Frame) style.Add(Border("Border", ReportLineStyle.Single, 1));
        else {
            if (text.Decoration.Top != ReportLineStyle.None) style.Add(Border("TopBorder", text.Decoration.Top, 1));
            if (text.Decoration.Bottom != ReportLineStyle.None) style.Add(Border("BottomBorder", text.Decoration.Bottom, 1));
        }
        return style.HasElements ? style : null;
    }

    private XElement WritePositionedRule(ReportHorizontalRule rule, ReportRectangle rectangle) {
        string name = AnonymousName("Line");
        if (!(rule.Thickness >= 0.25 && rule.Thickness <= 20)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LINE", name, "The Crystal stroke width is outside the RDL border range.");
        }
        return new XElement(_ns + "Line", new XAttribute("Name", name), WriteRectangle(rectangle, name),
            new XElement(_ns + "Style", Border("Border", ReportLineStyle.Single, rule.Thickness)));
    }

    private XElement Border(string element, ReportLineStyle style, double width) =>
        new(_ns + element, new XElement(_ns + "Style", style == ReportLineStyle.Double ? "Double" : "Solid"),
            new XElement(_ns + "Color", "Black"), Size("Width", width, element, positive: true));

    private XElement WritePositionedImage(ReportImageItem picture, ReportRectangle rectangle) {
        string name = AnonymousName("Image");
        if (!_positionedImages.TryGetValue(picture.Bytes, out XElement? asset)) {
            byte[] data = picture.Bytes;
            if (data.Length > RdlReport.MaxXmlCharacters * 3 / 4) {
                throw new ReportException("RDL_EXPORT_LIMIT", name, "The Crystal picture exceeds the RDL embedded resource limit.");
            }
            if (!OfficeImageReader.TryValidateContent(data, null, _token, out var info)) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_IMAGE", name, "The Crystal picture is malformed.");
            }
            string mime;
            if (info.Format == OfficeImageFormat.Bmp && OfficeImagePngConverter.TryConvertToPng(data, _token, out byte[] png)) {
                data = png;
                mime = "image/png";
            } else if (info.Format is OfficeImageFormat.Png or OfficeImageFormat.Jpeg) {
                mime = info.MimeType;
            } else {
                throw new ReportException("RDL_EXPORT_CRYSTAL_IMAGE", name, "The Crystal picture has no qualified RDL image encoding.");
            }
            _positionedImageCharacters += 4 * ((data.LongLength + 2) / 3);
            if (_positionedImageCharacters > RdlReport.MaxXmlCharacters) {
                throw new ReportException("RDL_EXPORT_LIMIT", name, "The Crystal pictures exceed the RDL embedded resource limit.");
            }
            asset = new XElement(_ns + "EmbeddedImage", new XAttribute("Name", AnonymousName("Picture")),
                new XElement(_ns + "MIMEType", mime), new XElement(_ns + "ImageData", Convert.ToBase64String(data)));
            _positionedImages.Add(picture.Bytes, asset);
        }
        return new XElement(_ns + "Image", new XAttribute("Name", name), new XElement(_ns + "Source", "Embedded"),
            new XElement(_ns + "Value", asset.Attribute("Name")!.Value), new XElement(_ns + "Sizing", "Fit"),
            WriteRectangle(rectangle, name));
    }

    private XElement WritePositionedValue(ReportExpression expression, PositionedBinding binding, PositionedScope scope, string location) {
        _token.ThrowIfCancellationRequested();
        if (expression.Definition is ReportExpressionDefinition.Literal literal) {
            return new XElement(_ns + "Value", new XAttribute("EvaluationMode", "Constant"), literal.Text);
        }
        string formula = expression.Definition switch {
            ReportExpressionDefinition.Field field when scope == PositionedScope.Detail => FieldValue(binding, field.Name),
            ReportExpressionDefinition.NonNegativeIntegerField field when scope == PositionedScope.Detail =>
                WriteNonNegativeIntegerField(field, binding, location),
            ReportExpressionDefinition.Sum sum when scope != PositionedScope.Page => PositionedSum(sum, binding, scope),
            ReportExpressionDefinition.ScaledNumber scaled when scope == PositionedScope.Detail => PositionedScale(scaled, binding),
            ReportExpressionDefinition.GroupKey when scope == PositionedScope.Group && binding.Dataset.Execution?.Group is { } group =>
                $"First({FieldValue(binding, group.Field)}, {VbString(binding.GroupName!)})",
            ReportExpressionDefinition.PageNumber page when scope == PositionedScope.Page => page.IncludeTotal
                ? "\"Page \" & Globals!PageNumber & \" of \" & Globals!TotalPages" : "Globals!PageNumber",
            ReportExpressionDefinition.PrintDate date when binding.PrintDateName is { } parameter => date.AsText
                ? $"Format(Parameters!{parameter}.Value, \"d\")" : $"Parameters!{parameter}.Value",
            _ => throw new ReportException("RDL_EXPORT_CRYSTAL_EXPRESSION", location,
                $"The Crystal expression '{expression.Source}' has no qualified RDL translation in this band.")
        };
        return new XElement(_ns + "Value", "=" + formula);
    }

    private string WriteNonNegativeIntegerField(ReportExpressionDefinition.NonNegativeIntegerField field,
        PositionedBinding binding, string location) {
        if (binding.Dataset.FieldTypes?.TryGetValue(field.Name, out Type? type) != true || type != typeof(int)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_EXPRESSION", location,
                "The Crystal nonnegative integer style requires a typed Int32 RDL field.");
        }
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_INTEGER_DOMAIN", OfficeDiagnosticSeverity.Warning,
            $"Crystal's qualified display profile for '{field.Name}' rejects negative values. Supply nonnegative integers to preserve that profile in RDL.",
            location, lossKind: OfficeConversionLossKind.Omission));
        return FieldValue(binding, field.Name);
    }

    private string PositionedSum(ReportExpressionDefinition.Sum operation, PositionedBinding binding, PositionedScope scope) {
        string scopeName = operation.InGroup
            ? scope is PositionedScope.Group or PositionedScope.Detail && binding.GroupName is { } name ? name
                : throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", operation.FieldName, "The Crystal group summary is outside its RDL group scope.")
            : binding.Dataset.Name;
        if (binding.Dataset.FieldTypes?.TryGetValue(operation.FieldName, out Type? type) != true ||
            (type != typeof(double) && type != typeof(decimal) && type != typeof(int))) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", operation.FieldName, "The Crystal summary requires a typed numeric RDL field.");
        }
        string field = FieldValue(binding, operation.FieldName);
        string coerce = type == typeof(double) ? "CDbl" : "CDec";
        string aggregate = $"Sum({coerce}({field}), {VbString(scopeName)})";
        _positionedCalculatesNumbers = true;
        return $"If(IsNothing({aggregate}), {coerce}(0), {aggregate})";
    }

    private string PositionedScale(ReportExpressionDefinition.ScaledNumber operation, PositionedBinding binding) {
        string field = FieldValue(binding, operation.FieldName);
        _positionedCalculatesNumbers = true;
        return $"If(IsNothing({field}), Nothing, CObj(CDbl({field}) * {RdlNumber(operation.Multiplier)} / {RdlNumber(operation.Divisor)}))";
    }

    private static string Color(int rgb) => "#" + (rgb & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);
}
