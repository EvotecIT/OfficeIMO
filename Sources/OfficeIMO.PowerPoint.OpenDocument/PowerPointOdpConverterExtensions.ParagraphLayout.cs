using System.Xml.Linq;
using System.Globalization;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private static int ApplyOdpParagraphLayout(
        OdpParagraph source,
        PowerPointParagraph target,
        ref int unsupportedWritingModes,
        ref int approximatedParagraphAlignments) {
        int unsupportedMeasurements = 0;
        string? writingMode = source.WritingMode;
        if (string.Equals(writingMode, "rl", StringComparison.OrdinalIgnoreCase)
            || string.Equals(writingMode, "rl-tb", StringComparison.OrdinalIgnoreCase)) {
            target.RightToLeft = true;
        } else if (string.Equals(writingMode, "lr", StringComparison.OrdinalIgnoreCase)
            || string.Equals(writingMode, "lr-tb", StringComparison.OrdinalIgnoreCase)) {
            target.RightToLeft = false;
        } else if (!string.IsNullOrWhiteSpace(writingMode)) {
            unsupportedWritingModes++;
        }

        switch (source.Alignment) {
            case OfficeAlignment.Start:
                approximatedParagraphAlignments++;
                target.Alignment = source.RightToLeft
                    ? OfficeAlignment.Right
                    : OfficeAlignment.Left;
                break;
            case OfficeAlignment.End:
                approximatedParagraphAlignments++;
                target.Alignment = source.RightToLeft
                    ? OfficeAlignment.Left
                    : OfficeAlignment.Right;
                break;
            case OfficeAlignment.Left:
                target.Alignment = OfficeAlignment.Left;
                break;
            case OfficeAlignment.Center:
                target.Alignment = OfficeAlignment.Center;
                break;
            case OfficeAlignment.Right:
                target.Alignment = OfficeAlignment.Right;
                break;
            case OfficeAlignment.Justify:
                target.Alignment = OfficeAlignment.Justify;
                break;
            case OfficeAlignment.Distribute:
                target.Alignment = OfficeAlignment.Distribute;
                break;
        }

        if (source.LineSpacing is OfficeLineSpacing spacing) {
            if (spacing.Rule == OfficeLineSpacingRule.Multiple && spacing.MultipleValue > 0D) {
                target.LineSpacing = spacing;
            } else if (spacing.Rule == OfficeLineSpacingRule.Exact && spacing.Height is { } height && height.ToPoints() <= int.MaxValue / 100D) {
                target.LineSpacing = spacing;
            } else {
                unsupportedMeasurements++;
            }
        }
        return unsupportedMeasurements;
    }

    private static bool ApplyPowerPointParagraphLayout(PowerPointParagraph source, PowerPointEffectiveParagraphStyle layout, OdpParagraph target, double lineReduction) {
        bool approximatedAlignment = false;
        OdfStyle? style = null;
        if (source.RightToLeft == true) {
            style = target.EnsureStyle();
            style.WritingMode = "rl-tb";
        }
        string? alignment = null;
        switch (layout.Alignment) {
            case OfficeAlignment.Left:
                alignment = "left";
                break;
            case OfficeAlignment.Center:
                alignment = "center";
                break;
            case OfficeAlignment.Right:
                alignment = "right";
                break;
            case OfficeAlignment.Justify:
                alignment = "justify";
                break;
            case OfficeAlignment.Distribute:
                alignment = "justify";
                approximatedAlignment = true;
                break;
        }
        if (alignment != null) {
            style ??= target.EnsureStyle();
            style.TextAlign = alignment;
        }
        double multiple = Math.Round(Math.Max(0.01D, layout.LineHeightFactor / PowerPointEffectiveParagraphStyle.SingleLineFactor - lineReduction), 5);
        if (layout.ExactLineSpacingPoints is { } exact) {
            style ??= target.EnsureStyle();
            style.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(exact));
        } else if (multiple != 1D || source.LineSpacingMultiple != null) {
            style ??= target.EnsureStyle();
            style.LineSpacing = OfficeLineSpacing.Multiple(multiple);
        }
        return approximatedAlignment;
    }

    private static readonly XName OdpParagraphProperties = OdfNamespaces.Style + "paragraph-properties";

    /// <summary>
    /// Writes the tab stops of a paragraph. PowerPoint measures them from the edge of the text and ODP from the margin of the
    /// paragraph, where no stop can come before the margin. Returns whether all of them are kept.
    /// </summary>
    private static bool ApplyPowerPointTabStops(PowerPointEffectiveParagraphStyle source, OdpParagraph target, OdpDocument document) {
        bool usesTabs = target.Text.IndexOf('\t') >= 0, complete = true;
        var stops = new List<OdfTabStop>();
        var positions = new HashSet<double>();
        foreach ((double position, string? alignment) in source.TabStops.OrderBy(static stop => stop.Position)) {
            double relative = Math.Round(position - source.LeftMarginPoints, 4);
            if (relative < 0D) {
                if (usesTabs && position > source.LeftMarginPoints + source.FirstLineIndentPoints) complete = false;
            } else if (positions.Add(relative)) {
                stops.Add(new OdfTabStop(OfficeLength.Points(relative), alignment switch { "ctr" => "center", "r" => "right", "dec" => "char", _ => "left" },
                    alignment == "dec" ? "." : null));
            }
        }
        if (stops.Count > 0) {
            var container = new XElement(OdfNamespaces.Style + "tab-stops", stops.Select(static stop => stop.ToElement()));
            target.EnsureStyle().GetProperties(OdpParagraphProperties).Add(container);
        }
        if (usesTabs) {
            string distance = OdfLength.From(OfficeLength.Points(source.DefaultTabPoints)).ToString()!;
            target.EnsureStyle().SetProperty(OdpParagraphProperties, OdfNamespaces.Style + "tab-stop-distance", distance);
            // The standard only has this distance for the whole document.
            OdfStyle defaults = document.Styles.GetOrCreateDefault(OdfStyleFamily.Paragraph);
            string? standard = (string?)defaults.Element.Element(OdpParagraphProperties)?.Attribute(OdfNamespaces.Style + "tab-stop-distance");
            if (standard == null) defaults.SetProperty(OdpParagraphProperties, OdfNamespaces.Style + "tab-stop-distance", distance);
            else if (standard != distance) complete = false;
        }
        return complete;
    }

    /// <summary>Copies the tab stops of a paragraph and returns how many of them PowerPoint cannot hold.</summary>
    private static int ApplyOdpTabStops(OdpParagraph source, double origin, PowerPointParagraph target) {
        const double Farthest = int.MaxValue / 12700D;
        int lost = 0;
        bool distanceFound = source.Text.IndexOf('\t') < 0, stopsFound = false;
        foreach (OdfStyle style in source.Cascade()) {
            XElement? properties = style.Element.Element(OdpParagraphProperties);
            if (!distanceFound && OdfLength.ParseOfficeLength((string?)properties?.Attribute(OdfNamespaces.Style + "tab-stop-distance"))?.ToPoints() is > 0D and double distance) {
                distanceFound = true;
                if (distance >= Farthest) lost++;
                else if (Math.Abs(distance - 72D) > 0.01D) target.SetLayoutAttribute("defTabSz", OfficeLength.Points(distance).ToEmus().ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
            if (!stopsFound && properties?.Element(OdfNamespaces.Style + "tab-stops") is { } container) {
                stopsFound = true;
                var given = ReadOdpTabStops(container).ToList();
                var usable = given.Where(stop => stop.Position + origin is >= 0D and < Farthest).ToList();
                lost += given.Count - usable.Count;
                PowerPointTabStop[] stops = usable.Select(stop => new PowerPointTabStop(OfficeLength.Points(stop.Position + origin), stop.Alignment)).Take(PowerPointParagraph.MaximumTabStops).ToArray();
                if (stops.Length > 0) target.SetTabStops(stops);
            }
            if (distanceFound && stopsFound) break;
        }
        return lost;
    }

    private static IEnumerable<(double Position, OfficeTabAlignment Alignment)> ReadOdpTabStops(XElement container) {
        foreach (XElement stop in container.Elements(OdfNamespaces.Style + "tab-stop")) {
            if (OdfLength.ParseOfficeLength((string?)stop.Attribute(OdfNamespaces.Style + "position")) is not { } position) continue;
            yield return (position.ToPoints(), (string?)stop.Attribute(OdfNamespaces.Style + "type") switch {
                "center" => OfficeTabAlignment.Center, "right" => OfficeTabAlignment.Right, "char" => OfficeTabAlignment.Decimal, _ => OfficeTabAlignment.Left
            });
        }
    }

    /// <summary>Whether PowerPoint has the same tab stops. It has no leaders, aligns only to a decimal point and holds 32 stops.</summary>
    private static bool IsMappedOdpTabStops(XElement container) => container.Elements().Count() <= PowerPointParagraph.MaximumTabStops &&
        container.Elements().All(static stop => stop.Name == OdfNamespaces.Style + "tab-stop" &&
            OdfLength.ParseOfficeLength((string?)stop.Attribute(OdfNamespaces.Style + "position")) != null &&
            ((string?)stop.Attribute(OdfNamespaces.Style + "type") != "char" || (string?)stop.Attribute(OdfNamespaces.Style + "char") is "." or ",") &&
            (string?)stop.Attribute(OdfNamespaces.Style + "leader-style") is null or "none" && string.IsNullOrWhiteSpace((string?)stop.Attribute(OdfNamespaces.Style + "leader-text")));
}
