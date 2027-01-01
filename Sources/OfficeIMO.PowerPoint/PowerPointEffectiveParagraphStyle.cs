using OfficeIMO.OpenXml.Internal;
using Ns = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Paragraph formatting as a slide shows it: each property comes from the nearest of the paragraph, the shape's list
    /// style, the layout and master placeholders, the master text styles and the presentation defaults.
    /// </summary>
    internal sealed class PowerPointEffectiveParagraphStyle {
        // A single-spaced line advances 1.2 times its font size; a percentage spacing scales that line.
        internal const double SingleLineFactor = 1.2D;

        private readonly OfficeXmlNode _lineSpacing, _spacingBefore, _spacingAfter, _bullet, _bulletFont, _bulletSize, _tabStops;

        internal PowerPointEffectiveParagraphStyle(IReadOnlyList<OfficeXmlNode> sources) {
            Alignment = PowerPointTextValueMaps.ReadAlignment(First(sources, "algn"));
            LeftMarginPoints = Points(sources, "marL");
            FirstLineIndentPoints = Points(sources, "indent");
            RightMarginPoints = Points(sources, "marR");
            DefaultTabPoints = Points(sources, "defTabSz") is > 0D and double tab ? tab : 72D;
            RightToLeft = First(sources, "rtl") is "1" or "true";
            Level = sources.Count == 0 ? 0 : sources[0].Int32Attribute("lvl") ?? 0;
            foreach (OfficeXmlNode source in sources) {
                foreach (OfficeXmlNode child in source.Children()) {
                    if (child.NamespaceId != Ns.DrawingML) continue;
                    switch (child.LocalName) {
                        case "lnSpc": Keep(ref _lineSpacing, child); break;
                        case "spcBef": Keep(ref _spacingBefore, child); break;
                        case "spcAft": Keep(ref _spacingAfter, child); break;
                        case "buNone" or "buChar" or "buAutoNum" or "buBlip": Keep(ref _bullet, child); break;
                        case "tabLst": Keep(ref _tabStops, child); break;
                        case "buFontTx" or "buFont": Keep(ref _bulletFont, child); break;
                        case "buSzTx" or "buSzPct" or "buSzPts": Keep(ref _bulletSize, child); break;
                    }
                }
            }
        }

        internal OfficeAlignment? Alignment { get; }
        internal double LeftMarginPoints { get; }
        internal double FirstLineIndentPoints { get; }
        internal double RightMarginPoints { get; }
        internal int Level { get; }
        internal bool RightToLeft { get; }

        /// <summary>The distance between the stops that follow the last one of <see cref="TabStops"/>.</summary>
        internal double DefaultTabPoints { get; }

        /// <summary>The stops the paragraph sets, in points from the edge of the text.</summary>
        internal IEnumerable<(double Position, string? Alignment)> TabStops {
            get {
                foreach (OfficeXmlNode tab in _tabStops.Children(Ns.DrawingML, "tab"))
                    yield return (OfficeLength.Emus(tab.Int32Attribute("pos") ?? 0).ToPoints(), tab.Attribute("algn"));
            }
        }

        internal double? ExactLineSpacingPoints => _lineSpacing.Child(Ns.DrawingML, "spcPts").Int32Attribute("val") / 100D;

        /// <summary>Line height as a multiple of the font size.</summary>
        internal double LineHeightFactor => SingleLineFactor * (Percent(_lineSpacing.Child(Ns.DrawingML, "spcPct")) ?? 1D);

        /// <summary>Space above, for a font size that is already scaled; <paramref name="mapLength"/> scales a spacing given in points.</summary>
        internal double SpacingBeforePoints(double fontSize, Func<double, double> mapLength) => SpacingPoints(_spacingBefore, fontSize, mapLength);
        /// <summary>Space below, for a font size that is already scaled; <paramref name="mapLength"/> scales a spacing given in points.</summary>
        internal double SpacingAfterPoints(double fontSize, Func<double, double> mapLength) => SpacingPoints(_spacingAfter, fontSize, mapLength);

        /// <summary>Whether any source chooses a marker, also when the choice is to show none.</summary>
        internal bool StatesBullet => _bullet.Exists;
        internal bool IsPictureBullet => _bullet.Is(Ns.DrawingML, "buBlip");
        /// <summary>The picture of a picture bullet, in the part that chose it.</summary>
        internal OfficeXmlNode PictureBullet => IsPictureBullet ? _bullet.Child(Ns.DrawingML, "blip") : default;
        internal string? BulletCharacter => _bullet.Is(Ns.DrawingML, "buChar") ? _bullet.Attribute("char") : null;
        internal bool IsNumbered => _bullet.Is(Ns.DrawingML, "buAutoNum");
        internal int? NumberingStartAt => IsNumbered ? _bullet.Int32Attribute("startAt") : null;
        internal PowerPointNumberingScheme? NumberingScheme => IsNumbered && _bullet.Attribute("type") is { } token
            && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out PowerPointNumberingScheme scheme) ? scheme : null;

        internal string? BulletFontFamily => _bulletFont.Is(Ns.DrawingML, "buFont") ? _bulletFont.Attribute("typeface") : null;

        /// <summary>The marker's font size for text of the given size, before any slide scaling.</summary>
        internal double BulletFontSize(double textSize) =>
            _bulletSize.Is(Ns.DrawingML, "buSzPts") && _bulletSize.Int32Attribute("val") is int points ? points / 100D
            : _bulletSize.Is(Ns.DrawingML, "buSzPct") && Percent(_bulletSize) is double share ? textSize * share
            : textSize;

        private static void Keep(ref OfficeXmlNode selected, OfficeXmlNode candidate) {
            if (selected.IsNone) selected = candidate;
        }

        private static string? First(IReadOnlyList<OfficeXmlNode> sources, string attribute) {
            foreach (OfficeXmlNode source in sources) {
                if (source.Attribute(attribute) is { } value) return value;
            }
            return null;
        }

        private static double Points(IReadOnlyList<OfficeXmlNode> sources, string attribute) {
            foreach (OfficeXmlNode source in sources) {
                if (source.Int32Attribute(attribute) is int value) return OfficeLength.Emus(value).ToPoints();
            }
            return 0D;
        }

        private static double SpacingPoints(OfficeXmlNode spacing, double fontSize, Func<double, double> mapLength) => Math.Max(0D,
            spacing.Child(Ns.DrawingML, "spcPts").Int32Attribute("val") is int points ? mapLength(points / 100D)
            : Percent(spacing.Child(Ns.DrawingML, "spcPct")) * SingleLineFactor * fontSize ?? 0D);

        // Percentages are thousandths of a percent, or a literal such as 90% in strict files.
        private static double? Percent(OfficeXmlNode node) {
            string? value = node.Attribute("val");
            if (value == null) return null;
            bool literal = value.EndsWith("%", StringComparison.Ordinal);
            return double.TryParse(literal ? value.Substring(0, value.Length - 1) : value, System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture, out double number) && !double.IsInfinity(number) ? number / (literal ? 100D : 100000D) : null;
        }
    }
}
