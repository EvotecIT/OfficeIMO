using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    public sealed partial class VisioShape {
        /// <summary>Clockwise rotation in degrees. Visio stores the angle counterclockwise in radians; this property converts.</summary>
        public double Rotation {
            get => VisioStroke.ToRotationDegrees(Angle);
            set => Angle = VisioStroke.FromRotationDegrees(value, nameof(Rotation));
        }

        /// <summary>Outline color.</summary>
        public OfficeColor StrokeColor { get => LineColor; set => LineColor = value; }

        /// <summary>Outline width.</summary>
        public OfficeLength StrokeWidth {
            get => OfficeLength.Inches(LineWeight);
            set => LineWeight = VisioStroke.ToWidthInches(value, nameof(StrokeWidth));
        }

        /// <summary>
        /// Outline dash style, or null when the shape has no outline. Visio line patterns without a shared equivalent read as the
        /// nearest style; <see cref="NativeLinePattern"/> keeps the exact native value.
        /// </summary>
        public OfficeStrokeDashStyle? StrokeDashStyle {
            get => VisioStroke.ToDashStyle(LinePattern);
            set => LinePattern = VisioStroke.FromDashStyle(value, LinePattern);
        }

        /// <summary>Native Visio <c>LinePattern</c> value (0 = no line, 1 = solid, 2 to 23 = Visio's dash patterns).</summary>
        [PowerForge.Fluent.NoFluent]
        public int NativeLinePattern {
            get => LinePattern;
            set => LinePattern = VisioStroke.ValidateLinePattern(value, nameof(NativeLinePattern));
        }
    }

    internal static class VisioStroke {
        internal static double ToRotationDegrees(double angleRadians) => angleRadians == 0D ? 0D : -angleRadians * 180D / Math.PI;

        internal static double FromRotationDegrees(double degrees, string parameterName) {
            if (double.IsNaN(degrees) || double.IsInfinity(degrees)) throw new ArgumentOutOfRangeException(parameterName, "Rotation must be finite.");
            return degrees == 0D ? 0D : -degrees * Math.PI / 180D;
        }

        internal static double ToWidthInches(OfficeLength width, string parameterName) {
            double inches = width.ToInches();
            if (double.IsNaN(inches) || double.IsInfinity(inches) || inches < 0D) throw new ArgumentOutOfRangeException(parameterName, "Stroke width must be finite and not negative.");
            return inches;
        }

        internal static OfficeStrokeDashStyle? ToDashStyle(int linePattern) =>
            linePattern == 0 ? null : OfficeStrokeDashStyleMapper.FromVisioLinePattern(linePattern);

        internal static int FromDashStyle(OfficeStrokeDashStyle? dashStyle, int current) {
            if (!dashStyle.HasValue) return 0;
            if (!Enum.IsDefined(typeof(OfficeStrokeDashStyle), dashStyle.Value)) throw new ArgumentOutOfRangeException(nameof(dashStyle));
            // Keep a native pattern that already reads as the requested style, so a round trip does not flatten it.
            return current != 0 && OfficeStrokeDashStyleMapper.FromVisioLinePattern(current) == dashStyle.Value
                ? current
                : OfficeStrokeDashStyleMapper.ToVisioLinePattern(dashStyle.Value);
        }

        internal static int ValidateLinePattern(int value, string parameterName) {
            if (value < 0 || value > 254) throw new ArgumentOutOfRangeException(parameterName, "Visio line patterns range from 0 to 254.");
            return value;
        }

        internal static OfficeLineMarkerKind? ToMarkerKind(int? arrowCode) {
            if (!arrowCode.HasValue) return null;
            if (arrowCode.Value == 0) return OfficeLineMarkerKind.None;
            // Arrowheads without a qualified shared shape read as the filled triangle the projection draws for them.
            return arrowCode.Value switch {
                1 => OfficeLineMarkerKind.Arrow,
                20 => OfficeLineMarkerKind.Oval,
                22 => OfficeLineMarkerKind.Diamond,
                _ => OfficeLineMarkerKind.Triangle
            };
        }

        internal static int? FromMarkerKind(OfficeLineMarkerKind? kind, int? current) {
            if (!kind.HasValue) return null;
            if (current.HasValue && ToMarkerKind(current) == kind) return current;
            return kind.Value switch {
                OfficeLineMarkerKind.None => 0,
                OfficeLineMarkerKind.Arrow => 1,
                OfficeLineMarkerKind.Oval => 20,
                OfficeLineMarkerKind.Diamond => 22,
                // Visio has no stealth arrowhead; the filled triangle is the nearest native shape.
                OfficeLineMarkerKind.Triangle or OfficeLineMarkerKind.Stealth => 13,
                _ => throw new ArgumentOutOfRangeException(nameof(kind))
            };
        }
    }
}
