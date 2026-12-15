namespace OfficeIMO.Excel {
    /// <summary>
    /// Routes worksheet connectors: connection site positions on a shape's box and the preset, frame, rotation and
    /// flips that draw a connector from one point to another as Excel stores them.
    /// </summary>
    internal static class ExcelConnectorGeometry {
        internal enum Side { Top, Left, Bottom, Right }

        /// <summary>A connector frame: the preset, the unrotated frame, its turn and flips, and the box it covers.</summary>
        internal readonly struct Route {
            internal Route(string preset, long x, long y, long width, long height, bool quarterTurn, bool flipH, bool flipV,
                long boxX, long boxY, long boxWidth, long boxHeight) {
                Preset = preset;
                X = x;
                Y = y;
                Width = width;
                Height = height;
                QuarterTurn = quarterTurn;
                FlipH = flipH;
                FlipV = flipV;
                BoxX = boxX;
                BoxY = boxY;
                BoxWidth = boxWidth;
                BoxHeight = boxHeight;
            }

            internal string Preset { get; }
            internal long X { get; }
            internal long Y { get; }
            internal long Width { get; }
            internal long Height { get; }
            internal bool QuarterTurn { get; }
            internal bool FlipH { get; }
            internal bool FlipV { get; }
            internal long BoxX { get; }
            internal long BoxY { get; }
            internal long BoxWidth { get; }
            internal long BoxHeight { get; }
        }

        internal static OfficeConnectorKind KindOf(string? preset) {
            if (preset == null) return OfficeConnectorKind.Straight;
            if (preset.StartsWith("bentConnector", StringComparison.Ordinal)) return OfficeConnectorKind.Elbow;
            if (preset.StartsWith("curvedConnector", StringComparison.Ordinal)) return OfficeConnectorKind.Curved;
            return OfficeConnectorKind.Straight;
        }

        private static bool IsEllipse(string? preset) => preset is "ellipse";

        /// <summary>The number of connection sites this reader can place on a preset.</summary>
        internal static int SiteCount(string? preset) => IsEllipse(preset) ? 8 : 4;

        /// <summary>The site that faces <paramref name="side"/>.</summary>
        internal static int SiteFacing(string? preset, Side side) => IsEllipse(preset)
            ? side switch { Side.Top => 0, Side.Left => 2, Side.Bottom => 4, _ => 6 }
            : side switch { Side.Top => 0, Side.Left => 1, Side.Bottom => 2, _ => 3 };

        /// <summary>The point of a connection site on a shape's box, and whether a line leaves it vertically.</summary>
        internal static (long X, long Y, bool Vertical) SitePoint(string? preset, (long X, long Y, long Width, long Height) box, int site) {
            long left = box.X, top = box.Y, right = box.X + box.Width, bottom = box.Y + box.Height;
            long centerX = box.X + box.Width / 2, centerY = box.Y + box.Height / 2;
            if (IsEllipse(preset)) {
                // The diagonal sites sit on the ellipse at 45 degrees.
                long insetX = (long)Math.Round(box.Width * (1D - Math.Sqrt(0.5D)) / 2D);
                long insetY = (long)Math.Round(box.Height * (1D - Math.Sqrt(0.5D)) / 2D);
                return site switch {
                    0 => (centerX, top, true),
                    1 => (left + insetX, top + insetY, false),
                    2 => (left, centerY, false),
                    3 => (left + insetX, bottom - insetY, false),
                    4 => (centerX, bottom, true),
                    5 => (right - insetX, bottom - insetY, false),
                    6 => (right, centerY, false),
                    _ => (right - insetX, top + insetY, false)
                };
            }
            return site switch {
                0 => (centerX, top, true),
                1 => (left, centerY, false),
                2 => (centerX, bottom, true),
                _ => (right, centerY, false)
            };
        }

        /// <summary>
        /// The frame that draws a connector from start to end. An elbow or curve leaves the start horizontally unless
        /// <paramref name="startVertical"/>, then Office's frame is turned a quarter; it bends once when the ends leave
        /// in different directions.
        /// </summary>
        internal static Route Plan(OfficeConnectorKind kind, long startX, long startY, long endX, long endY, bool startVertical, bool endVertical) {
            long dx = endX - startX, dy = endY - startY;
            long boxX = Math.Min(startX, endX), boxY = Math.Min(startY, endY);
            long boxWidth = Math.Abs(dx), boxHeight = Math.Abs(dy);
            if (kind == OfficeConnectorKind.Straight) {
                return new Route("straightConnector1", boxX, boxY, boxWidth, boxHeight, false, dx < 0, dy < 0, boxX, boxY, boxWidth, boxHeight);
            }

            bool oneBend = startVertical != endVertical;
            string preset = (kind == OfficeConnectorKind.Elbow ? "bentConnector" : "curvedConnector") + (oneBend ? "2" : "3");
            if (!startVertical) {
                return new Route(preset, boxX, boxY, boxWidth, boxHeight, false, dx < 0, dy < 0, boxX, boxY, boxWidth, boxHeight);
            }

            // Turned a quarter clockwise, the frame's x axis runs down the sheet: its width is the vertical span.
            long centerX = boxX + boxWidth / 2, centerY = boxY + boxHeight / 2;
            bool flipH = dy < 0;
            bool flipV = dx > 0;
            return new Route(preset, centerX - boxHeight / 2, centerY - boxWidth / 2, boxHeight, boxWidth, true, flipH, flipV,
                boxX, boxY, boxWidth, boxHeight);
        }

        /// <summary>The side of a shape that faces another shape's center.</summary>
        internal static (Side From, Side To) FacingSides((long X, long Y, long Width, long Height) from, (long X, long Y, long Width, long Height) to) {
            double dx = (to.X + to.Width / 2D) - (from.X + from.Width / 2D);
            double dy = (to.Y + to.Height / 2D) - (from.Y + from.Height / 2D);
            if (Math.Abs(dx) >= Math.Abs(dy)) {
                return dx >= 0 ? (Side.Right, Side.Left) : (Side.Left, Side.Right);
            }
            return dy >= 0 ? (Side.Bottom, Side.Top) : (Side.Top, Side.Bottom);
        }
    }
}
