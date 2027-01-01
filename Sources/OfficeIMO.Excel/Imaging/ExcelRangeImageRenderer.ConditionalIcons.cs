using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    internal static partial class ExcelRangeImageRenderer {
        private static void RenderRasterConditionalIcons(OfficeRasterCanvas canvas, ExcelRangeVisualInfo snapshot, ExcelImageExportOptions options) {
            double scale = options.Scale;
            foreach (ExcelVisualConditionalIcon icon in snapshot.ConditionalIcons) {
                DrawConditionalIcon(canvas, icon, scale);
            }
        }

        private static void AppendSvgConditionalIcons(
            StringBuilder builder,
            ExcelRangeVisualInfo snapshot,
            ExcelImageExportOptions options,
            System.Threading.CancellationToken cancellationToken,
            OfficeSvgUtf8CompositionBudget? budget) {
            double scale = options.Scale;
            foreach (ExcelVisualConditionalIcon icon in snapshot.ConditionalIcons) {
                cancellationToken.ThrowIfCancellationRequested();
                AppendSvgFragment(builder, budget, fragment => AppendSvgConditionalIcon(fragment, icon, scale));
            }
        }

        private static void DrawConditionalIcon(OfficeRasterCanvas canvas, ExcelVisualConditionalIcon icon, double scale) {
            IconBounds bounds = GetConditionalIconBounds(icon, scale);
            OfficeConditionalIconRenderer.DrawRaster(canvas, bounds.X, bounds.Y, bounds.Size, icon.Icon);
        }

        private static void AppendSvgConditionalIcon(StringBuilder builder, ExcelVisualConditionalIcon icon, double scale) {
            IconBounds bounds = GetConditionalIconBounds(icon, scale);
            OfficeConditionalIconRenderer.AppendSvg(builder, bounds.X, bounds.Y, bounds.Size, icon.Icon);
        }

        private static IconBounds GetConditionalIconBounds(ExcelVisualConditionalIcon icon, double scale) {
            if (icon.Kind == OfficeConditionalIconKind.None) return new IconBounds(icon.X * scale, icon.Y * scale, 0D);
            double cellX = icon.X * scale;
            double cellY = icon.Y * scale;
            var bounds = OfficeConditionalIconRenderer.GetCellBounds(icon.Width, icon.Height, scale,
                ExcelConditionalVisualEvaluator.GetIconFontSize(icon.Style), ExcelConditionalVisualEvaluator.GetIconAlignment(icon.Style));
            return new IconBounds(cellX + bounds.X, cellY + bounds.Y, bounds.Size);
        }

        private readonly struct IconBounds {
            internal IconBounds(double x, double y, double size) {
                X = x;
                Y = y;
                Size = size;
            }

            internal double X { get; }

            internal double Y { get; }

            internal double Size { get; }
        }
    }
}
