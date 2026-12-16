using OfficeIMO.Drawing;
using OfficeIMO.IWork;

namespace OfficeIMO.Word.IWork;

public static partial class WordIWorkConverter {
    private static void ApplyTableBorders(WordTableCell target, OfficeBorderBox borders, bool clearMissing) {
        var result = target.Borders;
        if (clearMissing) {
            result.LeftStyle = result.TopStyle = result.RightStyle = result.BottomStyle = WordBorderStyle.Nil;
        }
        if (borders.Left is { } left) {
            result.LeftStyle = left.IsVisible ? WordBorderStyle.Single : WordBorderStyle.Nil;
            result.LeftColorValue = left.IsVisible ? left.Color.ToRgbHex() : null;
            result.LeftSize = left.IsVisible ? WordBorderLengths.FromSize(BorderSize(left.Width.ToPoints())) : null;
        }
        if (borders.Top is { } top) {
            result.TopStyle = top.IsVisible ? WordBorderStyle.Single : WordBorderStyle.Nil;
            result.TopColorValue = top.IsVisible ? top.Color.ToRgbHex() : null;
            result.TopSize = top.IsVisible ? WordBorderLengths.FromSize(BorderSize(top.Width.ToPoints())) : null;
        }
        if (borders.Right is { } right) {
            result.RightStyle = right.IsVisible ? WordBorderStyle.Single : WordBorderStyle.Nil;
            result.RightColorValue = right.IsVisible ? right.Color.ToRgbHex() : null;
            result.RightSize = right.IsVisible ? WordBorderLengths.FromSize(BorderSize(right.Width.ToPoints())) : null;
        }
        if (borders.Bottom is { } bottom) {
            result.BottomStyle = bottom.IsVisible ? WordBorderStyle.Single : WordBorderStyle.Nil;
            result.BottomColorValue = bottom.IsVisible ? bottom.Color.ToRgbHex() : null;
            result.BottomSize = bottom.IsVisible ? WordBorderLengths.FromSize(BorderSize(bottom.Width.ToPoints())) : null;
        }
    }

    private static uint BorderSize(double points) => checked((uint)Math.Round(points * 8d, MidpointRounding.AwayFromZero));

    private static IEnumerable<double> TableBorderWidths(IWorkTable table, CancellationToken token) {
        if (!table.HasBorderDeclarations) yield break;
        for (int row = 1; row <= table.RowCount; row++) {
            token.ThrowIfCancellationRequested();
            for (int column = 1; column <= table.ColumnCount; column++) {
                var borders = table.GetBorders(row, column);
                if (borders.Left is { IsVisible: true } left) yield return left.Width.ToPoints();
                if (borders.Top is { IsVisible: true } top) yield return top.Width.ToPoints();
                if (borders.Right is { IsVisible: true } right) yield return right.Width.ToPoints();
                if (borders.Bottom is { IsVisible: true } bottom) yield return bottom.Width.ToPoints();
            }
        }
    }
}
