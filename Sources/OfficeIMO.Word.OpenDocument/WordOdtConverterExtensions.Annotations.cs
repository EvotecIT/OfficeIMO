using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>Writes the charts of a run as pictures that describe their data, and the comments that point at it.</summary>
    private static void CopyChartsAndComments(WordRunInfo run, OdtParagraph target, OdtExportContext context, ref bool wrote) {
        if (run.Source is not { } source) return;
        foreach (WordChart chart in source.EnumerateCharts()) {
            if (!context.Options.IncludeImages || !TryDrawChart(chart, out OfficeImageExportResult? picture, out string description)) {
                context.SkippedCharts++;
                continue;
            }
            OdtImage image = target.AddImage(picture!.Bytes, OfficeLength.Points(chart.GetWidthPoints()), OfficeLength.Points(chart.GetHeightPoints()),
                new OdtImageOptions { FileName = "chart.png" });
            Describe(image, chart.Name, description);
            context.Charts++;
            wrote = true;
        }
        foreach (OfficeXmlNode reference in source.RunNode().Children(WordXml.W, "commentReference")) {
            if (context.FindComment(reference.WAttr("id")) is not { } comment) continue;
            var annotation = new XElement(OdfNamespaces.Office + "annotation");
            if (!string.IsNullOrEmpty(comment.Author)) annotation.Add(new XElement(OdfNamespaces.Dc + "creator", comment.Author));
            if (comment.Created is { } created) annotation.Add(new XElement(OdfNamespaces.Dc + "date", created.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture)));
            if (!string.IsNullOrEmpty(comment.Initials)) annotation.Add(new XElement(OdfNamespaces.Meta + "creator-initials", comment.Initials));
            foreach (string line in (comment.Text ?? string.Empty).Replace("\r\n", "\n").Split('\n')) {
                var paragraph = new XElement(OdfNamespaces.Text + "p");
                OdfTextCodec.Append(paragraph, line);
                annotation.Add(paragraph);
            }
            target.Element.Add(annotation);
            context.Comments++;
        }
    }

    private static bool TryDrawChart(WordChart chart, out OfficeImageExportResult? picture, out string description) {
        picture = null;
        description = string.Empty;
        try {
            if (!chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot)) return false;
            picture = chart.ToImage();
            var lines = new List<string>();
            if (!string.IsNullOrWhiteSpace(snapshot.Title)) lines.Add(snapshot.Title!);
            lines.AddRange(snapshot.Data.Series.Select(series => series.Name + ": " + string.Join(", ", series.Values.Take(MaximumDescribedPoints).Select((value, index) =>
                (index < snapshot.Data.Categories.Count && snapshot.Data.Categories[index].Length > 0 ? snapshot.Data.Categories[index] + " " : string.Empty) +
                value.ToString("G6", CultureInfo.CurrentCulture))) + (series.Values.Count > MaximumDescribedPoints ? ", \u2026" : string.Empty)));
            description = string.Join("\n", lines);
            return true;
        } catch (NotSupportedException) {
            return false;
        }
    }

    private const int MaximumDescribedPoints = 100;

    /// <summary>Gives a picture the title and description that people who cannot see it hear.</summary>
    private static void Describe(OdtImage image, string? title, string? description) {
        if (!string.IsNullOrWhiteSpace(title)) image.Element.Add(new XElement(OdfNamespaces.Svg + "title", title));
        if (!string.IsNullOrWhiteSpace(description)) image.Element.Add(new XElement(OdfNamespaces.Svg + "desc", description));
    }
}
