using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.TestSupport;

/// <summary>A slide whose words sit outside plain text boxes: alternate content, an equation, a chart, SmartArt and a group.</summary>
internal static class PowerPointShownText {
    /// <summary>The words every text output keeps.</summary>
    internal static readonly string[] Words = { "InWrappedShape", "InSharedPart(InNumerator)/(InDenominator)", "InGroup" };

    /// <summary>The words outputs with charts and SmartArt keep as text.</summary>
    internal static readonly string[] GraphicWords = { "InChartTitle", "InAxisTitle", "InSeries", "InCategory", "InSmartArt", "InAssistant" };

    /// <summary>A word of the branch PowerPoint does not show.</summary>
    internal const string FallbackWord = "InFallback";

    internal const string Equation = """
        <a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <m:f><m:num><m:r><m:t>InNumerator</m:t></m:r></m:num><m:den><m:r><m:t>InDenominator</m:t></m:r></m:den></m:f></m:oMath></a14:m>
        """;

    /// <param name="inlines">What the wrapped shape holds instead of its two lines.</param>
    /// <param name="onLayout">Whether the wrapped shape sits on the slide's layout instead of the slide.</param>
    internal static byte[] Create(string? inlines = null, bool onLayout = false) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTextBox("InGroup", OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(200), OfficeLength.Points(40));
        slide.AddRectangle(OfficeLength.Points(240), OfficeLength.Points(20), OfficeLength.Points(40), OfficeLength.Points(40));
        slide.GroupShapes(slide.Shapes.ToArray());
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "InCategory" }, new[] { new OfficeSeries("InSeries", new[] { 1d }) }));
        chart.Title = "InChartTitle";
        slide.AddSmartArt(nodeTexts: new[] { "InSmartArt", "InAssistant" });

        using var package = new MemoryStream();
        byte[] saved = presentation.ToBytes();
        package.Write(saved, 0, saved.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string wrapped = "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
                + "<mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">"
                + Shape(90, inlines ?? "<a:r><a:t>InWrappedShape</a:t></a:r><a:br/><a:r><a:t>InSharedPart</a:t></a:r>" + Equation) + "</mc:Choice>"
                + "<mc:Fallback>" + Shape(90, "<a:r><a:t>" + FallbackWord + "</a:t></a:r>") + "</mc:Fallback></mc:AlternateContent>";
            Edit(archive, onLayout ? "ppt/slideLayouts/slideLayout" : "ppt/slides/slide", xml => xml.Replace("</p:spTree>", wrapped + "</p:spTree>"));
            // One node says that it is a node, and the other is an assistant in an organization chart.
            Edit(archive, "ppt/graphics/data", xml => new Regex("<dgm:pt (?=(?:(?!</dgm:pt>).)*InSmartArt)(?![^>]*type=)", RegexOptions.Singleline)
                .Replace(new Regex("<dgm:pt (?=(?:(?!</dgm:pt>).)*InAssistant)(?![^>]*type=)", RegexOptions.Singleline).Replace(xml, "<dgm:pt type=\"asst\" "), "<dgm:pt type=\"node\" "));
            Edit(archive, "ppt/charts/chart", xml => new Regex("<c:catAx>.*?<c:axPos [^>]*/>", RegexOptions.Singleline).Replace(xml, match => match.Value
                + "<c:title xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>InAxisTitle</a:t></a:r></a:p></c:rich></c:tx></c:title>", 1));
        }
        return package.ToArray();
    }

    /// <summary>A slide with one table cell that holds <paramref name="inlines"/>.</summary>
    internal static byte[] CreateTable(string inlines) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTable(1, 1).GetCell(0, 0).Text = "Cell";
        using var package = new MemoryStream();
        byte[] saved = presentation.ToBytes();
        package.Write(saved, 0, saved.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            Edit(archive, "ppt/slides/slide", xml => new Regex("<a:p>(?:(?!</a:p>).)*Cell.*?</a:p>", RegexOptions.Singleline).Replace(xml, "<a:p>" + inlines + "</a:p>", 1));
        }
        return package.ToArray();
    }

    private static void Edit(ZipArchive archive, string prefix, Func<string, string> edit) {
        ZipArchiveEntry[] entries = archive.Entries.Where(item => item.FullName.StartsWith(prefix, StringComparison.Ordinal)).ToArray();
        if (entries.Length == 0) throw new InvalidOperationException("The presentation has no part " + prefix + ".");
        foreach (ZipArchiveEntry entry in entries) {
            string name = entry.FullName, xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(edit(xml));
        }
    }

    private static string Shape(int id, string inlines) =>
        "<p:sp xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
        + "<p:nvSpPr><p:cNvPr id=\"" + id + "\" name=\"Equation\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"300000\" y=\"300000\"/>"
        + "<a:ext cx=\"3000000\" cy=\"600000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:p>" + inlines + "</a:p></p:txBody></p:sp>";
}
