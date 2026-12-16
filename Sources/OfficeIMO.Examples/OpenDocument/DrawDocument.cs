using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.OpenDocument;

internal static class DrawDocument {
    internal static void Example(string folderPath) {
        Directory.CreateDirectory(folderPath);
        OdgDocument drawing = OdgDocument.Create();
        OdgPage page = drawing.AddPage("Workflow", OfficeLength.Centimeters(24), OfficeLength.Centimeters(16));
        OdgShape start = page.Shapes.AddRoundedRectangle(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(3), OfficeLength.Centimeters(6), OfficeLength.Centimeters(3)), OfficeLength.Centimeters(0.4));
        start.Text = "Receive order";
        start.FillColor = OfficeColor.Parse("#D1E9FF");
        start.FontSize = OfficeLength.Points(18);
        OdgShape end = page.Shapes.AddEllipse(new OfficeRect(OfficeLength.Centimeters(12), OfficeLength.Centimeters(3), OfficeLength.Centimeters(6), OfficeLength.Centimeters(3))); end.Text = "Check stock";
        page.Shapes.AddConnector(start.AddGluePoint(OdgGluePointAlignment.Right), end.AddGluePoint(OdgGluePointAlignment.Left));
        drawing.Layers.Add("Notes", OdgLayerDisplay.Screen);
        page.Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(8), OfficeLength.Centimeters(10), OfficeLength.Centimeters(2)), "Internal review notes").Layer = "Notes";
        OdgShape badge = page.Shapes.AddPath(new OfficeRect(OfficeLength.Centimeters(12), OfficeLength.Centimeters(8), OfficeLength.Centimeters(6), OfficeLength.Centimeters(3)),
            new OdfViewBox(0, 0, 200, 100), "M0 50 Q0 0 50 0 H150 Q200 0 200 50 T150 100 H50 Q0 100 0 50 Z");
        badge.FillColor = OfficeColor.Parse("#DCFAE6");
        drawing.Save(Path.Combine(folderPath, "workflow.odg"));
        drawing.SaveCopy(Path.Combine(folderPath, "workflow.fodg"));

        OdgDocument edited = OdgDocument.Load(Path.Combine(folderPath, "workflow.fodg"));
        edited.Pages[0].Shapes[0].Text = "Order received";
        edited.Save(Path.Combine(folderPath, "workflow-edited.odg"));

        // This profile approximates text and styling; inspect the report before using the preview.
        OdfConversionReport? report = null;
        OfficeDrawing scene = edited.Pages[0].ToDrawing(new OdgDrawingOptions {
            OnReport = finished => report = (OdfConversionReport)finished
        });
        foreach (var mapping in report!.Mappings)
            Console.WriteLine($"{mapping.Feature}: {mapping.Status}");
        File.WriteAllText(Path.Combine(folderPath, "workflow.svg"),
            System.Text.Encoding.UTF8.GetString(scene.ToImage(new OfficeImageExportOptions {
                Format = OfficeImageExportFormat.Svg, SvgSizeUnit = OfficeSvgSizeUnit.Point
            }).Bytes));
        PdfDocument.Create().Compose(document => document.Page(pdfPage => pdfPage
            .Size(global::OfficeIMO.OfficeLength.Points(scene.Width), global::OfficeIMO.OfficeLength.Points(scene.Height)).Margin(global::OfficeIMO.OfficeLength.Points(0)).Content(content => content.Drawing(scene))))
            .Save(Path.Combine(folderPath, "workflow.pdf"));
    }
}
