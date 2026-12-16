using OfficeIMO.Visio;

namespace OfficeIMO.Examples.Visio;

public static class LegacyXml {
    public static void Example_LegacyXml(string folderPath) {
        Directory.CreateDirectory(folderPath);
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Workflow", OfficeLength.Inches(10), OfficeLength.Inches(7));
        var start = new VisioShape("1", OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), "Start");
        var end = new VisioShape("2", OfficeLength.Inches(6), OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), "Finish");
        page.ShapeList.Add(start);
        page.ShapeList.Add(end);
        page.ConnectorList.Add(new VisioConnector(start, end));

        // Visio 2003 XML can't carry everything a modern drawing holds; this example accepts the reported loss.
        var accept = new VisioSaveOptions { LossPolicy = OfficeLossPolicy.Report };
        string path = Path.Combine(folderPath, "workflow.vdx");
        OfficeConversionReport saved = document.Save(path, accept);
        foreach (var diagnostic in saved.Diagnostics)
            Console.WriteLine(diagnostic.Message);

        using VisioDocument imported = VisioDocument.Load(path, new VisioLoadOptions {
            OnReport = report => {
                foreach (var diagnostic in report.Diagnostics) Console.WriteLine(diagnostic.Message);
            }
        });
        imported.Pages[0].Shapes[0].Text = "Reviewed";
        imported.Save(Path.Combine(folderPath, "workflow.vsdx"));
        imported.Save(Path.Combine(folderPath, "workflow-edited.vdx"), accept);
    }
}
