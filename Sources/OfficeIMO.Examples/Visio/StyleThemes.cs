using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

namespace OfficeIMO.Examples.Visio {
    public static class StyleThemes {
        public static void Example_StyleThemes(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Reusable style themes");
            string flowchartPath = Path.Combine(folderPath, "Styled Process Flowchart.vsdx");
            string blockPath = Path.Combine(folderPath, "Styled Enterprise Block Diagram.vsdx");
            string darkPath = Path.Combine(folderPath, "Styled Dark-Safe Diagram.vsdx");

            VisioStyleTheme process = VisioStyleTheme.Process();
            VisioDocument flowchart = VisioDocument.Create(flowchartPath)
                .Flowchart("Styled Approval Flow", flow => flow
                    .Theme(process)
                    .Start("start", "Request received")
                    .Step("review", "Review request")
                    .Decision("approved", "Approved?")
                    .Step("publish", "Publish decision")
                    .End("done", "Done")
                    .Connect("approved", "review", label: "No"));

            VisioPage flowPage = flowchart.Pages[0];
            flowPage.SelectByMaster("Decision").Style(process.Decision);
            flowPage.SelectConnectedConnectors(flowPage.GetShape("approved")!).Style(process.ControlConnector);
            flowPage.FitToContent(OfficeLength.Inches(0.6), OfficeLength.Inches(0.45));
            flowchart.Save();

            VisioStyleTheme enterprise = VisioStyleTheme.Enterprise();
            using var nativeDocument2 = VisioDocument.Create(blockPath);
            nativeDocument2.BlockDiagram("Styled System Blocks", diagram => diagram
                    .Theme(enterprise)
                    .Region("zone", "Processing Zone", 0, 0, 3, 1)
                    .Block("input", "Input", 0, 0)
                    .EmphasisBlock("processor", "Processor", 1, 0)
                    .Block("output", "Output", 2, 0)
                    .DataFlow("input", "processor")
                    .ControlFlow("processor", "output", "control"));
            nativeDocument2.Save();

            VisioStyleTheme darkSafe = VisioStyleTheme.DarkSafe();
            using var nativeDocument1 = VisioDocument.Create(darkPath);
            nativeDocument1.Flowchart("Dark-Safe Theme Approval", flow => flow
                    .Theme(darkSafe)
                    .Start("start", "New request")
                    .Step("triage", "Triage")
                    .Decision("ready", "Ready?")
                    .Step("ship", "Ship")
                    .End("done", "Done")
                    .Connect("ready", "triage", label: "No"));
            nativeDocument1.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(flowchartPath) { UseShellExecute = true });
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(blockPath) { UseShellExecute = true });
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(darkPath) { UseShellExecute = true });
            }
        }
    }
}
