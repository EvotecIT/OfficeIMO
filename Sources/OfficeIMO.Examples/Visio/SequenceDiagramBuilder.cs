using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

namespace OfficeIMO.Examples.Visio {
    public static class SequenceDiagramBuilder {
        public static void Example_SequenceDiagramBuilder(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Sequence diagram builder");
            string filePath = Path.Combine(folderPath, "Sequence Diagram Builder.vsdx");

            using var nativeDocument1 = VisioDocument.Create(filePath);
            nativeDocument1.SequenceDiagram("Checkout Sequence", sequence => sequence
                    .Title()
                    .Theme(VisioStyleTheme.Fluent())
                    .PageSize(OfficeLength.Inches(8), OfficeLength.Inches(5))
                    .Actor("customer", "Customer")
                    .Participant("web", "Web App")
                    .Control("api", "Orders API")
                    .Database("db", "Orders DB")
                    .Call("customer", "web", "Checkout", "checkout")
                    .Call("web", "api", "POST /orders", "post-order")
                    .Async("api", "db", "Persist order", "persist")
                    .Return("api", "web", "201 Created", "created")
                    .SelfMessage("web", "Render receipt", id: "render"));
            nativeDocument1.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
