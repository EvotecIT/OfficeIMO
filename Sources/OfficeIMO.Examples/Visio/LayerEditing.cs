using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class LayerEditing {
        public static void Example_LayerEditing(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Layer editing");
            string filePath = Path.Combine(folderPath, "Layer Editing.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Layered Architecture", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            page.AddLayer("Infrastructure");
            page.AddLayer("Annotations").Print = false;

            VisioShape server = page.AddStencilShape(VisioStencils.Network.Get("server"), OfficeLength.Inches(1.25), OfficeLength.Inches(3.05), "Server", "server");
            VisioShape database = page.AddStencilShape(VisioStencils.Network.Get("database"), OfficeLength.Inches(4.25), OfficeLength.Inches(3.05), "Database", "database");
            VisioShape note = page.AddStencilShape(VisioStencils.BasicShapes.Get("rectangle"), OfficeLength.Inches(7), OfficeLength.Inches(3), "Internal note", "note");
            VisioConnector connector = page.AddConnector(server, database, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left });
            connector.Label = "SQL";

            page.AddToLayer("Infrastructure", server)
                .AddToLayer("Infrastructure", database)
                .AddToLayer("Infrastructure", connector)
                .AddToLayer("Annotations", note);

            page.SelectLayer("Infrastructure").Stroke(Color.DodgerBlue, OfficeLength.Inches(0.02));
            page.SelectLayer("Annotations").Fill(Color.LightYellow);

            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
