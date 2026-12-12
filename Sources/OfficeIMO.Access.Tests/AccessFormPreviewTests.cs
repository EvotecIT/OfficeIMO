using System.Globalization;
using System.Threading;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessFormPreviewTests {
        private static readonly DateTime Clock = new(2025, 1, 23);

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void PreviewClipsTextToNativeBoundsAndUsesOnlyTheSuppliedRow(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = schema.Tables.Add("Items");
            items.Columns.Add("Item", AccessDataType.ShortText);
            items.Columns.Add("Units", AccessDataType.Int32);
            items.AppendRow(new AccessRowValues { ["Item"] = "Stored", ["Units"] = 77 });
            using var application = schema.BuildApplication();
            application.Forms.Add("Stock", new AccessDesign("Items", 7200, 1440)
                .Label("Title", "Item", 120, 60, 1200, 400)
                .TextBox("Product", application.Tables["Items"].Columns["Item"], 1500, 60, 3200, 400)
                .CalculatedTextBox("DoubleUnits", AccessExpression.Parse("=[Units]*2"), 4800, 60, 1800, 400)
                .Button("Done", "Done", 5400, 840, 1800, 600));
            using var stream = new MemoryStream();
            application.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            var form = loaded.Forms["Stock"];
            var row = new AccessRowValues { ["Item"] = "Łódź & <papier>", ["units"] = 12 };
            Assert.True(loaded.Capabilities.Single(c => c.Operation == "form.preview").IsSupported);
            var drawing = form.CreateFormPreview("items", row, CultureInfo.InvariantCulture, Clock);
            Assert.Equal(360, drawing.Width);
            Assert.Equal(72, drawing.Height);
            var clips = drawing.Elements.OfType<OfficeDrawingGroup>().ToArray();
            Assert.Equal(4, clips.Length);
            Assert.Equal(75, clips[1].X);
            Assert.Equal(3, clips[1].Y);
            Assert.Equal(160, clips[1].ClipPath.Width);
            Assert.Equal(20, clips[1].ClipPath.Height);
            row["Item"] = null;
            var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));
            XNamespace ns = "http://www.w3.org/2000/svg";
            Assert.Equal(new[] { "Item", "Łódź & <papier>", "24", "Done" }, svg.Descendants(ns + "text").Select(t => t.Value));
            Assert.Equal(3, form.CreateFormPreview("Items", row, CultureInfo.InvariantCulture, Clock)
                .Elements.OfType<OfficeDrawingGroup>().Count());
            Assert.Throws<InvalidOperationException>(() => form.CreateFormPreview());
            Assert.Throws<ArgumentException>(() => form.CreateFormPreview("Other", row, CultureInfo.InvariantCulture, Clock));
            row.Remove("Units");
            Assert.Throws<KeyNotFoundException>(() => form.CreateFormPreview("Items", row, CultureInfo.InvariantCulture, Clock));
            Assert.False(loaded.IsModified);
        }

        [Fact]
        public void UnboundPreviewRequiresAnInertFormAndHonorsCancellation() {
            using var schema = AccessDocument.Create();
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var design = new AccessDesign("Menu").Button("CloseMenu", "Close", 0, 0, 1500, 400);
            var form = app.Forms.Add("Menu", design);
            Assert.Contains("Close", OfficeDrawingSvgExporter.ToSvg(form.CreateFormPreview()));
            Assert.Throws<OperationCanceledException>(() => form.CreateFormPreview(cancellationToken: new CancellationToken(true)));
            var report = app.Reports.Add("Summary", new AccessDesign("Items"));
            Assert.Throws<InvalidOperationException>(() => report.CreateFormPreview());
            app.Macros.Add("Halt", AccessMacroAction.StopMacro);
            form.SetEventBinding(AccessEventKind.Click, "Halt", "CloseMenu");
            Assert.False(app.Capabilities.Single(c => c.Operation == "form.preview").IsSupported);
            Assert.Throws<NotSupportedException>(() => form.CreateFormPreview());
        }
    }
}
