using System.Xml.Linq;
using global::ChartForgeX.Diagnostics;
using global::ChartForgeX.Drawio;
using global::ChartForgeX.Markup;
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;
using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;
using OfficeIMO.PowerPoint;
using StaticMarkdownRenderer = OfficeIMO.MarkdownRenderer.MarkdownRenderer;
using Xunit;

namespace OfficeIMO.ChartForgeX.Markdown.Tests;

public sealed class DrawioMarkupTests {
    private const string Stencil = """
        <shape name="Approval" w="90" h="60" strokewidth="inherit">
          <background>
            <path>
              <move x="0" y="0"/>
              <line x="90" y="0"/>
              <curve x1="75" y1="25" x2="65" y2="60" x3="45" y3="60"/>
              <line x="0" y="60"/>
              <close/>
            </path>
          </background>
          <foreground><fill/></foreground>
        </shape>
        """;

    private const string Diagram = """
        <mxfile>
          <diagram id="other" name="Other page">
            <mxGraphModel><root>
              <mxCell id="0"/><mxCell id="1" parent="0"/>
              <mxCell id="draft" parent="1" value="Unselected graphic" vertex="1">
                <mxGeometry width="150" height="90" as="geometry"/>
              </mxCell>
            </root></mxGraphModel>
          </diagram>
          <diagram id="approval" name="Approval page">
            <mxGraphModel><root>
              <mxCell id="0"/><mxCell id="1" parent="0"/>
              <mxCell id="review" parent="1" value="Approve request" vertex="1"
                      style="shape=mxgraph.demo.approval;fillColor=#D42A64;strokeColor=none">
                <mxGeometry width="180" height="120" as="geometry"/>
              </mxCell>
            </root></mxGraphModel>
          </diagram>
        </mxfile>
        """;

    private const string Fence = "~~~drawio page=approval\n" + Diagram + "\n~~~";

    [Fact]
    public void PowerPointColumnRetainsSelectedPageAndSuppliedStencilAfterReopening() {
        var renderOptions = new DrawioRenderOptions { RequireLossless = true };
        renderOptions.StencilLibraries.Add(DrawioStencilLibrary.Parse(Stencil, "mxgraph.demo"));
        const string alternateStencil = """
            <shape name="Approval" w="90" h="60" strokewidth="inherit">
              <background><rect x="0" y="0" w="90" h="60"/></background>
              <foreground><fill/></foreground>
            </shape>
            """;
        renderOptions.StencilLibraries.Add(DrawioStencilLibrary.Parse(alternateStencil, "mxgraph.demo"));
        var diagnostics = new List<MarkupDiagnostic>();
        var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
        reader.DocumentTransforms.Add(DrawioMarkdownAdapter.CreateTransform(diagnostic: diagnostics.Add, renderOptions: renderOptions));
        renderOptions.StencilLibraries.Clear();

        string nested = string.Join("\n", (Fence + "\n_Approval caption_").Split('\n').Select(line => "  " + line));
        string input = "@slide title=\"Review\" layout=comparison\n\n::columns gap=4%\n\n::left width=48%\n"
            + "- Checklist\n\n" + nested + "\n\n::right width=48%\n## Complete\n- Summary";
        var parsed = OfficeMarkupParser.Parse(input, new OfficeMarkupParserOptions {
            Profile = OfficeMarkupProfile.Presentation,
            MarkdownOptions = reader
        });

        using var packageBytes = new MemoryStream();
        using (var presentation = parsed.Document.ToPowerPoint(new MarkupPowerPointExportOptions { MermaidDiagramsAsImages = false })) {
            presentation.Save(packageBytes);
        }
        Assert.Empty(diagnostics);

        using var reopened = PowerPointDocument.Load(new MemoryStream(packageBytes.ToArray()));
        var slide = Assert.Single(reopened.Slides);
        var picture = Assert.Single(slide.Shapes.OfType<PowerPointImage>());
        Assert.Contains("Approval page", picture.AltText);
        var caption = Assert.Single(slide.TextBoxes, text => text.Text == "Approval caption");
        Assert.True(caption.Top.ToInches() >= picture.Top.ToInches() + picture.Height.ToInches());
        Assert.Contains(slide.TextBoxes, text => text.Text.Contains("Summary"));

        using var source = new MemoryStream(picture.GetImageBytes());
        var svg = XDocument.Load(source).Root!;
        Assert.Contains("Approve request", svg.Value);
        Assert.DoesNotContain("Unselected graphic", svg.Value);
        XNamespace ns = "http://www.w3.org/2000/svg";
        var contour = Assert.Single(svg.Descendants(ns + "path"), path => (string?)path.Attribute("fill") == "#D42A64");
        Assert.Contains("C", (string?)contour.Attribute("d"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LosslessModeRetainsSourceAndReportsMissingStencil(bool html) {
        var renderOptions = new DrawioRenderOptions { RequireLossless = true };
        var diagnostics = new List<MarkupDiagnostic>();
        if (html) {
            var rendererOptions = new MarkdownRendererOptions();
            DrawioMarkdownAdapter.ConfigureHtml(rendererOptions, diagnostics.Add, renderOptions);
            renderOptions.RequireLossless = false;
            string output = StaticMarkdownRenderer.RenderBodyHtml(Fence, rendererOptions);
            Assert.Contains("language-drawio", output);
            Assert.Contains("mxgraph.demo.approval", output);
            Assert.DoesNotContain("class=\"officeimo-drawio\"", output);
        } else {
            var document = MarkdownDocument.Parse(Fence);
            DrawioMarkdownAdapter.Materialize(document, diagnostic: diagnostics.Add, renderOptions: renderOptions);
            Assert.Equal(Diagram.Replace("\r\n", "\n"), Assert.Single(document.DescendantObjectsOfType<CodeBlock>()).Content.TrimEnd());
            Assert.Empty(document.DescendantObjectsOfType<ImageBlock>());
        }
        var error = Assert.Single(diagnostics);
        Assert.Equal("MissingStencil", error.Code);
        Assert.Contains("Page 'approval', cell 'review'.", error.Message);
        Assert.Equal(VisualDiagnosticSeverity.Error, error.Severity);
    }
}
