using System.Management.Automation;
using System.Management.Automation.Runspaces;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PSWriteOffice.Cmdlets.Pdf;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class PdfStampCmdletWorkflowTests : IDisposable {
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-pdf-stamp-" + Guid.NewGuid().ToString("N"));
    public PdfStampCmdletWorkflowTests() => Directory.CreateDirectory(_root);
    public void Dispose() => Directory.Delete(_root, true);

    [Theory]
    [InlineData("tif")]
    [InlineData("jpg")]
    public void BehindImageWithoutSizeUsesTheDisplayedOrientation(string extension) {
        var stored = new OfficeRasterImage(96, 48, OfficeColor.Red);
        byte[] encoded = extension == "tif" ? OfficeTiffCodec.Encode(stored) : OfficeJpegCodec.Encode(stored);
        var metadata = OfficeImageMetadata.Read(encoded);
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)6);
        string image = Path.Combine(_root, "rotated." + extension), source = Path.Combine(_root, "source.pdf"), output = Path.Combine(_root, "stamped.pdf");
        File.WriteAllBytes(image, OfficeImageMetadata.Apply(encoded, metadata));
        File.WriteAllBytes(source, PdfDocument.Create(document => document.Page(page => page.Content(content => content.Paragraph("Body")))).ToBytes());

        using var runspace = Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript("param($source, $output, $image) Add-OfficePdfStamp -Path $source -OutputPath $output -ImagePath $image -Behind -ErrorAction Stop")
            .AddArgument(source).AddArgument(output).AddArgument(image);
        shell.Invoke();
        Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error.Select(error => error.ToString())));

        PdfWatermarkOptions watermark = Assert.Single(PdfDocument.Load(output).Stamp.ReadWatermarks());
        Assert.Equal(48D, watermark.Width.ToPoints(), 3);
        Assert.Equal(96D, watermark.Height.ToPoints(), 3);
    }

    [Fact]
    public void BehindTextKeepsTheRequestedSizeOnMixedPageSizes() {
        string source = Path.Combine(_root, "mixed.pdf"), output = Path.Combine(_root, "stamped.pdf");
        File.WriteAllBytes(source, PdfDocument.Create(document => {
            document.Page(page => page.Size(OfficeLength.Points(600), OfficeLength.Points(800)).Content(content => content.Paragraph("Large")));
            document.Page(page => page.Size(OfficeLength.Points(300), OfficeLength.Points(400)).Content(content => content.Paragraph("Small")));
        }).ToBytes());

        using var runspace = Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript("param($source, $output) Add-OfficePdfStamp -Path $source -OutputPath $output -Text 'DRAFT' -Size 24 -Behind -ErrorAction Stop")
            .AddArgument(source).AddArgument(output);
        shell.Invoke();
        Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error.Select(error => error.ToString())));

        byte[] stamped = File.ReadAllBytes(output);
        string id = Assert.Single(PdfDocument.Load(stamped).Stamp.ReadWatermarks()).Id;
        double TextHeight(int page) => PdfDocument.Load(stamped).Render.Interactions(page).Regions.Where(region => region.WatermarkId == id).Max(region => Math.Abs(region.Quad.Height));
        Assert.Equal(TextHeight(1), TextHeight(2), 1);
    }

    [Fact]
    public void BehindTextSizesItsBoxFromTheSelectedPagesOnly() {
        string source = Path.Combine(_root, "mixed.pdf"), output = Path.Combine(_root, "stamped.pdf");
        File.WriteAllBytes(source, PdfDocument.Create(document => {
            document.Page(page => page.Size(OfficeLength.Points(600), OfficeLength.Points(800)).Content(content => content.Paragraph("Large")));
            document.Page(page => page.Size(OfficeLength.Points(100), OfficeLength.Points(400)).Margin(OfficeLength.Points(10)).Content(content => content.Paragraph("S")));
        }).ToBytes());

        using var runspace = Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript("param($source, $output) Add-OfficePdfStamp -Path $source -OutputPath $output -Text 'DRAFT' -Behind -Page 1 -ErrorAction Stop")
            .AddArgument(source).AddArgument(output);
        shell.Invoke();
        Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error.Select(error => error.ToString())));

        Assert.Equal(600D, Assert.Single(PdfDocument.Load(output).Stamp.ReadWatermarks()).Width.ToPoints(), 1);
    }

    private static Runspace Open() {
        var state = InitialSessionState.CreateDefault();
        state.ImportPSModule(new[] { typeof(NewOfficePdfCommand).Assembly.Location });
        var runspace = RunspaceFactory.CreateRunspace(state);
        runspace.Open();
        return runspace;
    }
}
