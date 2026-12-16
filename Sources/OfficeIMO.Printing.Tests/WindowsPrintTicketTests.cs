using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Printing.Tests;

public sealed class WindowsPrintTicketTests {
    // A finishing printer's PrintCapabilities: a job-wide staple feature, a document hole punch, borderless pages, and a vendor
    // feature whose private keywords must not be read as Print Schema ones.
    private static readonly byte[] Finisher = Encoding.UTF8.GetBytes("""
        <?xml version="1.0" encoding="UTF-8"?>
        <psf:PrintCapabilities xmlns:psf="http://schemas.microsoft.com/windows/2003/08/printing/printschemaframework"
            xmlns:psk="http://schemas.microsoft.com/windows/2003/08/printing/printschemakeywords" xmlns:ven="http://example.com/vendor" version="1">
          <psf:Feature name="psk:JobStapleAllDocuments">
            <psf:Option name="psk:None"/><psf:Option name="psk:StapleTopLeft"/><psf:Option name="psk:StapleDualLeft"/><psf:Option name="psk:SaddleStitch"/>
          </psf:Feature>
          <psf:Feature name="psk:DocumentHolePunch"><psf:Option name="psk:None"/><psf:Option name="psk:TopEdge"/><psf:Option name="psk:LeftEdge"/></psf:Feature>
          <psf:Feature name="psk:PageBorderless"><psf:Option name="psk:Borderless"/><psf:Option name="psk:None"/></psf:Feature>
          <psf:Feature name="psk:PageOutputQuality"><psf:Option name="psk:Normal"/><psf:Option name="psk:Draft"/><psf:Option name="psk:Photographic"/></psf:Feature>
          <psf:Feature name="ven:Stapler"><psf:Option name="ven:StapleTopRight"/></psf:Feature>
        </psf:PrintCapabilities>
        """);

    [Fact]
    public void FinishingsAndBorderlessAreReadFromPrintSchemaKeywordsOnly() {
        WindowsPrintTicket.Support support = WindowsPrintTicket.ReadSupport(Finisher);

        Assert.Equal(new[] { PrintFinishing.StapleTopLeft, PrintFinishing.StapleDualLeft, PrintFinishing.SaddleStitch, PrintFinishing.Punch }, support.Finishings);
        Assert.True(support.Borderless);
        Assert.Equal(new[] { PrintQuality.Draft, PrintQuality.Normal }, support.Qualities);
        // A driver that does not describe borderless printing leaves it unknown rather than refused.
        WindowsPrintTicket.Support plain = WindowsPrintTicket.ReadSupport(Encoding.UTF8.GetBytes(
            "<psf:PrintCapabilities xmlns:psf=\"http://schemas.microsoft.com/windows/2003/08/printing/printschemaframework\" version=\"1\"/>"));
        Assert.Empty(plain.Finishings);
        Assert.Null(plain.Borderless);
    }

    [Fact]
    public void RequestsBecomeADeltaTicketOnTheFeaturesTheDriverDescribes() {
        IReadOnlyList<WindowsPrintTicket.Selection> selections = WindowsPrintTicket.Select(Settings(new() { Finishings = { PrintFinishing.StapleDualLeft, PrintFinishing.Punch }, Borderless = true }), Finisher);

        Assert.Equal(new WindowsPrintTicket.Selection[] {
            new("JobStapleAllDocuments", "StapleDualLeft", PrintSettingKind.Finishing, PrintFinishing.StapleDualLeft),
            new("DocumentHolePunch", "LeftEdge", PrintSettingKind.Finishing, PrintFinishing.Punch), new("PageBorderless", "Borderless", PrintSettingKind.Borderless)
        }, selections);
        XElement delta = XElement.Parse(Encoding.UTF8.GetString(WindowsPrintTicket.BuildDelta(selections)));
        Assert.Equal(WindowsPrintTicket.Framework + "PrintTicket", delta.Name);
        Assert.Equal(new[] { "psk:JobStapleAllDocuments=psk:StapleDualLeft", "psk:DocumentHolePunch=psk:LeftEdge", "psk:PageBorderless=psk:Borderless" },
            delta.Elements(WindowsPrintTicket.Framework + "Feature").Select(feature =>
                (string)feature.Attribute("name")! + "=" + (string)feature.Element(WindowsPrintTicket.Framework + "Option")!.Attribute("name")!));
        Assert.Empty(WindowsPrintTicket.Select(Settings(new()), Finisher));
        // A quality the ticket lists travels in it; one it does not list is left to DEVMODE.
        IReadOnlyList<WindowsPrintTicket.Selection> draft = WindowsPrintTicket.Select(Settings(new() { Quality = PrintQuality.Draft }), Finisher);
        Assert.Equal(new[] { new WindowsPrintTicket.Selection("PageOutputQuality", "Draft", PrintSettingKind.Quality) }, draft);
        Assert.True(WindowsPrintTicket.CarriesQuality(draft));
        Assert.Empty(WindowsPrintTicket.Select(Settings(new() { Quality = PrintQuality.High }), Finisher));
    }

    [Fact]
    public void RequestsTheDriverDoesNotOfferAreLeftOutAndReported() {
        // One staple position fits a job, and this driver offers neither the second staple nor folding.
        WindowsJobSettings settings = Settings(new() { Finishings = { PrintFinishing.StapleTopLeft, PrintFinishing.SaddleStitch, PrintFinishing.Fold } });
        Assert.Equal("StapleTopLeft", Assert.Single(WindowsPrintTicket.Select(settings, Finisher)).Option);
        Assert.Equal(["SaddleStitch", "Fold"], settings.Ignored.ToList().Select(setting => setting.Requested));
        byte[] noBorderless = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(Finisher).Replace("psk:Borderless", "psk:None"));
        settings = Settings(new() { Borderless = true });
        Assert.Empty(WindowsPrintTicket.Select(settings, noBorderless));
        Assert.Equal(PrintSettingKind.Borderless, Assert.Single(settings.Ignored.ToList()).Kind);
    }

    /// <summary>Settings for a queue whose capabilities list everything, so only the ticket decides what is left out.</summary>
    private static WindowsJobSettings Settings(PrintDeliveryOptions options) => WindowsJobSettings.Resolve(options,
        new PrinterCapabilities { PrinterName = "Office", SupportsBorderless = true, Finishings = options.Finishings.ToArray() },
        new PrintPlan(1, [1], [new PrintSheet(1, global::OfficeIMO.OfficePageSizes.A4, [])]));

    [Fact]
    public void MergedTicketsAreCheckedForEverySelection() {
        WindowsPrintTicket.Selection[] selections = [new("JobStapleAllDocuments", "StapleTopLeft", PrintSettingKind.Finishing, PrintFinishing.StapleTopLeft),
            new("PageBorderless", "Borderless", PrintSettingKind.Borderless)];
        byte[] kept = Encoding.UTF8.GetBytes("""
            <p:PrintTicket xmlns:p="http://schemas.microsoft.com/windows/2003/08/printing/printschemaframework"
                xmlns:k="http://schemas.microsoft.com/windows/2003/08/printing/printschemakeywords" version="1">
              <p:Feature name="k:JobStapleAllDocuments"><p:Option name="k:StapleTopLeft"/></p:Feature>
              <p:Feature name="k:PageBorderless"><p:Option name="k:Borderless"/></p:Feature>
            </p:PrintTicket>
            """);

        Assert.Null(WindowsPrintTicket.FindDropped(selections, kept));
        WindowsPrintTicket.Selection? dropped = WindowsPrintTicket.FindDropped(selections,
            Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(kept).Replace("k:Borderless", "k:None")));
        Assert.Equal(PrintSettingKind.Borderless, dropped!.Value.Kind);
        Assert.Throws<System.Xml.XmlException>(() => WindowsPrintTicket.ReadSupport(Encoding.UTF8.GetBytes("<!DOCTYPE x [<!ENTITY e \"e\">]><x>&e;</x>")));
    }
}
