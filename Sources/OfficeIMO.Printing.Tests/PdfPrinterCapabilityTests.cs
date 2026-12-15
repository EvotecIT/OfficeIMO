using OfficeIMO.Pdf;

namespace OfficeIMO.Printing.Tests;

public sealed class PdfPrinterCapabilityTests {
    // Captured from `lpoptions -p <queue> -l` and `lpoptions -p <queue>` for an HP LaserJet Pro M404 IPP queue on macOS.
    private const string LaserJetChoices = """
        PageSize/Media Size: 100x150mm 184x260mm 195x270mm 4x6 5x8 *A4 A5 A6 B5 B6 DoublePostcardRotated Env10 EnvC5 EnvDL EnvMonarch Executive FanFoldGermanLegal ISOB5 Legal Letter Oficio Postcard Statement roc16k Custom.WIDTHxHEIGHT
        InputSlot/Media Source: Tray1 Tray2 *Auto
        MediaType/Media Type: *Stationery Com.hp.stationeryLightweight Labels Envelope
        ColorModel/Output Mode: *RGB Gray DeviceGray DeviceRGB AdobeRGB
        Duplex/Duplex: *None DuplexNoTumble DuplexTumble
        cupsPrintQuality/cupsPrintQuality: Draft *Normal High
        """;
    private const string LaserJetDestination = "device-uri=ipp://Drukarka%20HP._ipp._tcp.local./ printer-info='Drukarka HP' printer-location printer-make-and-model='HP LaserJet Pro M404-M405' printer-type=16781332";

    [Fact]
    public void CupsQueueReportsDefaultMediaSizesTraysAndDeviceTypeBits() {
        PrinterCapabilities capabilities = CupsPdfPrinter.ParseCapabilities("Drukarka_HP", LaserJetChoices, LaserJetDestination);
        Assert.Equal("A4", capabilities.DefaultMedia!.Id);
        Assert.Equal(595.28, capabilities.DefaultMedia.Size!.Value.Width.ToPoints(), 1);
        Assert.DoesNotContain(capabilities.Media, media => media.Id.StartsWith("Custom.", StringComparison.Ordinal));
        Assert.Equal(283.46, capabilities.Media.Single(media => media.Id == "100x150mm").Size!.Value.Width.ToPoints(), 1);
        Assert.Equal(432, capabilities.Media.Single(media => media.Id == "4x6").Size!.Value.Height.ToPoints(), 1);
        Assert.Equal(515.91, capabilities.Media.Single(media => media.Id == "B5").Size!.Value.Width.ToPoints(), 1); // PPD B5 is JIS.
        Assert.Null(capabilities.Media.Single(media => media.Id == "Oficio").Size);
        Assert.Equal(new[] { "InputSlot=Tray1", "InputSlot=Tray2", "InputSlot=Auto" }, capabilities.PaperSources.Select(source => source.Id));
        // printer-type marks this monochrome duplex printer even though the PPD offers RGB output modes.
        Assert.True(capabilities.SupportsDuplex);
        Assert.False(capabilities.SupportsColor);
    }

    [Fact]
    public void CupsIppEverywhereNamesAndResolutionsParseWithoutPrinterType() {
        PrinterCapabilities capabilities = CupsPdfPrinter.ParseCapabilities("queue",
            "media/Media: *iso_a4_210x297mm na_letter_8.5x11in\nsides/2-Sided: *one-sided two-sided-long-edge\n" +
            "print-color-mode/Color: monochrome *color\nResolution/Output Resolution: 300dpi *600dpi 1200x600dpi bad\nmedia-source/Source: *auto main",
            "printer-info=queue");
        Assert.Equal("iso_a4_210x297mm", capabilities.DefaultMedia!.Id);
        Assert.Equal(612, capabilities.Media[1].Size!.Value.Width.ToPoints(), 1);
        Assert.True(capabilities.SupportsDuplex);
        Assert.True(capabilities.SupportsColor);
        Assert.Equal(new PrinterDpi[] { new(300, 300), new(600, 600), new(1200, 600) }, capabilities.Resolutions);
        Assert.Equal(new[] { "media-source=auto", "media-source=main" }, capabilities.PaperSources.Select(source => source.Id));
    }

    [Fact]
    public void CupsChoicesRejectOptionFragmentsAndUnreportedFeaturesStayUnknown() {
        PrinterCapabilities capabilities = CupsPdfPrinter.ParseCapabilities("queue", "InputSlot/Source: Tray1 Tray1 bad=value /evil", string.Empty);
        Assert.Equal(new[] { "InputSlot=Tray1" }, capabilities.PaperSources.Select(source => source.Id));
        Assert.Empty(capabilities.Media);
        Assert.Null(capabilities.DefaultMedia);
        Assert.Null(capabilities.SupportsDuplex);
        Assert.Null(capabilities.SupportsColor);
    }

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    [InlineData("tray\n-o")]
    public void DeliveryRejectsMalformedPaperSource(string source) {
        var options = new PrintDeliveryOptions { PrinterName = "queue", PaperSourceId = source };
        Assert.Throws<ArgumentException>(() => options.Snapshot());
    }

    [Fact]
    public void WindowsDriverListsBecomeSizedMediaWithTheDriverDefault() {
        PrinterCapabilities capabilities = WindowsPrinterSettings.BuildCapabilities("Office", new WindowsPrinterSettings.DriverCapabilities {
            PaperCodes = [1, 9, 300], PaperSizes = [(2159, 2794), (2100, 2970), (0, 0)], PaperNames = ["Letter", "A4", ""],
            DefaultPaperCode = 9, PaperSources = [new("7", "Auto")], Duplex = 1, ColorDevice = 0, Collate = 1, Copies = 999,
            Resolutions = [(600, 600), (1200, 1200), (-1, -1)]
        });
        Assert.Equal("9", capabilities.DefaultMedia!.Id);
        Assert.Equal(595.28, capabilities.DefaultMedia.Size!.Value.Width.ToPoints(), 1);
        Assert.Equal("300", capabilities.Media[2].Name);
        Assert.Null(capabilities.Media[2].Size);
        Assert.True(capabilities.SupportsDuplex);
        Assert.False(capabilities.SupportsColor);
        Assert.True(capabilities.SupportsCollation);
        Assert.Equal(999, capabilities.MaximumCopies);
        Assert.Equal(2, capabilities.Resolutions.Count);
        Assert.Null(WindowsPrinterSettings.BuildCapabilities("Office", new WindowsPrinterSettings.DriverCapabilities()).SupportsDuplex);
        Assert.Throws<InvalidOperationException>(() => WindowsPrinterSettings.BuildCapabilities("Office",
            new WindowsPrinterSettings.DriverCapabilities { PaperCodes = [1, 9], PaperSizes = [(2159, 2794)], PaperNames = ["Letter", "A4"] }));
    }

    [Fact]
    public void WindowsPaperCodesStayUsableWhenTheDriverOmitsNamesOrSizes() {
        PrinterCapabilities unnamed = WindowsPrinterSettings.BuildCapabilities("Office", new WindowsPrinterSettings.DriverCapabilities {
            PaperCodes = [1, 9], PaperSizes = [(2159, 2794), (2100, 2970)], DefaultPaperCode = 9
        });
        Assert.Equal(["1", "9"], unnamed.Media.Select(media => media.Name));
        Assert.Equal(595.28, unnamed.DefaultMedia!.Size!.Value.Width.ToPoints(), 1);
        PrinterCapabilities unsized = WindowsPrinterSettings.BuildCapabilities("Office", new WindowsPrinterSettings.DriverCapabilities {
            PaperCodes = [1, 9], PaperNames = ["Letter", "A4"]
        });
        Assert.Equal(["Letter", "A4"], unsized.Media.Select(media => media.Name));
        Assert.All(unsized.Media, media => Assert.Null(media.Size));
        Assert.Equal(9, WindowsPrinterSettings.ResolvePaperCode(OfficePageSizes.A4, unsized.Media));
    }

    [Fact]
    public void WindowsPaperCodesPreferTheDriverThenStandardCodesThenCustomSize() {
        IReadOnlyList<PrinterMedia> driver = [new("120", "Vendor A4", OfficePageSizes.A4), new("256", "Custom", OfficePageSizes.A3)];
        Assert.Equal(120, WindowsPrinterSettings.ResolvePaperCode(OfficePageSizes.A4.Landscape(), driver));
        Assert.Equal(8, WindowsPrinterSettings.ResolvePaperCode(OfficePageSizes.A3, driver));
        Assert.Equal(1, WindowsPrinterSettings.ResolvePaperCode(OfficePageSizes.Letter, []));
        Assert.Equal(256, WindowsPrinterSettings.ResolvePaperCode(new OfficePageSize(OfficeLength.Points(250), OfficeLength.Points(400)), []));
    }

    [Fact]
    public void FedPaperPrintersKeepOneOrientationAndTurnSheetsWhileFilePrintersFollowEachSheet() {
        // An HP LaserJet on the IPP class driver printed the portrait sheet of a landscape-portrait-landscape job shrunk onto landscape.
        OfficePageSize landscape = OfficePageSizes.A4.Landscape(), portrait = OfficePageSizes.A4;
        PrintSheet?[] steps = [Sheet(1, landscape), Sheet(2, portrait), null, Sheet(3, landscape), Sheet(4, OfficePageSizes.Letter)];

        var printer = WindowsPrinterSettings.DeviceLayout(steps, turnSheets: true, landscapeTurn: 90);
        Assert.Equal([landscape, landscape, landscape, landscape, OfficePageSizes.Letter], printer.Select(step => step.Device));
        Assert.Equal([0, 3, 0, 0, 0], printer.Select(step => step.QuarterTurns)); // Portrait turns clockwise, the driver then turns it upright.
        Assert.Equal(1, WindowsPrinterSettings.DeviceLayout(steps, turnSheets: true, landscapeTurn: 270)[1].QuarterTurns);
        Assert.Equal(1, WindowsPrinterSettings.DeviceLayout([Sheet(1, portrait), Sheet(2, landscape)], turnSheets: true, landscapeTurn: 90)[1].QuarterTurns);

        var file = WindowsPrinterSettings.DeviceLayout(steps, turnSheets: false, landscapeTurn: 0);
        Assert.Equal([landscape, portrait, portrait, landscape, OfficePageSizes.Letter], file.Select(step => step.Device));
        Assert.All(file, step => Assert.Equal(0, step.QuarterTurns));

        static PrintSheet Sheet(int number, OfficePageSize paper) => new(number, paper, []);
    }

    [Fact]
    public void DevModeCompositionWritesDriverCopiesCustomPaperSourceAndDuplex() {
        byte[] mode = DriverDefaults(fields: WindowsPrinterSettings.FieldPaperLength | 0x40000);
        var paper = new OfficePageSize(OfficeLength.Points(400), OfficeLength.Points(250));
        var request = new WindowsPrinterSettings.DevModeRequest(paper, WindowsPrinterSettings.CustomPaperCode, PrintDuplex.LongEdge, "260", 3);
        WindowsPrinterSettings.ComposeDevMode(mode, request);
        Assert.Equal(2, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModeOrientation));
        Assert.Equal(256, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModePaperSize));
        Assert.Equal(1411, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModePaperLength)); // 400 pt in tenths of a millimetre.
        Assert.Equal(882, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModePaperWidth));
        Assert.Equal(3, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModeCopies));
        Assert.Equal(1, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModeCollate));
        Assert.Equal(260, BitConverter.ToUInt16(mode, WindowsPrinterSettings.DevModeDefaultSource));
        Assert.Equal(2, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModeDuplex));
        int fields = BitConverter.ToInt32(mode, WindowsPrinterSettings.DevModeFields);
        Assert.Equal(0x40000, fields & 0x40000); // Unrelated driver fields survive.
        foreach (int field in new[] { WindowsPrinterSettings.FieldCopies, WindowsPrinterSettings.FieldCollate, WindowsPrinterSettings.FieldDefaultSource,
            WindowsPrinterSettings.FieldDuplex, WindowsPrinterSettings.FieldPaperLength, WindowsPrinterSettings.FieldPaperWidth })
            Assert.Equal(field, fields & field);
        Assert.Null(WindowsPrinterSettings.FindRejectedSetting(mode, request));
        Assert.Equal(0xEE, mode[^1]); // Driver-private trailing data is preserved.

        var standard = new WindowsPrinterSettings.DevModeRequest(OfficePageSizes.A4, 9, PrintDuplex.PrinterDefault, null, 1);
        WindowsPrinterSettings.ComposeDevMode(mode, standard);
        Assert.Equal(0, BitConverter.ToInt32(mode, WindowsPrinterSettings.DevModeFields) & (WindowsPrinterSettings.FieldPaperLength | WindowsPrinterSettings.FieldPaperWidth));
        Assert.Equal(1, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModeCopies));
    }

    [Fact]
    public void DevModeVerificationNamesTheSettingTheDriverChanged() {
        byte[] mode = DriverDefaults(fields: 0);
        var request = new WindowsPrinterSettings.DevModeRequest(OfficePageSizes.A4, 9, PrintDuplex.ShortEdge, "7", 2);
        WindowsPrinterSettings.ComposeDevMode(mode, request);
        byte[] copies = (byte[])mode.Clone();
        copies[WindowsPrinterSettings.DevModeCopies] = 1;
        Assert.Equal(PrintSettingKind.Copies, WindowsPrinterSettings.FindRejectedSetting(copies, request));
        byte[] collate = (byte[])mode.Clone();
        collate[WindowsPrinterSettings.DevModeCollate] = 0;
        Assert.Equal(PrintSettingKind.Copies, WindowsPrinterSettings.FindRejectedSetting(collate, request));
        byte[] duplex = (byte[])mode.Clone();
        duplex[WindowsPrinterSettings.DevModeDuplex] = 1;
        Assert.Equal(PrintSettingKind.Duplex, WindowsPrinterSettings.FindRejectedSetting(duplex, request));
        byte[] source = (byte[])mode.Clone();
        source[WindowsPrinterSettings.DevModeDefaultSource] = 8;
        Assert.Equal(PrintSettingKind.PaperSource, WindowsPrinterSettings.FindRejectedSetting(source, request));
        Assert.Equal(PrintSettingKind.Copies, WindowsPrinterSettings.FindRejectedSetting(WithoutField(mode, WindowsPrinterSettings.FieldCopies), request));
        Assert.Equal(PrintSettingKind.Duplex, WindowsPrinterSettings.FindRejectedSetting(WithoutField(mode, WindowsPrinterSettings.FieldDuplex), request));
        Assert.Throws<InvalidOperationException>(() => WindowsPrinterSettings.ComposeDevMode(new byte[100], request));
    }

    [Fact]
    public void GdiFailuresNameTheCallAndReportOnlyARealWin32Error() {
        Exception silent = WindowsPrinterSettings.GdiFailure("StartPage", 0);
        Assert.IsType<InvalidOperationException>(silent);
        Assert.Contains("StartPage", silent.Message);
        var accessDenied = Assert.IsType<System.ComponentModel.Win32Exception>(WindowsPrinterSettings.GdiFailure("StartDoc", 5));
        Assert.Equal(5, accessDenied.NativeErrorCode);
        Assert.Contains("StartDoc", accessDenied.Message);
    }

    [Theory]
    [InlineData(3, true, 999, true, 3)]
    [InlineData(3, true, 2, true, 1)]
    [InlineData(3, false, 999, true, 1)]
    [InlineData(3, true, 999, false, 1)]
    [InlineData(1, true, 999, true, 1)]
    public void DriverCopiesRequireCollationCapacityAndOnePaper(int requested, bool collates, int maximum, bool singlePaper, short expected) {
        var capabilities = new PrinterCapabilities { PrinterName = "Office", SupportsCollation = collates, MaximumCopies = maximum };
        Assert.Equal(expected, WindowsPrinterSettings.DriverCopies(requested, capabilities, singlePaper));
    }

    /// <summary>A merged DEVMODE whose driver kept the value but cleared the setting's dmFields flag.</summary>
    private static byte[] WithoutField(byte[] mode, int field) {
        byte[] copy = (byte[])mode.Clone();
        BitConverter.GetBytes(BitConverter.ToInt32(copy, WindowsPrinterSettings.DevModeFields) & ~field).CopyTo(copy, WindowsPrinterSettings.DevModeFields);
        return copy;
    }

    [Fact]
    public void DevModeCarriesPrintQualityAndMediaTypeAndNamesThemWhenTheDriverDropsThem() {
        byte[] mode = DriverDefaults(fields: 0);
        var request = new WindowsPrinterSettings.DevModeRequest(OfficePageSizes.A4, 9, PrintDuplex.PrinterDefault, null, 1, PrintQuality.Draft, "258");
        WindowsPrinterSettings.ComposeDevMode(mode, request);

        Assert.Equal(-1, BitConverter.ToInt16(mode, WindowsPrinterSettings.DevModePrintQuality)); // DMRES_DRAFT
        Assert.Equal(258, BitConverter.ToInt32(mode, WindowsPrinterSettings.DevModeMediaType));
        Assert.Null(WindowsPrinterSettings.FindRejectedSetting(mode, request));
        Assert.Equal(PrintSettingKind.Quality, WindowsPrinterSettings.FindRejectedSetting(WithoutField(mode, WindowsPrinterSettings.FieldPrintQuality), request));
        Assert.Equal(PrintSettingKind.MediaType, WindowsPrinterSettings.FindRejectedSetting(WithoutField(mode, WindowsPrinterSettings.FieldMediaType), request));

        // A driver whose DEVMODE ends before dmMediaType cannot take a media type.
        byte[] small = new byte[156];
        BitConverter.GetBytes((ushort)156).CopyTo(small, WindowsPrinterSettings.DevModeSize);
        Assert.Throws<NotSupportedException>(() => WindowsPrinterSettings.ComposeDevMode(small, request));
    }

    [Fact]
    public void WindowsJobsLeaveOutWhatTheDriverDoesNotListAndReportIt() {
        PrinterCapabilities capabilities = WindowsPrinterSettings.BuildCapabilities("Office", new WindowsPrinterSettings.DriverCapabilities {
            PaperCodes = [9], PaperSizes = [(2100, 2970)], PaperNames = ["A4"], PaperSources = [new("7", "Auto")], Duplex = 0,
            MediaTypes = [new PrinterMediaType("1", "Plain"), new PrinterMediaType("258", "Glossy")],
            MinimumExtent = (762, 1270), MaximumExtent = (2159, 3556)
        });
        Assert.Equal(new[] { "1", "258" }, capabilities.MediaTypes.Select(type => type.Id));
        Assert.False(Assert.Single(capabilities.CustomMediaRanges).IsRoll);
        PrintPlan a4 = Sheet(OfficePageSizes.A4);

        Assert.Equal(0, WindowsJobSettings.Resolve(new PrintDeliveryOptions { MediaTypeId = "258", PaperSourceId = "7" }, capabilities, a4).Ignored.Count);
        Assert.Equal(0, WindowsJobSettings.Resolve(new PrintDeliveryOptions(), capabilities, Sheet(new OfficePageSize(OfficeLength.Points(288), OfficeLength.Points(432)))).Ignored.Count);
        // A simplex printer prints single-sided whether or not it is asked to.
        Assert.Equal(0, WindowsJobSettings.Resolve(new PrintDeliveryOptions { Duplex = PrintDuplex.SingleSided }, capabilities, a4).Ignored.Count);
        WindowsJobSettings left = WindowsJobSettings.Resolve(new PrintDeliveryOptions {
            MediaTypeId = "3", PaperSourceId = "8", Duplex = PrintDuplex.LongEdge, Borderless = true, Finishings = { PrintFinishing.Staple }
        }, capabilities, a4);
        Assert.Equal(new[] { PrintSettingKind.Duplex, PrintSettingKind.PaperSource, PrintSettingKind.MediaType, PrintSettingKind.Borderless, PrintSettingKind.Finishing },
            left.Ignored.ToList().Select(setting => setting.Kind).OrderBy(kind => kind));
        Assert.Equal((null, null, PrintDuplex.PrinterDefault, false, 0), (left.MediaTypeId, left.PaperSourceId, left.Duplex, left.Borderless, left.Finishings.Count));
        Assert.Equal(PrinterFailureReason.UnsupportedSettings, Assert.Throws<PrinterException>(() =>
            WindowsJobSettings.Resolve(new PrintDeliveryOptions { MediaTypeId = "3", RequireExactSettings = true }, capabilities, a4).Ignored.ThrowIfExactRequired()).Reason);

        // A sheet with no paper code that is larger than the 8.5 x 14 inch custom range prints on the driver's own paper.
        PrintPlan large = Sheet(new OfficePageSize(OfficeLength.Points(700), OfficeLength.Points(1100)));
        WindowsJobSettings fitted = WindowsJobSettings.Resolve(new PrintDeliveryOptions(), capabilities, large);
        Assert.Equal(PrintSettingKind.Paper, Assert.Single(fitted.Ignored.ToList()).Kind);
        Assert.Equal(WindowsPrinterSettings.DriverPaperCode, fitted.Request(large.Sheets[0].PaperSize, 1, capabilities, false).PaperCode);
        // A4 has a standard paper code, but a driver that lists only Letter and a custom range narrower than A4 does not offer it.
        PrinterCapabilities letter = WindowsPrinterSettings.BuildCapabilities("Office", new WindowsPrinterSettings.DriverCapabilities {
            PaperCodes = [1], PaperSizes = [(2159, 2794)], PaperNames = ["Letter"], MinimumExtent = (762, 1270), MaximumExtent = (2000, 3556)
        });
        Assert.Equal(0, WindowsJobSettings.Resolve(new PrintDeliveryOptions(), letter, Sheet(OfficePageSizes.Letter)).Ignored.Count);
        Assert.True(WindowsJobSettings.Resolve(new PrintDeliveryOptions(), letter, a4).IgnoresPaper(OfficePageSizes.A4));

        static PrintPlan Sheet(OfficePageSize paper) => new(1, [1], [new PrintSheet(1, paper, [])]);
    }

    [Fact]
    public void SheetsOnOtherPaperAreCenteredAtTheirOwnSizeAndReducedOnlyToFit() {
        // Letter paper at 100 dpi is 850 x 1100 pixels.
        Assert.Equal((0, 0, 850, 1100), WindowsPrinterSettings.PlaceSheet(OfficePageSizes.A4, ownPaper: true, 850, 1100, 100, 100));
        Assert.Equal((225, 250, 400, 600), WindowsPrinterSettings.PlaceSheet(new OfficePageSize(OfficeLength.Points(288), OfficeLength.Points(432)), false, 850, 1100, 100, 100));
        Assert.Equal((0, 125, 850, 850), WindowsPrinterSettings.PlaceSheet(new OfficePageSize(OfficeLength.Points(1224), OfficeLength.Points(1224)), false, 850, 1100, 100, 100));
    }

    [Theory]
    [InlineData(0u, 0u, PrinterState.Idle, "", true)]
    [InlineData(0x400u, 0u, PrinterState.Processing, "", true)]
    [InlineData(0x10u | 0x20000u, 0u, PrinterState.Stopped, "media-empty,toner-low", true)]
    [InlineData(0x1u, 0u, PrinterState.Stopped, "paused", true)]
    [InlineData(0u, 0x400u, PrinterState.Stopped, "offline", true)]
    [InlineData(0x4u, 0u, PrinterState.Stopped, "deactivated", false)]
    public void WindowsSpoolerStatusMapsToIppPrinterStateReasons(uint status, uint attributes, PrinterState state, string reasons, bool accepting) {
        (PrinterState mappedState, IReadOnlyList<string> mappedReasons, bool mappedAccepting) = WindowsPrinterStatus.Map(status, attributes);
        Assert.Equal((state, reasons, accepting), (mappedState, string.Join(",", mappedReasons), mappedAccepting));
    }

    private static byte[] DriverDefaults(int fields) {
        byte[] mode = new byte[220 + 16];
        BitConverter.GetBytes((ushort)220).CopyTo(mode, WindowsPrinterSettings.DevModeSize);
        BitConverter.GetBytes(fields).CopyTo(mode, WindowsPrinterSettings.DevModeFields);
        for (int index = 220; index < mode.Length; index++) mode[index] = 0xEE;
        return mode;
    }
}
