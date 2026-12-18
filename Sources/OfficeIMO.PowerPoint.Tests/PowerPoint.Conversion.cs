using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using System.Security.Cryptography;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointConversionTests {
    [Fact]
    public void Convert_PptxToPptAndBack_UsesUnifiedCompatibilityReport() {
        using var files = new ConversionFiles();
        string pptx = files.Path("source.pptx");
        string ppt = files.Path("converted.ppt");
        string roundTrip = files.Path("roundtrip.pptx");
        CreateTextPresentation(pptx);

        PowerPointDocumentConversionResult toPpt = PowerPointDocument.Convert(pptx, ppt);

        toPpt.ThrowIfLoss();
        Assert.Equal(ppt, toPpt.Value);
        Assert.Equal("PowerPoint.Pptx", toPpt.Report.SourceFormatDescriptor.Id);
        Assert.Equal("PowerPoint.Ppt", toPpt.Report.DestinationFormatDescriptor.Id);
        Assert.True(toPpt.Report.Compatibility.IsStrictlyCompatible);

        PowerPointDocumentConversionResult toPptx = PowerPointDocument.Convert(ppt, roundTrip);

        toPptx.ThrowIfLoss();
        Assert.Equal(roundTrip, toPptx.Value);
        using PowerPointDocument reopened = PowerPointDocument.Load(roundTrip);
        Assert.Contains(reopened.Slides[0].TextBoxes,
            textBox => textBox.Text.Contains("Conversion contract", StringComparison.Ordinal));
    }

    [Fact]
    public void Convert_AllowsModernDocumentKindChangeDespiteSharedBroadFormat() {
        using var files = new ConversionFiles();
        string pptx = files.Path("source.pptx");
        string potx = files.Path("template.potx");
        CreateTextPresentation(pptx);

        PowerPointDocumentConversionResult result = PowerPointDocument.Convert(pptx, potx);

        Assert.Equal(PowerPointFileFormat.Pptx, result.Report.SourceFormat);
        Assert.Equal(PowerPointFileFormat.Pptx, result.Report.DestinationFormat);
        Assert.Equal(OfficeDocumentKind.Document, result.Report.SourceFormatDescriptor.DocumentKind);
        Assert.Equal(OfficeDocumentKind.Template, result.Report.DestinationFormatDescriptor.DocumentKind);
        Assert.True(File.Exists(potx));
        using PowerPointDocument reopened = PowerPointDocument.Load(potx);
        Assert.Equal("PowerPoint.Potx", reopened.SourceFormatDescriptor.Id);
    }

    [Fact]
    public void Convert_PreferVisualReportsChartRasterization() {
        using var files = new ConversionFiles();
        string source = files.Path("chart.pptx");
        string destination = files.Path("chart.ppt");
        using (PowerPointDocument presentation = PowerPointDocument.Create(source)) {
            presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddChart();
            presentation.Save();
        }

        PowerPointDocumentConversionException blocked = Assert.Throws<PowerPointDocumentConversionException>(() =>
            PowerPointDocument.Convert(source, destination));
        Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
        Assert.Contains(blocked.Result.Report.Compatibility.Findings,
            finding => finding.State == OfficeCompatibilityState.Blocked
                && finding.Code == "ppt-write-chart-converted");

        PowerPointDocumentConversionResult converted = PowerPointDocument.Convert(
            source,
            destination,
            new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.PreferVisual
            });

        Assert.Contains(converted.Report.Compatibility.Findings,
            finding => finding.State == OfficeCompatibilityState.Rasterized
                && finding.Code == "ppt-write-chart-converted"
                && (finding.Impact & OfficeCompatibilityImpacts.Editability) != 0);
        Assert.True(converted.HasLoss);
        using PowerPointDocument reopened = PowerPointDocument.Load(destination);
        Assert.Empty(reopened.Slides[0].Charts);
        Assert.Single(reopened.Slides[0].Images);
    }

    [Fact]
    public void Convert_PreferEditableBlocksStaticChartFallback() {
        using var files = new ConversionFiles();
        string source = files.Path("chart.pptx");
        string destination = files.Path("chart.ppt");
        using (PowerPointDocument presentation = PowerPointDocument.Create(source)) {
            presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddChart();
            presentation.Save();
        }

        PowerPointDocumentConversionException exception = Assert.Throws<PowerPointDocumentConversionException>(() =>
            PowerPointDocument.Convert(
                source,
                destination,
                new PowerPointDocumentConversionOptions {
                    CompatibilityMode = OfficeCompatibilityMode.PreferEditable
                }));

        Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, exception.Reason);
        Assert.Contains(exception.Result.Report.Compatibility.Findings,
            finding => finding.Code == "ppt-write-chart-converted"
                && finding.State == OfficeCompatibilityState.Blocked);
        Assert.False(File.Exists(destination));
    }

    [Fact]
    public void Convert_EditableAndVisualModesBlockGenericUnmappedContent() {
        using var files = new ConversionFiles();
        string source = files.Path("custom-xml.pptx");
        CreateTextPresentation(source);
        using (PresentationDocument package = PresentationDocument.Open(source, true)) {
            CustomXmlPart customXml = package.PresentationPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
            using var data = new MemoryStream(Encoding.UTF8.GetBytes("<compatibility>unmapped</compatibility>"));
            customXml.FeedData(data);
        }

        foreach (OfficeCompatibilityMode mode in new[] {
                     OfficeCompatibilityMode.PreferEditable,
                     OfficeCompatibilityMode.PreferVisual
                 }) {
            string destination = files.Path("custom-xml-" + mode + ".ppt");
            var options = new PowerPointDocumentConversionOptions { CompatibilityMode = mode };

            PowerPointDocumentConversionReport analysis = PowerPointDocument.AnalyzeConversion(
                source,
                destination,
                options);

            Assert.Contains(analysis.Compatibility.Findings,
                finding => finding.Code == "ppt-write-custom-xml"
                    && finding.State == OfficeCompatibilityState.Blocked
                    && finding.RepresentsLoss);
            PowerPointDocumentConversionException blocked = Assert.Throws<PowerPointDocumentConversionException>(() =>
                PowerPointDocument.Convert(source, destination, options));
            Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
            Assert.False(File.Exists(destination));
        }
    }

    [Fact]
    public void Convert_PreservationOnlyRetainsSourceInLegacyCarrier() {
        using var files = new ConversionFiles();
        string source = files.Path("chart.pptx");
        string destination = files.Path("chart.ppt");
        using (PowerPointDocument presentation = PowerPointDocument.Create(source)) {
            presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddChart();
            presentation.Save();
        }
        byte[] sourceBytes = File.ReadAllBytes(source);

        PowerPointDocumentConversionResult result = PowerPointDocument.Convert(
            source,
            destination,
            new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.PreservationOnly
            });

        Assert.Contains(result.Report.Compatibility.Findings,
            finding => finding.Code == "ppt-write-chart-converted"
                && finding.State == OfficeCompatibilityState.Rasterized);
        Assert.Contains(result.Report.Compatibility.Findings,
            finding => finding.Code == "power-point-source-carrier-embedded"
                && finding.State == OfficeCompatibilityState.EmbeddedSource);
        using PowerPointDocument reopened = PowerPointDocument.Load(destination);
        Assert.Empty(reopened.Slides[0].Charts);
        Assert.Single(reopened.Slides[0].Images);
        Assert.True(reopened.TryGetCompatibilitySourcePayload(out OfficeCompatibilitySourcePayload? payload, out string? error), error);
        Assert.NotNull(payload);
        Assert.Equal("PowerPoint.Pptx", payload!.FormatId);
        Assert.Equal(OfficeCompatibilityMode.PreservationOnly, payload.Mode);
        Assert.Equal(sourceBytes, payload.ToBytes());
    }

    [Fact]
    public void Convert_LegacyToModernPreservationOnlyRetainsImmediateSource() {
        using var files = new ConversionFiles();
        string source = files.Path("source.pptx");
        string legacy = files.Path("source.ppt");
        string destination = files.Path("restored.pptx");
        CreateTextPresentation(source);
        PowerPointDocument.Convert(source, legacy).Report.ThrowIfLoss();
        byte[] legacyBytes = File.ReadAllBytes(legacy);

        PowerPointDocumentConversionResult result = PowerPointDocument.Convert(
            legacy,
            destination,
            new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.PreservationOnly
            });

        Assert.Contains(result.Report.Compatibility.Findings,
            finding => finding.Code == "power-point-source-carrier-embedded"
                && finding.State == OfficeCompatibilityState.EmbeddedSource);
        using PowerPointDocument reopened = PowerPointDocument.Load(destination);
        Assert.True(reopened.TryGetCompatibilitySourcePayload(out OfficeCompatibilitySourcePayload? payload, out string? error), error);
        Assert.NotNull(payload);
        Assert.Equal("PowerPoint.Ppt", payload!.FormatId);
        Assert.Equal(legacyBytes, payload.ToBytes());
    }

    [Fact]
    public void Convert_ClassifiedLegacyAddInDestination_IsExplicitlyBlocked() {
        using var files = new ConversionFiles();
        string source = files.Path("source.pptx");
        string destination = files.Path("add-in.ppa");
        CreateTextPresentation(source);

        PowerPointDocumentConversionException exception = Assert.Throws<PowerPointDocumentConversionException>(() =>
            PowerPointDocument.Convert(source, destination));

        Assert.Equal(OfficeConversionFailureReason.DestinationFeatureUnsupported, exception.Reason);
        Assert.True(exception.Result.Report.HasLoss);
        Assert.Contains(exception.Result.Report.Diagnostics,
            diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        Assert.Contains(exception.Result.Report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "power-point-legacy-destination-not-writable"
                && diagnostic.CompatibilityState == OfficeCompatibilityState.Blocked);
        Assert.False(File.Exists(destination));
    }

    [Fact]
    public void AnalyzeConversion_ReportsVisualFallbackWithoutCreatingOutput() {
        using var files = new ConversionFiles();
        string source = files.Path("chart.pptx");
        string destination = files.Path("chart.ppt");
        using (PowerPointDocument presentation = PowerPointDocument.Create(source)) {
            presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddChart();
            presentation.Save();
        }

        PowerPointDocumentConversionReport report = PowerPointDocument.AnalyzeConversion(
            source,
            destination,
            new PowerPointDocumentConversionOptions { CompatibilityMode = OfficeCompatibilityMode.PreferVisual });

        Assert.Contains(report.Compatibility.Findings,
            finding => finding.State == OfficeCompatibilityState.Rasterized);
        Assert.False(File.Exists(destination));
    }

    [Fact]
    public void Convert_DecryptedLegacySourceReportsPasswordProtectionLoss() {
        using var files = new ConversionFiles();
        const string password = "openpass";
        string source = files.Path("encrypted.ppt");
        string blockedDestination = files.Path("blocked.pptx");
        string allowedDestination = files.Path("allowed.pptx");
        using (PowerPointDocument presentation = PowerPointDocument.Create()) {
            presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Encrypted conversion source");
            File.WriteAllBytes(source, presentation.ToEncryptedBytes(password, PowerPointFileFormat.Ppt));
        }

        var blockedOptions = new PowerPointDocumentConversionOptions {
            LoadOptions = new PowerPointLoadOptions {
                LegacyPptImportOptions = new LegacyPptImportOptions { Password = password }
            }
        };
        PowerPointDocumentConversionReport analysis = PowerPointDocument.AnalyzeConversion(
            source,
            blockedDestination,
            blockedOptions);

        Assert.True(analysis.Compatibility.HasSecurityImpact);
        Assert.Contains(analysis.Compatibility.Findings,
            finding => finding.Code == "ppt-encryption-decrypted"
                && finding.State == OfficeCompatibilityState.Blocked
                && finding.RepresentsLoss);
        PowerPointDocumentConversionException blocked = Assert.Throws<PowerPointDocumentConversionException>(() =>
            PowerPointDocument.Convert(source, blockedDestination, blockedOptions));
        Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
        Assert.False(File.Exists(blockedDestination));

        PowerPointDocumentConversionResult allowed = PowerPointDocument.Convert(
            source,
            allowedDestination,
            new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.BestEffort,
                LoadOptions = new PowerPointLoadOptions {
                    LegacyPptImportOptions = new LegacyPptImportOptions { Password = password }
                }
            });
        Assert.True(allowed.Report.Compatibility.HasSecurityImpact);
        Assert.Contains(allowed.Report.Compatibility.Findings,
            finding => finding.Code == "ppt-encryption-decrypted"
                && finding.State == OfficeCompatibilityState.Dropped
                && finding.RepresentsLoss);
        Assert.True(File.Exists(allowedDestination));
    }

    [Fact]
    public void Convert_SignedModernSourceIsIncludedInAnalysisAndStructuredFailure() {
        using var files = new ConversionFiles();
        string source = files.Path("signed.pptx");
        string blockedDestination = files.Path("blocked.potx");
        string allowedDestination = files.Path("allowed.potx");
        CreateTextPresentation(source);
        AddSyntheticSignature(source);

        PowerPointDocumentConversionReport analysis = PowerPointDocument.AnalyzeConversion(
            source,
            blockedDestination);

        Assert.True(analysis.Compatibility.HasSecurityImpact);
        Assert.Contains(analysis.Compatibility.Findings,
            finding => finding.Code == "power-point-digital-signature-invalidated"
                && finding.State == OfficeCompatibilityState.Blocked
                && finding.RepresentsLoss);
        PowerPointDocumentConversionException blocked = Assert.Throws<PowerPointDocumentConversionException>(() =>
            PowerPointDocument.Convert(source, blockedDestination));
        Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
        Assert.False(File.Exists(blockedDestination));

        PowerPointDocumentConversionResult allowed = PowerPointDocument.Convert(
            source,
            allowedDestination,
            new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.BestEffort,
                SaveOptions = new PowerPointSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures }
            });
        Assert.True(allowed.Report.Compatibility.HasSecurityImpact);
        Assert.Contains(allowed.Report.Compatibility.Findings,
            finding => finding.Code == "power-point-digital-signature-invalidated"
                && finding.State == OfficeCompatibilityState.Dropped
                && finding.RepresentsLoss);
        using PresentationDocument package = PresentationDocument.Open(allowedDestination, false);
        Assert.Null(package.DigitalSignatureOriginPart);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Save_RefusesAnExistingFileBeforeRemovingSignatures(bool copy) {
        using var files = new ConversionFiles();
        string source = files.Path("signed.pptx");
        string existing = files.Path("existing.pptx");
        CreateTextPresentation(source);
        AddSyntheticSignature(source);
        File.WriteAllText(existing, "Another creator's file");
        var options = new PowerPointSaveOptions {
            FileConflict = OfficeFileConflictPolicy.Fail,
            SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
        };
        using PowerPointDocument presentation = PowerPointDocument.Load(source);
        presentation.Slides[0].AddTextBox("Edited");

        Assert.ThrowsAny<IOException>(() => { if (copy) presentation.SaveCopy(existing, options); else presentation.Save(existing, options); });
        await Assert.ThrowsAnyAsync<IOException>(() => copy ? presentation.SaveCopyAsync(existing, options) : presentation.SaveAsync(existing, options));
        Assert.True(presentation.InspectSignatures().HasSignatureMetadata);
        Assert.Equal("Another creator's file", File.ReadAllText(existing));
    }

    private static void CreateTextPresentation(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Create(path);
        presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Conversion contract");
        presentation.Save();
    }

    private static void AddSyntheticSignature(string path) {
        using PresentationDocument document = PresentationDocument.Open(path, true);
        DigitalSignatureOriginPart origin = document.AddDigitalSignatureOriginPart();
        XmlSignaturePart signature = origin.AddNewPart<XmlSignaturePart>();
        using var data = new MemoryStream(Encoding.UTF8.GetBytes(
            "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo/><SignatureValue>AA==</SignatureValue></Signature>"));
        signature.FeedData(data);
    }

    [Fact]
    public void Convert_KeepsCallerSaveSettings() {
        using var files = new ConversionFiles();
        string source = files.Path("plain.pptx");
        string destination = files.Path("protected.ppt");
        using (PowerPointDocument presentation = PowerPointDocument.Create(source)) {
            presentation.AddSlide(PowerPointSlideLayoutType.Blank);
            presentation.Save();
        }

        PowerPointDocument.Convert(source, destination, new PowerPointDocumentConversionOptions {
            SaveOptions = new PowerPointSaveOptions { Password = "convert-pass", LegacyPptEncryptionKeySizeBits = 40 }
        });

        byte[] bytes = File.ReadAllBytes(destination);
        Assert.Throws<OfficePasswordException>(() => LegacyPptDocument.Load(bytes));
        LegacyPptDocument legacy = LegacyPptDocument.Load(bytes, new LegacyPptImportOptions { Password = "convert-pass" });
        Assert.Equal(40, legacy.EncryptionKeySizeBits);
    }

    [Fact]
    public void Convert_RefusesToCarryTheSourceBesideAPassword() {
        using var files = new ConversionFiles();
        string source = files.Path("chart.pptx");
        string destination = files.Path("chart.ppt");
        using (PowerPointDocument presentation = PowerPointDocument.Create(source)) {
            presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddChart();
            presentation.Save();
        }

        PowerPointDocumentConversionException error = Assert.Throws<PowerPointDocumentConversionException>(() =>
            PowerPointDocument.Convert(source, destination, new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.PreservationOnly,
                SaveOptions = new PowerPointSaveOptions { Password = "convert-pass" }
            }));

        Assert.Equal(OfficeConversionFailureReason.DestinationFeatureUnsupported, error.Reason);
        Assert.False(File.Exists(destination));
    }

    private sealed class ConversionFiles : IDisposable {
        private readonly string _directory = System.IO.Path.Combine(
            System.IO.Path.GetTempPath(),
            "OfficeIMO-PowerPoint-Conversion-" + Guid.NewGuid().ToString("N"));

        internal ConversionFiles() => Directory.CreateDirectory(_directory);

        internal string Path(string fileName) => System.IO.Path.Combine(_directory, fileName);

        public void Dispose() {
            try {
                if (Directory.Exists(_directory)) Directory.Delete(_directory, recursive: true);
            } catch {
            }
        }
    }
}
