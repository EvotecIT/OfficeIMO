using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public sealed class RtfNormalizationReportTests {
    [Fact]
    public void Source_Omissions_Remain_Observable_After_Appending_The_Read_Model() {
        RtfDocument source = RtfDocument.Parse(@"{\rtf1\ansi{\*\vendorpayload Hidden}Visible\par}");
        RtfDocument destination = RtfDocument.Create();
        RtfDocumentMergeResult merged = destination.AppendDocument(source);
        Assert.Contains(merged.Report.NativeDiagnostics, item => item.Feature == "vendorpayload" && item.Action == RtfConversionAction.Omitted);
        Assert.Contains(destination.ToRtfResult().Report.NativeDiagnostics, item => item.Feature == "vendorpayload" && item.Action == RtfConversionAction.Omitted);
        Assert.Equal("Visible", destination.Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void Normalization_Reports_Read_Policy_Blocks_And_Invalidated_Alternate_Html() {
        RtfDocument blocked = RtfDocument.Parse(@"{\rtf1\ansi{\*\filetbl{\file\fid0 path}}Visible\par}", RtfLoadOptions.UntrustedDefaults);
        Assert.Contains(blocked.ToRtfResult().Report.NativeDiagnostics, item => item.Code == "RTF106" && item.Action == RtfConversionAction.Blocked);
        RtfDocument html = RtfDocument.Parse(@"{\rtf1\ansi\fromhtml1{\*\htmltag <p>Original HTML</p>}\htmlrtf1 Original fallback\par}");
        Assert.DoesNotContain(html.ToRtfResult().Report.Diagnostics, item => item.Code == "RtfNormalizationHtmlOmitted");
        html.Paragraphs[0].Runs[0].Text = "Edited";
        Assert.Contains(html.ToRtfResult().Report.NativeDiagnostics, item => item.Code == "RtfNormalizationHtmlOmitted" && item.Action == RtfConversionAction.Omitted);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Normalization_Reports_Unbound_Source_Content_Even_When_Read_Warnings_Are_Disabled(bool warn) {
        const string source = @"{\rtf1\ansi{\*\vendorpayload Secret metadata}\pard Visible\par}";
        RtfDocument read = RtfDocument.Parse(source, new RtfLoadOptions { WarnOnUnsupportedDestinations = warn });
        Assert.Equal(source, read.ToRtf(new RtfSaveOptions { PreserveSource = true }));
        RtfConversionResult<string> output = read.ToRtfResult();
        Assert.Contains(output.Report.NativeDiagnostics, diagnostic => diagnostic.Feature == "vendorpayload" && diagnostic.Action == RtfConversionAction.Omitted);
        Assert.Throws<RtfConversionLossException>(() => output.ThrowIfLoss());
        Assert.Equal("Visible", RtfDocument.Parse(output.Value).Paragraphs[0].ToPlainText());
        Assert.DoesNotContain("vendorpayload", output.Value, StringComparison.Ordinal);
        RtfConversionResult<string> cloned = read.Clone().ToRtfResult();
        Assert.Equal(output.Report.Diagnostics.Select(item => item.Code), cloned.Report.Diagnostics.Select(item => item.Code));
    }

    [Fact]
    public void Fresh_Semantic_Documents_Have_Independent_Loss_Free_Normalization_Reports() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("First");
        var first = document.ToRtfResult();
        first.ThrowIfLoss();
        first.Report.Add(OfficeDiagnosticSeverity.Warning, "Caller", "Caller loss", RtfConversionAction.Omitted);
        var second = document.ToRtfResult();
        second.ThrowIfLoss();
        Assert.False(second.HasLoss);
        Assert.Equal("First", RtfDocument.Parse(second.Value).Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void Save_Applies_Loss_Conflict_And_Output_Limit_Before_Writing() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1{\*\vendordata Private}Visible\par}");
        string path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".rtf");
        try {
            System.IO.File.WriteAllText(path, "original");

            Assert.Throws<RtfConversionLossException>(() => document.Save(path, new RtfSaveOptions { LossPolicy = OfficeLossPolicy.Fail }));
            Assert.ThrowsAny<System.IO.IOException>(() => document.Save(path, new RtfSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
            Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(path, new RtfSaveOptions { MaxOutputBytes = 10 })).LimitName);

            Assert.Equal("original", System.IO.File.ReadAllText(path));
        } finally {
            System.IO.File.Delete(path);
        }
    }

    [Fact]
    public void Removed_Control_Characters_Are_Reported_And_Storable_Ones_Kept() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi A\u0?B\u133?C\par}");
        Assert.Equal("AB\u0085C", document.Paragraphs[0].ToPlainText());
        Assert.Throws<RtfConversionLossException>(() => document.ToRtfResult().ThrowIfLoss());
    }
}
