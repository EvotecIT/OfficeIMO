using OfficeIMO.Core.Internal;
using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

/// <summary>Only source syntax whose absence would change the document counts as loss; what Word writes into every file doesn't.</summary>
public sealed class RtfSourceLossTests {
    private const string Boilerplate = "<b:Sources xmlns:b=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\" SelectedStyle=\"\"/>";

    // The parts Word puts into an ordinary file, reduced to one of each.
    private const string Plain = @"{\rtf1\adeflang1025\ansi\ansicpg1252\uc1\adeff1\deff0\deflang1033"
        + @"{\fonttbl{\f0\fbidi \froman\fcharset0\fprq2 Times New Roman;}{\f1\fbidi \fswiss\fcharset0\fprq2 Arial;}}"
        + @"{\colortbl;\red0\green0\blue0;\caccentone\ctint255\cshade191\red47\green84\blue150;}"
        + @"{\*\defchp \fs22 }{\*\defpap \ql \li0\ri0\sa160 }"
        + @"{\stylesheet{\ql \li0\ri0\sa160\widctlpar\wrapdefault\aspalpha\aspnum\faauto\adjustright\rin0\lin0\itap0 \rtlch\fcs1 \af1\afs24\alang1025 \ltrch\fcs0 \f0\fs22\expnd0\expndtw0\lang1033\langfe1033\kerning0\cgrid\langnp1033\langfenp1033 \snext0 Normal;}}"
        + @"{\*\rsidtbl \rsid1}{\*\latentstyles\lsdstimax376{\lsdlockedexcept \lsdqformat1 Normal;}}{\*\wgrffmtfilter 2450}"
        + @"{\*\themedata 504b0304}{\*\pnseclvl1\pnucrm\pnstart1{\pntxta .}}{\*\ftnsep \pard\plain \chftnsep \par}"
        + @"\pard\plain \ltrpar\ql \li0\ri0\sa160 \rtlch\fcs1 \af1\afs24\alang1025 \ltrch\fcs0 \f0\fs22\lang1033 {\rtlch\fcs1 \af1 \ltrch\fcs0 \insrsid1 Plain text\par}"
        + @"{\*\datastore STORE}}";

    private static string Store(string item) => Convert.ToHexString(new byte[] { 1, 5, 0, 0 }.Concat(OfficeCompoundFileWriter.Write(new[] {
        new OfficeCompoundStream("MsoDataStore/Item1/Item", System.Text.Encoding.UTF8.GetBytes(item)),
        new OfficeCompoundStream("MsoDataStore/Item1/Properties", new byte[] { 60, 47, 62 })
    })).ToArray());

    private static RtfConversionReport EditAndSave(string rtf, string item = Boilerplate) {
        RtfDocument document = RtfDocument.Parse(rtf.Replace("STORE", Store(item), StringComparison.Ordinal)).Document;
        document.AddParagraph("Added");
        return document.ToRtf().Report;
    }

    [Fact]
    public void AnOrdinaryWordFileIsEditedWithoutLoss() {
        RtfConversionReport report = EditAndSave(Plain);

        Assert.False(report.HasLoss, string.Join(Environment.NewLine, report.Diagnostics.Where(item => item.LossKind != OfficeConversionLossKind.None).Select(item => item.Message)));
        // What was left out is still named.
        foreach (string name in new[] { "latentstyles", "themedata", "datastore", "defchp", "defpap", "pnseclvl", "ftnsep", "af", "lang" })
            Assert.Contains(report.NativeDiagnostics, item => item.Feature == name && item.Severity == RtfConversionSeverity.Information);
    }

    [Theory]
    [InlineData("kerning", @"\kerning0", @"\kerning28")]
    [InlineData("scaps", @"\expnd0", @"\scaps")]
    [InlineData("lin", @"\lin0", @"\lin720")]
    [InlineData("rtlch", @"\langfenp1033 \snext0", @"\langfenp1033 \rtlch \snext0")]
    [InlineData("defpap", @"\li0\ri0\sa160 }{\stylesheet", @"\li0\ri0\sa240 }{\stylesheet")]
    [InlineData("themedata", @"\red47\green84\blue150;", ";")]
    [InlineData("ftnsep", @"\chftnsep ", @"\chftnsep Continued")]
    [InlineData("pnseclvl", @"\insrsid1 Plain", @"\insrsid1 {\pn \pnlvl1}Plain")]
    // The Arabic letter makes the separate font of complex scripts matter, in the style and in the text.
    [InlineData("af", "Plain text", @"\u1575?")]
    [InlineData("background", @"{\*\wgrffmtfilter 2450}", @"{\*\background{\shp}}")]
    public void WhatWouldChangeTheDocumentIsLoss(string feature, string original, string changed) {
        Assert.Contains(original, Plain, StringComparison.Ordinal);

        RtfConversionReport report = EditAndSave(Plain.Replace(original, changed, StringComparison.Ordinal));

        Assert.True(report.HasLoss);
        Assert.Contains(report.NativeDiagnostics, item => item.Feature == feature && item.Action == RtfConversionAction.Omitted);
        Assert.Equal(feature == "af", report.NativeDiagnostics.Any(item => item.Code == "RtfNormalizationComplexScriptFormattingOmitted"));
    }

    [Fact]
    public void CustomXmlInTheDataStoreIsLoss() =>
        Assert.Contains(EditAndSave(Plain, "<invoice xmlns=\"urn:example\"><total>12</total></invoice>").NativeDiagnostics,
            item => item.Feature == "datastore" && item.Action == RtfConversionAction.Omitted);
}
