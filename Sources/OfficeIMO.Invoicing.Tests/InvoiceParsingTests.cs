using System.Xml.Linq;

namespace OfficeIMO.Invoicing.Tests;

public class InvoiceParsingTests {
    [Theory]
    [InlineData("#ADU#Contract terms apply", "ADU", "Contract terms apply")]
    [InlineData("Contract #ADU# terms apply", null, "Contract #ADU# terms apply")]
    [InlineData("Contract terms apply", null, "Contract terms apply")]
    public void IndependentUblNotesUseTheEn16931SubjectCodeBinding(string sourceNote, string? code, string text) {
        XDocument source = XDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "KoSIT", "01.01a-INVOICE_ubl.xml"));
        XNamespace cbc = "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2";
        source.Root!.Elements(cbc + "Note").Remove();
        source.Root.Element(cbc + "InvoiceTypeCode")!.AddAfterSelf(new XElement(cbc + "Note", sourceNote));
        byte[] xml = System.Text.Encoding.UTF8.GetBytes(source.ToString());
        InvoiceReadResult read = InvoiceParser.Read(xml);
        Assert.True(read.HasCompleteMapping);
        InvoiceNote note = Assert.Single(read.Invoice.Notes);
        Assert.Equal(code, note.SubjectCode);
        Assert.Equal(text, note.Text);
        XDocument written = XDocument.Parse(System.Text.Encoding.UTF8.GetString(InvoiceTestContracts.Rewrite(read, InvoiceTestContracts.En16931(InvoiceSyntax.Ubl))));
        Assert.Equal(sourceNote, written.Root!.Element(cbc + "Note")!.Value);
        InvoiceConversionResult converted = InvoiceConverter.Convert(xml, InvoiceTestContracts.En16931(InvoiceSyntax.Cii));
        Assert.True(converted.Succeeded);
        InvoiceNote convertedNote = Assert.Single(InvoiceParser.Read(converted.Xml!).Invoice.Notes);
        Assert.Equal(code, convertedNote.SubjectCode);
        Assert.Equal(text, convertedNote.Text);
    }

    [Theory]
    [InlineData(InvoiceSyntax.Cii)]
    [InlineData(InvoiceSyntax.Ubl)]
    public void WrittenInvoicesCanBeEditedAndConvertedWithoutLosingBusinessFields(InvoiceSyntax syntax) {
        Invoice invoice = InvoiceCalculationTests.Example();
        invoice.Notes.Add(new InvoiceNote("Contract terms apply", "ADU"));
        invoice.Period = new InvoicePeriod { Start = invoice.IssueDate, End = invoice.IssueDate.AddDays(10) };
        invoice.Lines[0].Classifications.Add(new InvoiceItemClassification { Value = "123", ListId = "ZZZ", ListVersion = "1" });
        invoice.Lines[0].Attributes.Add(new InvoiceItemAttribute { Name = "Colour", Value = "Blue" });
        invoice.SupportingDocuments.Add(new InvoiceSupportingDocument { Reference = "terms", Description = "Terms", Bytes = new byte[] { 1, 2, 3 }, FileName = "terms.bin", ContentType = "application/octet-stream" });
        byte[] original = InvoiceSerializer.ToBytes(invoice, InvoiceTestContracts.En16931(syntax));
        InvoiceReadResult read = InvoiceParser.Read(original);
        Assert.True(read.HasCompleteMapping, string.Join("\n", read.UnmappedData.Select(d => d.Location + ": " + d.Message)));
        Assert.Equal(invoice.Number, read.Invoice.Number);
        Assert.Equal(invoice.Lines[0].Attributes[0].Value, read.Invoice.Lines[0].Attributes[0].Value);
        Assert.Equal(invoice.SupportingDocuments[0].Bytes, read.Invoice.SupportingDocuments[0].Bytes);
        Assert.Equal(original, read.GetOriginalBytes());
        read.Invoice.Number = "EDITED";
        Assert.Equal("EDITED", InvoiceParser.Read(InvoiceTestContracts.Rewrite(read, InvoiceTestContracts.En16931(syntax))).Invoice.Number);
        Assert.Equal(original, read.GetOriginalBytes());
        var result = InvoiceConverter.Convert(original, InvoiceTestContracts.En16931(syntax == InvoiceSyntax.Cii ? InvoiceSyntax.Ubl : InvoiceSyntax.Cii));
        Assert.True(result.Succeeded, string.Join("\n", result.Diagnostics.Select(d => d.Location + ": " + d.Message)));
        Assert.Equal(read.Invoice.DeclaredTotals!.PayableAmount, InvoiceParser.Read(result.Xml!).Invoice.DeclaredTotals!.PayableAmount);
    }

    [Theory]
    [InlineData("01.01a-INVOICE_ubl.xml", "123456XX", "336.9")]
    [InlineData("01.01a-INVOICE_uncefact.xml", "123456XX", "336.9")]
    public void IndependentInvoicesPreserveDeclaredAmountsAndMapTheirBusinessData(string name, string number, string due) {
        byte[] source = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "KoSIT", name));
        InvoiceReadResult read = InvoiceParser.Read(source);
        Assert.Equal(number, read.Invoice.Number);
        Assert.Equal(decimal.Parse(due, System.Globalization.CultureInfo.InvariantCulture), read.Invoice.DeclaredTotals!.PayableAmount);
        Assert.True(read.HasCompleteMapping, string.Join("\n", read.UnmappedData.Select(d => d.Location + ": " + d.Message)));
        InvoiceModelValidationResult validation = InvoiceModelValidator.Validate(read.Invoice);
        Assert.True(validation.IsValid, string.Join("\n", validation.Diagnostics.Select(d => d.Location + ": " + d.Message)));
        var target = InvoiceTestContracts.XRechnung(read.Declaration.Syntax == InvoiceSyntax.Cii ? InvoiceSyntax.Ubl : InvoiceSyntax.Cii);
        InvoiceConversionResult result = InvoiceConverter.Convert(source, target);
        Assert.True(result.Succeeded, string.Join("\n", result.Diagnostics.Select(d => d.Location + ": " + d.Message)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnknownElementsAndAttributesBlockRewritingAndConversion(bool attribute) {
        byte[] original = InvoiceSerializer.ToBytes(InvoiceCalculationTests.Example(), InvoiceTestContracts.En16931());
        XDocument document = XDocument.Parse(Encoding.UTF8.GetString(original));
        XNamespace extension = "urn:unmapped:test";
        if (attribute) document.Root!.SetAttributeValue(extension + "businessFlag", "important");
        else document.Root!.Add(new XElement(extension + "BusinessData", "important"));
        byte[] source = Encoding.UTF8.GetBytes(document.ToString());
        InvoiceReadResult read = InvoiceParser.Read(source);
        Assert.False(read.HasCompleteMapping);
        Assert.Contains(read.UnmappedData, d => d.Code == "INV-UNMAPPED");
        Assert.Equal(source, read.GetOriginalBytes());
        Assert.Throws<InvalidDataException>(() => InvoiceTestContracts.Rewrite(read, InvoiceTestContracts.En16931()));
        var conversion = InvoiceConverter.Convert(source, InvoiceTestContracts.En16931(InvoiceSyntax.Ubl));
        Assert.False(conversion.Succeeded);
        Assert.Null(conversion.Xml);
    }

    [Fact]
    public void DuplicateAmountsAndInvalidNumbersAreNotSilentlySelectedOrRounded() {
        string source = Encoding.UTF8.GetString(InvoiceSerializer.ToBytes(InvoiceCalculationTests.Example(), InvoiceTestContracts.En16931()));
        Assert.Throws<InvalidDataException>(() => InvoiceParser.Read(Encoding.UTF8.GetBytes(source.Replace("<ram:DuePayableAmount>119.00</ram:DuePayableAmount>",
            "<ram:DuePayableAmount>119.00</ram:DuePayableAmount><ram:DuePayableAmount>0</ram:DuePayableAmount>"))));
        Assert.Throws<InvalidDataException>(() => InvoiceParser.Read(Encoding.UTF8.GetBytes(source.Replace("<ram:ChargeAmount>100</ram:ChargeAmount>", "<ram:ChargeAmount>1e1000</ram:ChargeAmount>"))));
    }
}
