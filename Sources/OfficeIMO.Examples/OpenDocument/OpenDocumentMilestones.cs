using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;

namespace OfficeIMO.Examples.OpenDocument;

internal static class OpenDocumentMilestones {
    internal static void Example(string folderPath) {
        string output = Path.Combine(folderPath, "OpenDocument");
        Directory.CreateDirectory(output);

        {
            OdtDocument text = OdtDocument.Create();
            text.AddHeading("Native OpenDocument", 1);
            text.AddTrackedParagraphInsertion("This paragraph is tracked.", "OfficeIMO").Accept();
            text.AddParagraph("The same document can be written as packaged ODT or flat FODT XML.");
            OdtSpan formatted = text.AddParagraph().AddRun("Native wavy double underline, double strike, superscript, and uppercase display.");
            formatted.FontFamily = "Aptos";
            formatted.FontSize = OfficeLength.Parse("12pt");
            formatted.Color = OfficeColor.Parse("#7030A0");
            formatted.Bold = true;
            formatted.Italic = true;
            formatted.UnderlineStyle = OdfTextDecorationStyle.Wave;
            formatted.UnderlineType = OdfTextDecorationType.Double;
            formatted.LineThroughStyle = OdfTextDecorationStyle.Solid;
            formatted.LineThroughType = OdfTextDecorationType.Double;
            formatted.Baseline = OfficeTextBaseline.Superscript;
            formatted.TextTransform = OdfTextTransform.Uppercase;
            formatted.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.TitleCase);
            text.Save(Path.Combine(output, "native-text.odt"));
            text.SaveCopy(Path.Combine(output, "native-text.fodt"));
        }

        {
            OdsDocument spreadsheet = OdsDocument.Create();
            OdsSheet data = spreadsheet.AddSheet("Data");
            data.Cell(0, 0).Number(20D);
            data.Cell(1, 0).Number(22D);
            data.Cell(0, 1).Formula = "of:=SUM([.A1:.A2])";
            OdsRecalculationReport calculation = spreadsheet.Recalculate();
            if (calculation.FailedCells != 0) throw new InvalidOperationException("The OpenFormula example did not recalculate.");
            spreadsheet.Save(Path.Combine(output, "native-sheet.ods"));
        }

        {
            OdpDocument presentation = OdpDocument.Create();
            OdpSlide slide = presentation.AddSlide("Animation");
            OdpRectangle panel = slide.AddRectangle(new OfficeRect(OfficeLength.Centimeters(2), OfficeLength.Centimeters(2), OfficeLength.Centimeters(8), OfficeLength.Centimeters(4)));
            slide.AddFadeInAnimation(panel, TimeSpan.FromSeconds(1));
            presentation.Save(Path.Combine(output, "native-slides.odp"));
        }

        using (WordDocument word = WordDocument.Create()) {
            word.AddParagraph("Explicit Word to ODT conversion").Style = WordParagraphStyle.Heading1;
            OfficeConversionReport report = null!;
            using OdtDocument converted = word.ToOdt(new() { OnReport = r => report = r });
            converted.Save(Path.Combine(output, "converted-from-word.odt"));
            File.WriteAllLines(Path.Combine(output, "converted-from-word.mapping.txt"), ((OdfConversionReport)report).Mappings
                .Select(mapping => $"{mapping.Feature}: {mapping.Status} ({mapping.Count})"));
        }
    }
}
