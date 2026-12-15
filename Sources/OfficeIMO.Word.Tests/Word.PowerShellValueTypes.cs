using DocumentFormat.OpenXml.Drawing.Wordprocessing;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Word
    {
        [Fact]
        public void Test_OfficeIMOValueTypesAreClrEnums()
        {
            Type[] publicTypes =
            {
                typeof(WordBreakType),
                typeof(OfficeHeaderFooterKind),
                typeof(WordParagraphAlignment),
                typeof(WordUnderlineStyle),
                typeof(OfficeTextVerticalAlignment),
                typeof(WordDocumentProtectionType),
                typeof(WordTextDirection),
                typeof(WordHorizontalRelativePosition),
                typeof(WordVerticalRelativePosition)
            };
            Assert.All(publicTypes, type => Assert.True(type.IsEnum, $"{type.Name} must remain a CLR enum."));
        }

        [Fact]
        public void Test_OfficeIMOValueTypeMethodsApplyExpectedOpenXmlValues()
        {
            string filePath = Path.Combine(_directoryWithFiles, "PowerShellSafeWordValues.docx");
            using WordDocument document = WordDocument.Create(filePath);
            WordParagraph paragraph = document.AddParagraph("Formatted");
            paragraph.Alignment = OfficeAlignment.Center;
            paragraph.UnderlineStyle(OfficeTextDecorationStyle.Double);
            paragraph.AddBreak(WordBreakType.Page);
            WordSection section = document.Sections[0];
            Assert.NotNull(section.PageSetup.FirstPageHeader);
            Assert.NotNull(section.PageSetup.EvenPageFooter);
            WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
            cell.VerticalAlignment = OfficeTextVerticalAlignment.Bottom;
            cell.TextDirection = WordTextDirection.TopToBottomRightToLeft;
            document.Settings.ProtectionPassword = "TemporaryTestOnly";
            document.Settings.ProtectionType(WordDocumentProtectionType.ReadOnly);
            WordTextBox textBox = document.AddTextBox("Positioned");
            textBox.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Column;
            textBox.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
            Assert.Equal(OfficeAlignment.Center, paragraph.Alignment);
            Assert.Equal(OfficeTextDecorationStyle.Double, paragraph.UnderlineStyle);
            Assert.Contains(paragraph.Xml().Descendants<Break>(), item => item.Type?.Value == BreakValues.Page);
            Assert.Equal(OfficeTextVerticalAlignment.Bottom, cell.VerticalAlignment);
            Assert.Equal(WordTextDirection.TopToBottomRightToLeft, cell.TextDirection);
            cell.TextDirection = null;
            Assert.Null(cell.TextDirection);
            Assert.Equal(WordDocumentProtectionType.ReadOnly, document.Settings.ProtectionType);
            Assert.Equal(WordHorizontalRelativePosition.Column, textBox.HorizontalPositionRelativeFrom);
            Assert.Equal(WordVerticalRelativePosition.Paragraph, textBox.VerticalPositionRelativeFrom);
        }

        [Fact]
        public void Test_FluentBuildersAcceptOfficeIMOValueTypes()
        {
            string filePath = Path.Combine(_directoryWithFiles, "FluentPowerShellSafeWordValues.docx");
            using WordDocument document = WordDocument.Create(filePath);
            {
                var paragraph1 = document.AddParagraph();
                paragraph1 = paragraph1.AddText("Underlined");
                paragraph1.UnderlineStyle(OfficeTextDecorationStyle.WavyDouble);
                paragraph1.AddBreak(WordBreakType.Column);
            }

            var mainDocument = WordPartXml.Document(document);
            Assert.Equal(UnderlineValues.WavyDouble, mainDocument?.Descendants<Underline>().Last().Val?.Value);
            Assert.Equal(BreakValues.Column, mainDocument?.Descendants<Break>().Last().Type?.Value);
        }
    }
}