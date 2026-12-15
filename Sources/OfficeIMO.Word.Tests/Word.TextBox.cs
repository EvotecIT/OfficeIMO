using DocumentFormat.OpenXml.Drawing.Wordprocessing;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using HeaderFooterValues = DocumentFormat.OpenXml.Wordprocessing.HeaderFooterValues;
using Color = OfficeIMO.OfficeColor;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains tests for text boxes.
    /// </summary>
    public partial class Word {
        [Fact]
        public void Test_CreatingWordDocumentWithTextBox() {
            string filePath = Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxes.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Adding paragraph with some text");

                Assert.True(document.Paragraphs.Count == 1);

                var textBox = document.AddTextBox("My textbox on the left");

                textBox.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox.HorizontalPositionOffset = OfficeLength.Centimeters(3);

                Assert.Equal(3, document.TextBoxes[0].HorizontalPositionOffset?.ToCentimeters() ?? 0);

                textBox.HorizontalAlignment = WordTextBoxHorizontalAlignment.Left;

                // horizontal alignment overwrites the horizontal position offset so only one will work
                Assert.True(document.TextBoxes[0].HorizontalAlignment == WordTextBoxHorizontalAlignment.Left);
                Assert.True(document.TextBoxes[0].HorizontalPositionOffset?.ToCentimeters() == null);


                Assert.True(document.Paragraphs.Count == 2);
                Assert.True(document.Sections[0].TextBoxes.Count == 1);
                Assert.True(document.Sections[0].ParagraphsTextBoxes.Count == 1);

                var textBox2 = document.AddTextBox("My textbox on the right");
                textBox2.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox2.HorizontalPositionOffset = OfficeLength.Centimeters(3);
                textBox2.Paragraphs[0].Alignment = OfficeAlignment.Right;
                textBox2.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;

                Assert.True(document.Paragraphs.Count == 3);

                Assert.True(document.TextBoxes.Count == 2);

                Assert.Equal("My textbox on the left", document.TextBoxes[0].Paragraphs[0].Text.TrimEnd('\n'));

                Assert.Equal("My textbox on the right", document.TextBoxes[1].Paragraphs[0].Text.TrimEnd('\n'));

                Assert.True(document.TextBoxes[1].Paragraphs[0].Alignment == OfficeAlignment.Right);

                Assert.True(document.TextBoxes[0].HorizontalPositionRelativeFrom == WordHorizontalRelativePosition.Page);

                Assert.True(document.TextBoxes[1].HorizontalPositionRelativeFrom == WordHorizontalRelativePosition.Page);

                // horizontal alignment overwrites the horizontal position offset so only one will work
                Assert.True(document.TextBoxes[0].HorizontalPositionOffset?.ToCentimeters() == null);
                Assert.True(document.TextBoxes[1].HorizontalPositionOffset?.ToCentimeters() == null);

                Assert.True(document.Sections[0].TextBoxes.Count == 2);
                Assert.True(document.Sections[0].ParagraphsTextBoxes.Count == 2);

                textBox.VerticalPositionOffset = OfficeLength.Centimeters(3);

                Assert.Equal(3, document.TextBoxes[0].VerticalPositionOffset?.ToCentimeters() ?? 0);

                document.Save();

                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxes.docx"))) {
                Assert.True(document.Paragraphs.Count == 3);
                Assert.True(document.TextBoxes.Count == 2);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxes.docx"))) {


            }
        }

        [Fact]
        public void Test_CreatingWordDocumentWithTextBoxBorders() {
            string filePath = Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesBorders.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Adding paragraph with some text");

                Assert.True(document.Paragraphs.Count == 1);

                var textBox3 = document.AddTextBox("My textbox in the center with borders");
                textBox3.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox3.HorizontalAlignment = WordTextBoxHorizontalAlignment.Center;
                textBox3.VerticalPositionOffset = OfficeLength.Centimeters(10);
                textBox3.Paragraphs[0].Borders.BottomStyle = WordBorderStyle.BasicWideOutline;


                textBox3.Paragraphs[0].Borders.BottomSize = OfficeLength.Points(1.25);
                textBox3.Paragraphs[0].Borders.BottomColor = Color.Red;
                textBox3.Paragraphs[0].Borders.BottomShadow = false;
                textBox3.Paragraphs[0].Borders.TopStyle = WordBorderStyle.BasicWideOutline;
                textBox3.Paragraphs[0].Borders.LeftStyle = WordBorderStyle.BasicWideOutline;
                textBox3.Paragraphs[0].Borders.RightStyle = WordBorderStyle.BasicWideOutline;

                Assert.True(textBox3.Paragraphs[0].Borders.BottomColor == OfficeColor.Parse("FF0000"));
                Assert.True(textBox3.Paragraphs[0].Borders.LeftColor == null);
                Assert.True(textBox3.Paragraphs[0].Borders.RightColor == null);
                Assert.True(textBox3.Paragraphs[0].Borders.TopColor == null);
                Assert.True(textBox3.Paragraphs[0].Borders.LeftColor == null);
                Assert.True(textBox3.Paragraphs[0].Borders.RightColor == null);
                Assert.True(textBox3.Paragraphs[0].Borders.TopColor == null);

                Assert.True(document.Paragraphs.Count == 2);
                Assert.True(document.Sections[0].TextBoxes.Count == 1);

                Assert.Equal(WordBorderStyle.BasicWideOutline, textBox3.Paragraphs[0].Borders.BottomStyle);
                Assert.Equal(OfficeLength.Points(1.25), textBox3.Paragraphs[0].Borders.BottomSize);
                Assert.Equal(Color.Red, textBox3.Paragraphs[0].Borders.BottomColor);
                Assert.False(textBox3.Paragraphs[0].Borders.BottomShadow ?? true);
                Assert.Equal(WordBorderStyle.BasicWideOutline, textBox3.Paragraphs[0].Borders.TopStyle);
                Assert.Equal(WordBorderStyle.BasicWideOutline, textBox3.Paragraphs[0].Borders.LeftStyle);
                Assert.Equal(WordBorderStyle.BasicWideOutline, textBox3.Paragraphs[0].Borders.RightStyle);

                textBox3.Paragraphs[0].Borders.Border(WordParagraphBorderType.Left, WordBorderStyle.BasicThinLines, Color.Green, OfficeLength.Points(1.875), false);

                Assert.Equal(WordBorderStyle.BasicThinLines, textBox3.Paragraphs[0].Borders.LeftStyle);
                Assert.Equal(OfficeLength.Points(1.875), textBox3.Paragraphs[0].Borders.LeftSize);
                Assert.Equal(Color.Green, textBox3.Paragraphs[0].Borders.LeftColor);
                Assert.False(textBox3.Paragraphs[0].Borders.LeftShadow ?? true);

                Assert.Equal(OfficeColor.Parse("008000"), document.Sections[0].TextBoxes[0].Paragraphs[0].Borders.LeftColor);


                document.Save();

                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesBorders.docx"))) {
                Assert.True(document.Paragraphs.Count == 2);
                Assert.True(document.TextBoxes.Count == 1);

                Assert.Equal(WordBorderStyle.BasicWideOutline, document.TextBoxes[0].Paragraphs[0].Borders.BottomStyle);
                Assert.Equal(OfficeLength.Points(1.25), document.TextBoxes[0].Paragraphs[0].Borders.BottomSize);
                Assert.Equal(Color.Red, document.TextBoxes[0].Paragraphs[0].Borders.BottomColor);
                Assert.False(document.TextBoxes[0].Paragraphs[0].Borders.BottomShadow ?? true);
                Assert.Equal(WordBorderStyle.BasicWideOutline, document.TextBoxes[0].Paragraphs[0].Borders.TopStyle);
                Assert.Equal(WordBorderStyle.BasicWideOutline, document.TextBoxes[0].Paragraphs[0].Borders.RightStyle);

                Assert.Equal(WordBorderStyle.BasicThinLines, document.TextBoxes[0].Paragraphs[0].Borders.LeftStyle);
                Assert.Equal(OfficeLength.Points(1.875), document.TextBoxes[0].Paragraphs[0].Borders.LeftSize);
                Assert.Equal(Color.Green, document.TextBoxes[0].Paragraphs[0].Borders.LeftColor);
                Assert.False(document.TextBoxes[0].Paragraphs[0].Borders.LeftShadow ?? true);

                Assert.Equal(WordBorderStyle.BasicThinLines, document.Sections[0].TextBoxes[0].Paragraphs[0].Borders.LeftStyle);
                Assert.Equal(OfficeLength.Points(1.875), document.Sections[0].TextBoxes[0].Paragraphs[0].Borders.LeftSize);
                Assert.Equal(Color.Green, document.Sections[0].TextBoxes[0].Paragraphs[0].Borders.LeftColor);
                Assert.False(document.Sections[0].TextBoxes[0].Paragraphs[0].Borders.LeftShadow ?? true);


                var borders = document.ParagraphsTextBoxes[0].TextBox?.Paragraphs[0].Borders;
                Assert.NotNull(borders);
                borders!.Type = WordBorder.Shadow;

                Assert.Equal(WordBorder.Shadow, borders.Type);
                Assert.Equal(WordBorderStyle.Single, borders.BottomStyle);
                Assert.Equal(OfficeLength.Points(0.5), borders.BottomSize);
                Assert.Null(borders.BottomColor);
                Assert.True(borders.BottomShadow ?? false);
                Assert.Equal(OfficeLength.Points(24), borders.BottomSpace);

                Assert.Equal(WordBorderStyle.Single, borders.TopStyle);
                Assert.Equal(OfficeLength.Points(0.5), borders.TopSize);
                Assert.Null(borders.TopColor);
                Assert.True(borders.TopShadow ?? false);
                Assert.Equal(OfficeLength.Points(24), borders.TopSpace);

                Assert.Equal(WordBorderStyle.Single, borders.LeftStyle);
                Assert.Equal(OfficeLength.Points(0.5), borders.LeftSize);
                Assert.Null(borders.LeftColor);
                Assert.True(borders.LeftShadow ?? false);
                Assert.Equal(OfficeLength.Points(24), borders.LeftSpace);

                Assert.Equal(WordBorderStyle.Single, borders.RightStyle);
                Assert.Equal(OfficeLength.Points(0.5), borders.RightSize);
                Assert.Null(borders.RightColor);
                Assert.True(borders.RightShadow ?? false);
                Assert.Equal(OfficeLength.Points(24), borders.RightSpace);

                var textBox1 = document.AddTextBox("My textbox in the center with borders");

                Assert.True(document.Paragraphs.Count == 3);
                Assert.True(document.TextBoxes.Count == 2);

                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomStyle == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomSize == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomShadow == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomSpace == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomFrame == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomThemeColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopStyle == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopSize == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopShadow == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopSpace == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopFrame == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopThemeColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftStyle == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftSize == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftShadow == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftSpace == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftFrame == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftThemeColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightStyle == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightSize == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightColor == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightShadow == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightSpace == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightFrame == null);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightThemeColor == null);

                document.TextBoxes[1].Paragraphs[0].Borders.Type = WordBorder.Box;

                Assert.Equal(WordBorderStyle.Single, document.TextBoxes[1].Paragraphs[0].Borders.BottomStyle);
                Assert.Equal(OfficeLength.Points(0.5), document.TextBoxes[1].Paragraphs[0].Borders.BottomSize);
                Assert.Null(document.TextBoxes[1].Paragraphs[0].Borders.BottomColor);
                Assert.Null(document.TextBoxes[1].Paragraphs[0].Borders.BottomShadow);
                Assert.Equal(OfficeLength.Points(24), document.TextBoxes[1].Paragraphs[0].Borders.BottomSpace);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.BottomFrame == null);
                Assert.Equal(WordBorderStyle.Single, document.TextBoxes[1].Paragraphs[0].Borders.TopStyle);
                Assert.Equal(OfficeLength.Points(0.5), document.TextBoxes[1].Paragraphs[0].Borders.TopSize);
                Assert.Null(document.TextBoxes[1].Paragraphs[0].Borders.TopColor);
                Assert.Null(document.TextBoxes[1].Paragraphs[0].Borders.TopShadow);
                Assert.Equal(OfficeLength.Points(24), document.TextBoxes[1].Paragraphs[0].Borders.TopSpace);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.TopFrame == null);
                Assert.Equal(WordBorderStyle.Single, document.TextBoxes[1].Paragraphs[0].Borders.LeftStyle);
                Assert.Equal(OfficeLength.Points(0.5), document.TextBoxes[1].Paragraphs[0].Borders.LeftSize);
                Assert.Null(document.TextBoxes[1].Paragraphs[0].Borders.LeftColor);
                Assert.Null(document.TextBoxes[1].Paragraphs[0].Borders.LeftShadow);
                Assert.Equal(OfficeLength.Points(24), document.TextBoxes[1].Paragraphs[0].Borders.LeftSpace);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.LeftFrame == null);
                Assert.Equal(WordBorderStyle.Single, document.TextBoxes[1].Paragraphs[0].Borders.RightStyle);
                Assert.Equal(OfficeLength.Points(0.5), document.TextBoxes[1].Paragraphs[0].Borders.RightSize);
                Assert.Null(document.TextBoxes[1].Paragraphs[0].Borders.RightColor);
                Assert.Null(document.TextBoxes[1].Paragraphs[0].Borders.RightShadow);
                Assert.Equal(OfficeLength.Points(24), document.TextBoxes[1].Paragraphs[0].Borders.RightSpace);
                Assert.True(document.TextBoxes[1].Paragraphs[0].Borders.RightFrame == null);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesBorders.docx"))) {


                Assert.True(document.Paragraphs.Count == 3);
                Assert.True(document.TextBoxes.Count == 2);

                document.TextBoxes[1].Remove();

                Assert.True(document.Paragraphs.Count == 2);
                Assert.True(document.TextBoxes.Count == 1);
            }
        }

        [Fact]
        public void Test_CreatingWordDocumentWithTextBoxInSectionsAndHeaders() {
            string filePath = Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesInSectionsAndHeaders.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {

                _ = document.PageSetup.Header;

                Assert.True(document.Sections.Count == 1);

                document.AddPageBreak();
                document.AddSection();

                Assert.True(document.Sections.Count == 2);

                document.AddTextBox("This is a textbox");

                Assert.True(document.Sections[0].TextBoxes.Count == 0);
                Assert.True(document.Sections[1].TextBoxes.Count == 1);

                document.Sections[0].AddTextBox("This is a textbox in section 0");

                Assert.True(document.Sections[0].TextBoxes.Count == 1);
                Assert.True(document.Sections[1].TextBoxes.Count == 1);
                Assert.True(document.TextBoxes.Count == 2);

                document.AddPageBreak();
                document.AddSection();

                document.Save();

                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesInSectionsAndHeaders.docx"))) {
                Assert.True(document.Sections[0].TextBoxes.Count == 1);
                Assert.True(document.Sections[1].TextBoxes.Count == 1);
                Assert.True(document.TextBoxes.Count == 2);

                var textBox2 = document.AddTextBox("My textbox 2 right - square", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                textBox2.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox2.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;
                textBox2.VerticalPositionOffset = OfficeLength.Centimeters(6);

                Assert.True(textBox2.WrapText == WordTextWrapping.Square);

                var textBox3 = document.AddTextBox("My textbox 3 center - tight", new WordTextBoxOptions { Wrapping = WordTextWrapping.Tight });
                textBox3.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox3.HorizontalAlignment = WordTextBoxHorizontalAlignment.Center;
                textBox3.VerticalPositionOffset = OfficeLength.Centimeters(6);

                Assert.True(textBox3.WrapText == WordTextWrapping.Tight);

                var textBox4 = document.AddTextBox("My textbox 4 left - behind text", new WordTextBoxOptions { Wrapping = WordTextWrapping.BehindText });
                textBox4.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox4.HorizontalAlignment = WordTextBoxHorizontalAlignment.Left;
                textBox4.VerticalPositionOffset = OfficeLength.Centimeters(9);

                Assert.True(textBox4.WrapText == WordTextWrapping.BehindText);

                var textBox5 = document.AddTextBox("My textbox 5 right - in front of text", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
                textBox5.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox5.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;
                textBox5.VerticalPositionOffset = OfficeLength.Centimeters(9);

                Assert.True(textBox5.WrapText == WordTextWrapping.InFrontOfText);

                var textBox6 = document.AddTextBox("My textbox 6 left - top and bottom", new WordTextBoxOptions { Wrapping = WordTextWrapping.TopAndBottom });
                textBox6.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox6.HorizontalAlignment = WordTextBoxHorizontalAlignment.Left;
                textBox6.VerticalPositionOffset = OfficeLength.Centimeters(12);

                Assert.True(textBox6.WrapText == WordTextWrapping.TopAndBottom);

                var textBox7 = document.AddTextBox("My textbox 7 right - through", new WordTextBoxOptions { Wrapping = WordTextWrapping.Through });
                textBox7.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox7.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;
                textBox7.VerticalPositionOffset = OfficeLength.Centimeters(12);

                Assert.True(textBox7.WrapText == WordTextWrapping.Through);

                Assert.True(document.Sections[0].TextBoxes.Count == 1);
                Assert.True(document.Sections[1].TextBoxes.Count == 1);
                Assert.True(document.Sections[2].TextBoxes.Count == 6);
                Assert.True(document.TextBoxes.Count == 8);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesInSectionsAndHeaders.docx"))) {


            }
        }


        [Fact]
        public void Test_CreatingWordDocumentWithTextBoxAdditionalFeatures() {
            string filePath = Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesAdditionalFeatures.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var wrapTextList = (WordTextWrapping[])Enum.GetValues(typeof(WordTextWrapping));
                var count = 0;
                foreach (var wrapper in wrapTextList) {
                    count += 3;
                    var textBox2 = document.AddTextBox("My textbox - " + wrapper, new WordTextBoxOptions { Wrapping = wrapper });
                    textBox2.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                    textBox2.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;
                    textBox2.VerticalPositionOffset = OfficeLength.Centimeters(count);
                }

                count = 0;
                foreach (var wrapper in wrapTextList) {
                    Assert.True(document.TextBoxes[count].WrapText == wrapper);
                    count++;
                }

                document.Save();
                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesAdditionalFeatures.docx"))) {


                document.Save();
                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreateDocumentWithTextBoxesAdditionalFeatures.docx"))) {


            }
        }

        [Fact]
        public void Test_CreatingWordDocumentWithTextBoxCheckingSize() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatingWordDocumentWithTextBoxCheckingSize.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {

                var textBox = document.AddTextBox("[Grab your reader’s attention with a great quote from the document or use this space to emphasize a key point. To place this text box anywhere on the page, just drag it.]");

                textBox.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                textBox.HorizontalPositionOffset = OfficeLength.Centimeters(1.5);
                textBox.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;

                textBox.VerticalPositionOffset = OfficeLength.Centimeters(5);

                Assert.True(textBox.VerticalPositionOffset == OfficeLength.Emus(1800000));
                Assert.True(textBox.VerticalPositionOffset?.ToCentimeters() == 5.0);

                document.TextBoxes[0].RelativeWidthPercentage = 0;
                document.TextBoxes[0].RelativeHeightPercentage = 0;

                document.TextBoxes[0].Width = OfficeLength.Centimeters(10);
                document.TextBoxes[0].RelativeWidthPercentage = 0;
                document.TextBoxes[0].Height = OfficeLength.Centimeters(5);
                document.TextBoxes[0].RelativeHeightPercentage = 0;

                Assert.True(textBox.Width.ToCentimeters() == 10.0);
                Assert.True(textBox.Height.ToCentimeters() == 5);
                Assert.True(textBox.Width == OfficeLength.Emus(3600000));
                Assert.True(textBox.Height == OfficeLength.Emus(1800000));


                document.Save();
                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }
        }

        [Fact]
        public void TextBoxHorizontalSizeReferenceCreatesValidRelativeWidth() {
            string filePath = Path.Combine(_directoryWithFiles, "TextBoxHorizontalSizeReference.docx");
            using WordDocument document = WordDocument.Create(filePath);
            WordTextBox textBox = document.AddTextBox("Relative width");

            textBox.SizeRelativeHorizontally = null;
            textBox.SizeRelativeHorizontally = WordTextBoxHorizontalSizeReference.Page;

            Assert.Equal(WordTextBoxHorizontalSizeReference.Page, textBox.SizeRelativeHorizontally);
            Assert.Equal(0, textBox.RelativeWidthPercentage);
            document.Save();
            Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
        }

        [Fact]
        public void TextBoxSolidFillReplacesEveryAlternateDrawingFill() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddTextBox("Fill choice");
            WordNodeXml.Edit<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.ShapeProperties>(document, textBox.ShapePropertiesNode, shape => {
                shape.Append(new A.GradientFill());
                shape.Append(new A.PatternFill());
            });

            textBox.FillColor = OfficeColor.Parse("ABCDEF");

            Assert.Equal(OfficeColor.Parse("ABCDEF"), textBox.FillColor);
            DocumentFormat.OpenXml.Office2010.Word.DrawingShape.ShapeProperties properties =
                WordNodeXml.Read<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.ShapeProperties>(textBox.ShapePropertiesNode);
            Assert.Single(properties.Elements<A.SolidFill>());
            Assert.Empty(properties.Elements<A.NoFill>());
            Assert.Empty(properties.Elements<A.GradientFill>());
            Assert.Empty(properties.Elements<A.BlipFill>());
            Assert.Empty(properties.Elements<A.PatternFill>());
            Assert.Empty(properties.Elements<A.GroupFill>());
        }


        [Fact]
        public void Test_CreatingWordDocumentWithTextBoxMultipleParagraphs() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatingWordDocumentWithTextBoxMultipleParagraphs.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {

                var textBox = document.AddTextBox("[Grab your reader’s attention with a great quote from the document or use this space to emphasize a key point. To place this text box anywhere on the page, just drag it.]");

                Assert.Single(textBox.Paragraphs);
                Assert.Equal("[Grab your reader’s attention with a great quote from the document or use this space to emphasize a key point. To place this text box anywhere on the page, just drag it.]", textBox.Paragraphs[0].Text.TrimEnd('\n'));

                textBox.Paragraphs[0].Text = "We can then modify the text box text";
                Assert.Equal("We can then modify the text box text", textBox.Paragraphs[0].Text);

                textBox.Paragraphs[0].AddParagraph("Another paragraph");
                Assert.Equal(2, textBox.Paragraphs.Count);
                Assert.Equal("Another paragraph", textBox.Paragraphs[1].Text.TrimEnd('\n'));

                textBox.Paragraphs[1].Text = "This is a text box 1";
                Assert.Equal("This is a text box 1", textBox.Paragraphs[1].Text.TrimEnd('\n'));

                document.Save();
                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }
        }

        [Fact]
        public void Test_AddHyperlinkInsideTextBox() {
            string filePath = Path.Combine(_directoryWithFiles, "TextBoxWithHyperlink.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var textBox = document.AddTextBox("Hyperlink test");

                textBox.Paragraphs[0].AddHyperlink(" to website?", new Uri("https://evotec.xyz"), new WordHyperlinkOptions { ApplyStyle = true });

                // Ensure adding a hyperlink inside a text box doesn't throw and document saves correctly
                document.Save();
            }
            // reload to confirm document can be opened
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.TextBoxes);

            }
        }

        [Fact]
        public void Test_AddHyperlinkInsideHeaderTextBox() {
            string filePath = Path.Combine(_directoryWithFiles, "HeaderTextBoxWithHyperlink.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                var textBox = defaultHeader.AddTextBox("Header hyperlink test");

                textBox.Paragraphs[0].AddHyperlink(" to website?", new Uri("https://evotec.xyz"), new WordHyperlinkOptions { ApplyStyle = true });

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                Assert.Contains(defaultHeader.Paragraphs, p => p.IsTextBox);

            }
        }

        [Fact]
        public void Test_TextBoxAutoFitOptions() {
            string filePath = Path.Combine(_directoryWithFiles, "TextBoxAutoFitOptions.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var tb1 = document.AddTextBox("Resize shape to fit text");
                tb1.AutoFit = WordTextBoxAutoFitType.ResizeShapeToFitText;

                var tb2 = document.AddTextBox("Shrink text on overflow");
                tb2.AutoFit = WordTextBoxAutoFitType.ShrinkTextOnOverflow;

                var tb3 = document.AddTextBox("No autofit");
                tb3.AutoFit = WordTextBoxAutoFitType.NoAutoFit;

                Assert.Equal(WordTextBoxAutoFitType.ResizeShapeToFitText, tb1.AutoFit);
                Assert.Equal(WordTextBoxAutoFitType.ShrinkTextOnOverflow, tb2.AutoFit);
                Assert.Equal(WordTextBoxAutoFitType.NoAutoFit, tb3.AutoFit);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(WordTextBoxAutoFitType.ResizeShapeToFitText, document.TextBoxes[0].AutoFit);
                Assert.Equal(WordTextBoxAutoFitType.ShrinkTextOnOverflow, document.TextBoxes[1].AutoFit);
                Assert.Equal(WordTextBoxAutoFitType.NoAutoFit, document.TextBoxes[2].AutoFit);
            }
        }
    }
}
