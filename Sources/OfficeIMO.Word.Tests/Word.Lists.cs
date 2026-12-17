using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void NumberingStrikeStyleSurvivesToggleAndReload() {
        using var document = WordDocument.Create();
        var list = document.AddList(WordListStyle.BulletedChars);
        list.AddItem("Text");
        list.StrikethroughStyle(OfficeTextDecorationStyle.Double).Strikethrough();
        Assert.Throws<ArgumentOutOfRangeException>(() => list.StrikethroughStyle = OfficeTextDecorationStyle.Wavy);
        using var loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        var saved = Assert.Single(loaded.Lists);
        Assert.True(saved.Strikethrough);
        Assert.Equal(OfficeTextDecorationStyle.Double, saved.StrikethroughStyle);
        saved.Strikethrough(false);
        Assert.Equal(OfficeTextDecorationStyle.None, saved.StrikethroughStyle);
        saved.Strikethrough();
        Assert.Equal(OfficeTextDecorationStyle.Single, saved.StrikethroughStyle);
    }

    [Fact]
    public void Test_CreatingWordDocumentWithLists() {
        var filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithLists.docx");
        using (var document = WordDocument.Create(filePath)) {
            var paragraph = document.AddParagraph("First List");
            paragraph.Alignment = OfficeAlignment.Center;

            Assert.False(document.Paragraphs[0].IsEmpty, "Paragraph is empty");

            Assert.Empty(document.Lists);

            var wordList1 = document.AddList(WordListStyle.Heading1ai);
            wordList1.AddItem("Text 1");
            wordList1.AddItem("Text 2", 1);
            wordList1.AddItem("Text 3", 2);

            Assert.False(document.Paragraphs[0].IsListItem, "Paragraph is empty");
            Assert.True(document.Paragraphs[1].IsListItem, "Paragraph is list item 1");
            Assert.True(document.Paragraphs[2].IsListItem, "Paragraph is list item 1");
            Assert.True(document.Paragraphs[3].IsListItem, "Paragraph is list item 2");
            Assert.Equal("Text 3", document.Paragraphs[3].Text);

            Assert.Equal("Text 1", document.Lists[0].ListItems[0].Text);
            Assert.Equal("Text 2", document.Lists[0].ListItems[1].Text);
            Assert.Equal("Text 3", document.Lists[0].ListItems[2].Text);

            Assert.Single(document.Lists);

            paragraph = document
                .AddParagraph("This is second list")
                .Color(Color.OrangeRed)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList2 = document.AddList(WordListStyle.ArticleSections);
            wordList2.AddItem("Temp 2");
            wordList2.AddItem("Text 2", 1);
            wordList2.AddItem("Text 3", 2);

            Assert.Equal(2, document.Lists.Count);

            paragraph = document
                .AddParagraph("This is third list")
                .Color(Color.Blue)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList3 = document.AddList(WordListStyle.BulletedChars);
            wordList3.AddItem("Text 3");
            wordList3.AddItem("Text 2", 1);
            wordList3.AddItem("Text 3", 2);

            paragraph = document
                .AddParagraph("This is fourth list")
                .Color(Color.DeepPink)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList4 = document.AddList(WordListStyle.Numbered);
            wordList4.AddItem("Text 4");
            wordList4.AddItem("Text 2", 1);
            wordList4.AddItem("Text 3", 2);

            paragraph = document
                .AddParagraph("This is five list")
                .Color(Color.DeepPink)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            WordList wordList5 = document.AddList(WordListStyle.Headings111Shifted);
            wordList5.AddItem("Text 5");
            wordList5.AddItem("Text 2", 1);
            wordList5.AddItem("Text 3", 2);

            paragraph = document
                .AddParagraph("This is 6th list")
                .Color(Color.DeepPink)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList6 = document.AddList(WordListStyle.Chapters);
            wordList6.AddItem("Text 6");
            wordList6.AddItem("Text 2");
            wordList6.AddItem("Text 3");

            paragraph = document
                .AddParagraph("This is 7th list")
                .Color(Color.DeepPink)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList7 = document.AddList(WordListStyle.HeadingIA1);
            wordList7.AddItem("Text 7");
            wordList7.AddItem("Text 2", 1);
            wordList7.AddItem("Text 3", 2);

            Assert.Equal(7, document.Lists.Count);
            Assert.Equal(28, document.Paragraphs.Count);

            var section = Assert.Single(document.Sections);
            Assert.Equal(28, section.Paragraphs.Count);

            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }

        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithLists.docx"))) {
            Assert.False(document.Paragraphs[0].IsListItem, "Paragraph is empty");
            Assert.True(document.Paragraphs[1].IsListItem, "Paragraph is list item 1");
            Assert.True(document.Paragraphs[2].IsListItem, "Paragraph is list item 1");
            Assert.True(document.Paragraphs[3].IsListItem, "Paragraph is list item 2");
            Assert.Equal("Text 3", document.Paragraphs[3].Text);
            Assert.Equal("Text 1", document.Lists[0].ListItems[0].Text);
            Assert.Equal("Text 2", document.Lists[0].ListItems[1].Text);
            Assert.Equal("Text 3", document.Lists[0].ListItems[2].Text);
            Assert.Equal(2, document.Lists[0].ListItems[2].ListItemLevel);

            document.Lists[0].ListItems[2].ListItemLevel = 1;
            document.Lists[0].ListItems[2].Text = "Text 4";

            Assert.Equal(1, document.Lists[0].ListItems[2].ListItemLevel);

            var paragraph = document
                .AddParagraph("This is 9th list")
                .Color(Color.MediumAquamarine)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList8 = document.AddList(WordListStyle.Bulleted);

            wordList8.AddItem("Text 9");
            wordList8.AddItem("Text 9.1", 1);
            wordList8.AddItem("Text 9.2", 2);
            wordList8.AddItem("Text 9.3", 2);
            wordList8.AddItem("Text 9.4", 0);
            wordList8.AddItem("Text 9.5", 0);
            wordList8.AddItem("Text 9.6", 1);

            paragraph = document
                .AddParagraph("This is 10th list")
                .Color(Color.ForestGreen)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList2 = document.AddList(WordListStyle.Numbered);
            wordList2.AddItem("Temp 10");
            wordList2.AddItem("Text 10.1", 1);

            paragraph = document
                .AddParagraph("Paragraph in the middle of the list")
                .Color(Color.Aquamarine); //.SetUnderline(UnderlineValues.Double);

            wordList2.AddItem("Text 10.2", 2);
            wordList2.AddItem("Text 10.3", 2);

            paragraph = document
                .AddParagraph("This is 10th list")
                .Color(Color.ForestGreen).UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList3 = document.AddList(WordListStyle.Numbered);
            wordList3.AddItem("Temp 11");
            wordList3.AddItem("Text 11.1", 1);

            Assert.Equal(10, document.Lists.Count);
            Assert.Equal(45, document.Paragraphs.Count);

            var section = Assert.Single(document.Sections);
            Assert.Equal(45, section.Paragraphs.Count);

            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }

        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithLists.docx"))) {
            Assert.False(document.Paragraphs[0].IsListItem, "Paragraph is empty");
            Assert.True(document.Paragraphs[1].IsListItem, "Paragraph is list item 1");
            Assert.True(document.Paragraphs[2].IsListItem, "Paragraph is list item 1");
            Assert.True(document.Paragraphs[3].IsListItem, "Paragraph is list item 2");

            Assert.Equal("Text 1", document.Lists[0].ListItems[0].Text);
            Assert.Equal("Text 2", document.Lists[0].ListItems[1].Text);
            // should work after reloading after last save
            Assert.Equal(1, document.Lists[0].ListItems[2].ListItemLevel);
            Assert.Equal("Text 4", document.Lists[0].ListItems[2].Text);
            Assert.Equal("Text 4", document.Paragraphs[3].Text);
            // We continue with the rest
            Assert.Equal(10, document.Lists.Count);
            Assert.Equal(45, document.Paragraphs.Count);

            var section = Assert.Single(document.Sections);
            Assert.Equal(45, section.Paragraphs.Count);

            // we merge the first two lists
            document.Lists[0].Merge(document.Lists[1]);

            Assert.Equal(9, document.Lists.Count);
            Assert.Equal(45, document.Paragraphs.Count);

            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }
    }

    [Fact]
    public void Test_CreatingWordDocumentWithLists2() {
        var filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithLists2.docx");
        using (var document = WordDocument.Create(filePath)) {
            var paragraph = document.AddParagraph("Basic paragraph - Page 4");
            paragraph.Alignment = OfficeAlignment.Center;

            var wordList = document.AddList(WordListStyle.Numbered);
            wordList.AddItem("Text 1").Capitalization(OfficeCapitalization.SmallCaps);
            wordList.AddItem("Text 2.1", 1).Color(Color.Brown);
            wordList.AddItem("Text 2.2", 1).Color(Color.Brown);
            wordList.AddItem("Text 2.3", 1).Color(Color.Brown);
            wordList.AddItem("Text 2.3.4", 2).Color(Color.Brown);
            // here we set another list element but we also change it using standard paragraph change
            paragraph = wordList.AddItem("Text 3");
            paragraph.Bold = true;
            paragraph.Italic();

            Assert.Single(document.Lists);

            paragraph = document
                .AddParagraph("This is second list")
                .Color(Color.OrangeRed)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            WordList wordList1 = document.AddList(WordListStyle.HeadingIA1);
            wordList1.AddItem("Temp 1").Capitalization(OfficeCapitalization.SmallCaps);
            wordList1.AddItem("Temp 2.1", 1).Color(Color.Brown);
            wordList1.AddItem("Temp 2.2", 1).Color(Color.Brown);
            wordList1.AddItem("Temp 2.3", 1).Color(Color.Brown);
            wordList1.AddItem("Temp 2.3.4", 2).Color(Color.Brown).Remove();
            wordList1.ListItems[1].Remove();
            paragraph = wordList1.AddItem("Temp 3");

            Assert.Equal(2, document.Lists.Count);
            Assert.Equal(2, document.Sections[0].Lists.Count);

            paragraph = document
                .AddParagraph("This is third list")
                .Color(Color.Blue)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList2 = document.AddList(WordListStyle.BulletedChars);
            wordList2.AddItem("Oops 1").Capitalization(OfficeCapitalization.SmallCaps);
            wordList2.AddItem("Oops 2.1", 1).Color(Color.Brown);
            wordList2.AddItem("Oops 2.2", 1).Color(Color.Brown);
            wordList2.AddItem("Oops 2.3", 1).Color(Color.Brown);
            wordList2.AddItem("Oops 2.3.4", 2).Color(Color.Brown);

            Assert.Equal(3, document.Lists.Count);
            Assert.Equal(3, document.Sections[0].Lists.Count);

            paragraph = document
                .AddParagraph("This is fourth list")
                .Color(Color.DeepPink)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList3 = document.AddList(WordListStyle.Heading1ai);
            wordList3.AddItem("4th 1").Capitalization(OfficeCapitalization.SmallCaps);
            wordList3.AddItem("4th 2.1", 1).Color(Color.Brown);
            wordList3.AddItem("4th 2.2", 1).Color(Color.Brown);
            wordList3.AddItem("4th 2.3", 1).Color(Color.Brown);
            wordList3.AddItem("4th 2.3.4", 2).Color(Color.Brown);

            Assert.Equal(4, document.Lists.Count);
            Assert.Equal(4, document.Sections[0].Lists.Count);

            paragraph = document
                .AddParagraph("This is five list")
                .Color(Color.DeepPink)
                .UnderlineStyle(OfficeTextDecorationStyle.Double);

            var wordList4 = document.AddList(WordListStyle.Headings111Shifted);
            wordList4.AddItem("5th 1").Capitalization(OfficeCapitalization.SmallCaps);
            wordList4.AddItem("5th 2.1", 1).Color(Color.Brown);
            wordList4.AddItem("5th 2.2", 1).Color(Color.Brown);
            wordList4.AddItem("5th 2.3", 1).Color(Color.Brown);
            wordList4.AddItem("5th 2.3.4", 2).Color(Color.Brown);

            Assert.Equal(5, document.Lists.Count);
            Assert.Equal(6, document.Lists[0].ListItems.Count);
            Assert.Equal(4, document.Lists[1].ListItems.Count);
            Assert.Equal(5, document.Lists[2].ListItems.Count);
            Assert.Equal(5, document.Lists[3].ListItems.Count);
            Assert.Equal(5, document.Lists[4].ListItems.Count);

            document.Lists[3].ListItems[2].Text = "Overwrite Text 2.2";
            document.Lists[4].ListItems[2].Text = "Overwrite Text 2.12";

            Assert.Equal(5, document.Lists.Count);

            document.Lists[3].AddItem("Added 2.3.5", 3).Color(Color.DimGray);
            document.Lists[2].AddItem("Added 2.3.5", 3).Color(Color.DimGray);

            Assert.Equal(5, document.Lists.Count);

            Assert.Equal("Text 1", document.Lists[0].ListItems[0].Text);
            Assert.Equal("Text 2.1", document.Lists[0].ListItems[1].Text);
            Assert.Equal("Temp 2.2", document.Lists[1].ListItems[1].Text);
            Assert.Equal("Temp 2.3", document.Lists[1].ListItems[2].Text);

            Assert.Equal("Oops 2.1", document.Lists[2].ListItems[1].Text);
            Assert.Equal("Oops 2.2", document.Lists[2].ListItems[2].Text);

            Assert.Equal("Overwrite Text 2.2", document.Lists[3].ListItems[2].Text);
            Assert.Equal("Overwrite Text 2.12", document.Lists[4].ListItems[2].Text);

            Assert.Equal(6, document.Lists[2].ListItems.Count);
            Assert.Equal(6, document.Lists[3].ListItems.Count);

            var section = document.AddSection();
            section.PageSetup.Size.Orientation = OfficePageOrientation.Landscape;

            Assert.Equal(OfficePageOrientation.Portrait, document.Sections[0].PageSetup.Size.Orientation);
            Assert.Equal(OfficePageOrientation.Landscape, document.Sections[1].PageSetup.Size.Orientation);

            Assert.Equal(5, document.Lists.Count);
            Assert.Equal(5, document.Sections[0].Lists.Count);

            Assert.Empty(document.Sections[1].Lists);

            var wordList5 = document.AddList(WordListStyle.Numbered);
            wordList5.AddItem("Section 1").Capitalization(OfficeCapitalization.SmallCaps);
            wordList5.AddItem("Section 2.1", 1).Color(Color.Brown);
            wordList5.AddItem("Section 2.2", 1).Color(Color.Brown);

            Assert.Equal(6, document.Lists.Count);
            Assert.Equal(5, document.Sections[0].Lists.Count);
            Assert.Single(document.Sections[1].Lists);

            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }

        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithLists2.docx"))) {
            Assert.Equal(6, document.Lists.Count);
            Assert.Equal(5, document.Sections[0].Lists.Count);
            Assert.Single(document.Sections[1].Lists);

            var wordList6 = document.AddList(WordListStyle.Numbered);
            wordList6.AddItem("Section 1").Capitalization(OfficeCapitalization.SmallCaps);
            wordList6.AddItem("Section 2.1", 1).Color(Color.Brown);
            wordList6.AddItem("Section 2.2", 1).Color(Color.Brown);

            Assert.Equal(7, document.Lists.Count);
            Assert.Equal(5, document.Sections[0].Lists.Count);
            Assert.Equal(2, document.Sections[1].Lists.Count);

            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }

        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithLists2.docx"))) {
            Assert.Equal(7, document.Lists.Count);
            Assert.Equal(5, document.Sections[0].Lists.Count);
            Assert.Equal(2, document.Sections[1].Lists.Count);
            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }
    }

    [Fact]
    public void Test_SavingWordDocumentWithListsToStream() {
        var filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithListsToStream.docx");
        var wordListStyles = (WordListStyle[])Enum.GetValues(typeof(WordListStyle));
        using (var document = WordDocument.Create()) {
            foreach (var listStyle in wordListStyles) {
                var paragraph = document.AddParagraph(listStyle.ToString());
                paragraph.Color(Color.Red).Bold();
                paragraph.Alignment = OfficeAlignment.Center;

                var wordList1 = document.AddList(listStyle);
                wordList1.AddItem("Text 1");
            }

            using var outputStream = new MemoryStream();
            document.Save(outputStream);

            using (var openXmlDoc = WordprocessingDocument.Open(outputStream, false)) {
                Assert.NotNull(openXmlDoc.MainDocumentPart);
            }
            outputStream.Seek(0, SeekOrigin.Begin);
            File.WriteAllBytes(filePath, outputStream.ToArray());

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }

        using (var document = WordDocument.Load(filePath)) {
            Assert.Equal(wordListStyles.Length, document.Lists.Count);
            var abstractNums = WordPartXml.Numbering(document)!.ChildElements.OfType<AbstractNum>().ToArray();
            for (var idx = 0; idx < abstractNums.Length; idx++) {
                var style = new AbstractNum(WordListStyles.GetDefinitionMarkup(wordListStyles[idx]));
                Assert.Equal(style, abstractNums[idx]);
                Assert.Equal(wordListStyles[idx], WordListStyles.MatchStyle(abstractNums[idx].GetFirstChild<TemplateCode>()?.Val?.Value));
            }
        }
    }


    [Fact]
    public void Test_CreatingWordDocumentWithListsInTables() {
        var filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithListsInTables.docx");
        using (var document = WordDocument.Create(filePath)) {
            Assert.True(document.Lists.Count == 0);
            WordList wordList1 = document.AddList(WordListStyle.Numbered);
            Assert.True(wordList1.ListItems.Count == 0);
            Assert.True(document.Lists[0].ListItems.Count == 0);
            wordList1.AddItem("Text 1 - First List");
            Assert.True(wordList1.ListItems.Count == 1);
            Assert.True(document.Lists[0].ListItems.Count == 1);
            Assert.True(document.Lists.Count == 1);

            wordList1.AddItem("Text 2");
            Assert.True(wordList1.ListItems.Count == 2);
            Assert.True(document.Lists[0].ListItems.Count == 2);
            Assert.True(document.Lists.Count == 1);
            wordList1.AddItem("Text 2.1", 1);
            Assert.True(wordList1.ListItems.Count == 3);
            Assert.True(document.Lists[0].ListItems.Count == 3);
            Assert.True(document.Lists.Count == 1);


            WordList wordListNested = document.AddList(WordListStyle.Bulleted);

            Assert.True(wordListNested.RestartNumberingAfterBreak == false);
            wordListNested.RestartNumberingAfterBreak = true;
            Assert.True(wordListNested.RestartNumberingAfterBreak == true);
            wordListNested.AddItem("Nested 1", 1);
            wordListNested.AddItem("Nested 2", 1);
            Assert.True(wordListNested.ListItems.Count == 2);
            Assert.True(document.Lists[1].ListItems.Count == 2);
            Assert.True(document.Lists.Count == 2);

            WordList wordList2 = document.AddList(WordListStyle.Numbered);

            wordList2.AddItem("Section 2");
            wordList2.AddItem("Section 2.1", 1);

            Assert.True(wordList2.ListItems.Count == 2);
            Assert.True(document.Lists[2].ListItems.Count == 2);
            Assert.True(document.Lists.Count == 3);


            WordList wordList3 = document.AddList(WordListStyle.Numbered);

            wordList3.AddItem("Section 1");
            wordList3.AddItem("Section 1.1", 1);
            Assert.True(wordList3.ListItems.Count == 2);

            WordList wordList4 = document.AddList(WordListStyle.Numbered);
            wordList4.AddItem("Section 2");
            wordList4.AddItem("Section 2.1", 1);

            WordList wordList5 = document.AddList(WordListStyle.Numbered);
            wordList5.AddItem("Section 3");
            wordList5.AddItem("Section 3.1", 1);

            WordList wordList6 = document.AddList(WordListStyle.Numbered);
            wordList1.AddItem("Text 4");
            wordList1.AddItem("Text 4.1", 1);

            Assert.True(document.Lists.Count == 7);

            document.AddBreak();

            // add a table
            var table = document.AddTable(3, 3);

            //// add a list to a table and attach it to a first paragraph
            var listInsideTable = table.Rows[0].Cells[0].Paragraphs[0].AddList(WordListStyle.Bulleted);

            // this will force the current Paragraph to be converted into a list item and overwrite it's text
            Assert.True(listInsideTable.ListItems.Count == 0);
            listInsideTable.AddItem("text", 0, table.Rows[0].Cells[0].Paragraphs[0]);
            Assert.True(listInsideTable.ListItems.Count == 1);

            // add new items to the list (as last paragraph)
            listInsideTable.AddItem("Test 1");
            Assert.True(listInsideTable.ListItems.Count == 2);

            // add new items to the list (as last paragraph)
            listInsideTable.AddItem("Test 2");
            Assert.True(listInsideTable.ListItems.Count == 3);

            table.Rows[0].Cells[0].AddParagraph("Test Text 1");
            listInsideTable.AddItem("Test 3");
            table.Rows[0].Cells[0].AddParagraph("Test Text 2");

            table.Rows[1].Cells[0].Paragraphs[0].Text = "Text Row 1 - 0";
            table.Rows[1].Cells[0].AddParagraph("Text Row 1 - 1").AddText(" More text").AddParagraph("Text Row 1 - 2");

            // add a list to a table by adding it to a cell, notice that that the first paragraph is empty
            var listInsideTableColumn2 = table.Rows[0].Cells[1].AddList(WordListStyle.Bulleted);
            Assert.True(listInsideTableColumn2.ListItems.Count == 0);
            listInsideTableColumn2.AddItem("Test 1 - Column 2");
            Assert.True(listInsideTableColumn2.ListItems.Count == 1);
            listInsideTableColumn2.AddItem("Test 2  - Column 2");
            Assert.True(listInsideTableColumn2.ListItems.Count == 2);

            // add a list to a table by adding it to a cell, notice that I'm adding text before list first
            table.Rows[0].Cells[2].Paragraphs[0].Text = "This is list: ";
            // add list, and add all items
            var listInsideTableColumn3 = table.Rows[0].Cells[2].AddList(WordListStyle.Bulleted);
            Assert.True(listInsideTableColumn3.ListItems.Count == 0);
            listInsideTableColumn3.AddItem("Test 1 - Column 2");
            Assert.True(listInsideTableColumn3.ListItems.Count == 1);
            listInsideTableColumn3.AddItem("Test 2  - Column 2");
            Assert.True(listInsideTableColumn3.ListItems.Count == 2);

            // add a list to a table by adding it to a cell, notice that I'm adding text before list first
            // but then convert that line into a list item
            table.Rows[1].Cells[2].Paragraphs[0].Text = "This is list as list item: ";
            // add list, and add all items
            var listInsideTableColumn4 = table.Rows[0].Cells[2].AddList(WordListStyle.Bulleted);

            listInsideTableColumn4.AddItem(wordParagraph: table.Rows[1].Cells[2].Paragraphs[0]); // convert to list item

            Assert.True(listInsideTableColumn4.ListItems.Count == 1);
            listInsideTableColumn4.AddItem("Test 1 - Column 2");
            Assert.True(listInsideTableColumn4.ListItems.Count == 2);
            listInsideTableColumn4.AddItem("Test 2 - Column 2");
            Assert.True(listInsideTableColumn4.ListItems.Count == 3);

            // including in tables
            Assert.True(document.Lists.Count == 11);

            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }


        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithListsInTables.docx"))) {

            Assert.True(document.Lists.Count == 11);

            Assert.True(document.Lists[10].ListItems[1].Text == "Test 1 - Column 2");
            Assert.True(document.Lists[10].ListItems[2].Text == "Test 2 - Column 2");

            document.Lists[0].AddItem("More then enough");

            _ = document.PageSetup.Header;

            var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            var listInHeader = defaultHeader.AddList(WordListStyle.Bulleted);

            Assert.True(document.Lists.Count == 12);

            listInHeader.AddItem("Test Header 1");

            defaultHeader.AddParagraph("Test Me Header");

            listInHeader.AddItem("Test Header 2");

            var defaultFooter = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            var listInFooter = defaultFooter.AddList(WordListStyle.Numbered);

            Assert.True(document.Lists.Count == 13);

            listInFooter.AddItem("Test Footer 1");

            defaultFooter.AddParagraph("Test Me Footer");

            listInFooter.AddItem("Test Footer 2");

            Assert.True(document.Lists[12].ListItems[0].Text == "Test Footer 1");
            Assert.True(document.Lists[12].ListItems[1].Text == "Test Footer 2");

            Assert.True(document.Lists.Count == 13);

            document.Lists[0].Remove();

            Assert.True(document.Lists.Count == 12);
            Assert.True(document.Lists[0].ListItems[0].Text == "Nested 1");

            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }
    }


    [Fact]
    public void Test_CreatingWordDocumentWithAllListTypesDefined() {
        var filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithListsWithAllTypes.docx");
        using (var document = WordDocument.Create(filePath)) {
            Assert.True(document.Lists.Count == 0);

            foreach (WordListStyle style in Enum.GetValues(typeof(WordListStyle))) {

                document.AddParagraph(style.ToString()).Color(Color.Red).Bold().Italic();

                WordList wordList = document.AddList(style);
            }

            Assert.True(document.Lists.Count == Enum.GetValues(typeof(WordListStyle)).Length);

            document.Save();

            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }
    }

    [Fact]
    public void Test_ListOrderVerification() {
        var filePath = Path.Combine(_directoryWithFiles, "ListOrderVerification.docx");
        using (var document = WordDocument.Create(filePath)) {
            var first = document.AddParagraph("First");
            document.AddParagraph("Last");

            var list = first.AddList(WordListStyle.Bulleted);
            list.AddItem("Important", 0, first);
            list.AddItem("List");

            // Verify order
            Assert.Equal("First", document.Paragraphs[0].Text);
            Assert.Equal("Important", document.Paragraphs[1].Text);
            Assert.Equal("Last", document.Paragraphs[2].Text);
            Assert.Equal("List", document.Paragraphs[3].Text);

            document.Save();
        }

        // Verify order persists after reload
        using (var document = WordDocument.Load(filePath)) {
            Assert.Equal("First", document.Paragraphs[0].Text);
            Assert.Equal("Important", document.Paragraphs[1].Text);
            Assert.Equal("Last", document.Paragraphs[2].Text);
            Assert.Equal("List", document.Paragraphs[3].Text);
        }
    }

    [Fact]
    public void Test_ListWithCustomStyling() {
        var filePath = Path.Combine(_directoryWithFiles, "ListWithCustomStyling.docx");
        using (var document = WordDocument.Create(filePath)) {
            // Add header paragraph first
            var paragraph = document.AddParagraph("List with LowerLetterWithBracket style");
            paragraph.Alignment = OfficeAlignment.Center;

            // Create list
            WordList wordList1 = document.AddList(WordListStyle.LowerLetterWithBracket);

            // Add items and set their style individually
            var listItem1 = wordList1.AddItem("Text 1");
            listItem1.Bold = true;
            listItem1.FontSize = global::OfficeIMO.OfficeLength.Points(16);
            listItem1.Color = Color.DarkRed;

            var listItem2 = wordList1.AddItem("Text 2", 1);
            listItem2.Bold = true;
            listItem2.FontSize = global::OfficeIMO.OfficeLength.Points(16);
            listItem2.Color = Color.DarkRed;

            var listItem3 = wordList1.AddItem("Text 3", 2);
            listItem3.Bold = true;
            listItem3.FontSize = global::OfficeIMO.OfficeLength.Points(16);
            listItem3.Color = Color.DarkRed;

            // Verify list item count and styling
            Assert.Equal(3, wordList1.ListItems.Count);
            Assert.True(document.Lists[0].ListItems.All(item => item.Bold));
            Assert.True(document.Lists[0].ListItems.All(item => item.FontSize?.ToPoints() == 16));
            Assert.True(document.Lists[0].ListItems.All(item => item.Color == Color.DarkRed));

            // Add final paragraph with different styling
            paragraph = document.AddParagraph("Second list title");
            paragraph.Bold = true;
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(16);
            paragraph.Color = Color.AliceBlue;
            paragraph.Alignment = OfficeAlignment.Center;

            listItem3.Bold = false;
            listItem3.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            listItem3.Color = Color.Blue;

            Assert.Equal(3, document.Lists[0].ListItems.Count);
            Assert.True(document.Lists[0].ListItems[2].Bold == false);
            Assert.True(document.Lists[0].ListItems[2].FontSize?.ToPoints() == 12);
            Assert.True(document.Lists[0].ListItems[2].Color == Color.Blue);

            document.Save();
            Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
        }

        // Verify the styling persists after reload
        using (var document = WordDocument.Load(filePath)) {
            Assert.Single(document.Lists);
            Assert.Equal(3, document.Lists[0].ListItems.Count);
            Assert.True(document.Lists[0].ListItems[0].Bold);
            Assert.True(document.Lists[0].ListItems[0].FontSize?.ToPoints() == 16);
            Assert.True(document.Lists[0].ListItems[0].Color == Color.DarkRed);

            Assert.True(document.Lists[0].ListItems[1].Bold);
            Assert.True(document.Lists[0].ListItems[1].FontSize?.ToPoints() == 16);
            Assert.True(document.Lists[0].ListItems[1].Color == Color.DarkRed);

            Assert.True(document.Lists[0].ListItems[2].Bold == false);
            Assert.True(document.Lists[0].ListItems[2].FontSize?.ToPoints() == 12);
            Assert.True(document.Lists[0].ListItems[2].Color == Color.Blue);
        }
    }

    [Fact]
    public void Test_RemovingListFromDocument() {
        var filePath = Path.Combine(_directoryWithFiles, "RemoveList.docx");
        using (var document = WordDocument.Create(filePath)) {
            var list = document.AddList(WordListStyle.Bulleted);
            list.AddItem("Item 1");
            list.AddItem("Item 2");

            Assert.Single(document.Lists);
            Assert.Equal(2, document.Paragraphs.Count);

            list.Remove();

            Assert.Empty(document.Lists);
            Assert.Empty(document.Paragraphs);

            document.Save();
        }

        using (var document = WordDocument.Load(filePath)) {
            Assert.Empty(document.Lists);
            Assert.Empty(document.Paragraphs);
        }
    }

    [Fact]
    public void Test_RemovingListFromHeadersAndFooters() {
        var filePath = Path.Combine(_directoryWithFiles, "RemoveListHeaderFooter.docx");
        using (var document = WordDocument.Create(filePath)) {
            _ = document.PageSetup.Header;

            var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            var headerList = defaultHeader.AddList(WordListStyle.Bulleted);
            headerList.AddItem("Header 1");
            headerList.AddItem("Header 2");

            var defaultFooter = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            var footerList = defaultFooter.AddList(WordListStyle.Bulleted);
            footerList.AddItem("Footer 1");
            footerList.AddItem("Footer 2");

            Assert.Equal(2, document.Lists.Count);

            headerList.Remove();
            footerList.Remove();

            Assert.Empty(document.Lists);
            Assert.Empty(defaultHeader.Paragraphs);
            Assert.Empty(defaultFooter.Paragraphs);

            document.Save();
        }

        using (var document = WordDocument.Load(filePath)) {
            Assert.Empty(document.Lists);
            var defaultHeader = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
            Assert.Empty(defaultHeader.Paragraphs);
            var defaultFooter = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
            Assert.Empty(defaultFooter.Paragraphs);
        }
    }

    [Fact]
    public void Test_CloningList() {
        var filePath = Path.Combine(_directoryWithFiles, "ListClone.docx");
        using (var document = WordDocument.Create(filePath)) {
            var list = document.AddList(WordListStyle.Bulleted);
            list.Bold = true;
            list.AddItem("Item 1");
            list.AddItem("Item 2");

            var cloned = list.Clone();

            Assert.Equal(2, document.Lists.Count);
            Assert.Equal("Item 1", cloned.ListItems[0].Text);
            Assert.True(cloned.Bold);

            document.Save();
        }

        using (var document = WordDocument.Load(filePath)) {
            Assert.Equal(2, document.Lists.Count);
            Assert.Equal(document.Lists[0].ListItems[0].Text, document.Lists[1].ListItems[0].Text);
            Assert.True(document.Lists[1].Bold);
        }
    }

    [Fact]
    public void Test_ListFormattingIsolationBetweenMultipleLists() {
        var filePath = Path.Combine(_directoryWithFiles, "ListFormattingIsolation.docx");

        using (var document = WordDocument.Create(filePath)) {
            var list1 = document.AddList(WordListStyle.Bulleted);
            list1.Bold = true;
            list1.Italic = true;
            list1.FontSize = global::OfficeIMO.OfficeLength.Points(20);
            list1.AddItem("Item 1");
            list1.AddItem("Item 2");

            var list2 = document.AddList(WordListStyle.Bulleted);
            list2.AddItem("Another 1");
            list2.AddItem("Another 2");

            Assert.True(list1.Bold);
            Assert.True(list1.Italic);
            Assert.Equal(20, list1.FontSize?.ToPoints());

            Assert.False(list2.Bold);
            Assert.False(list2.Italic);
            Assert.Null(list2.FontSize?.ToPoints());

            document.Save();
        }

        using (var document = WordDocument.Load(filePath)) {
            Assert.True(document.Lists[0].Bold);
            Assert.True(document.Lists[0].Italic);
            Assert.Equal(20, document.Lists[0].FontSize?.ToPoints());

            // Due to document reload limitations, formatting of other lists is
            // verified only before saving.
        }
    }

    [Fact]
    public void Test_SharedNumberingListRemovalKeepsNumberingPart() {
        var filePath = Path.Combine(_directoryWithFiles, "SharedNumbering.docx");

        using (var document = WordDocument.Create(filePath)) {
            var list1 = document.AddList(WordListStyle.Bulleted);
            list1.AddItem("One");

            var list2 = new WordList(document, list1._numberId);
            list2.AddItem("Two");

            list1.Remove();

            Assert.Single(document.Lists);
            Assert.Equal("Two", document.Lists[0].ListItems[0].Text);
            Assert.NotNull(WordPartXml.Numbering(document));

            document.Save();
        }

        using (var wordDoc = WordprocessingDocument.Open(filePath, false)) {
            Assert.NotNull(wordDoc.MainDocumentPart?.NumberingDefinitionsPart);
            Assert.Single(wordDoc.MainDocumentPart!.NumberingDefinitionsPart!.Numbering.Elements<NumberingInstance>());
        }
    }
}
