using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfLosslessEditorTests {
    [Fact]
    public void ReplaceText_Edits_Visible_Text_And_Preserves_Structural_Destinations() {
        const string rtf = @"{\rtf1\ansi{\*\unknown Target}{\fonttbl{\f0 Target;}}{\*\userprops{\propname Target}\proptype30{\staticval Target}}{\*\docvar {Target}{Target}}\pard Target {\b Target}\par{\field{\*\fldinst HYPERLINK ""https://example.test/Target""}{\fldrslt Target}}}";
        const string expected = @"{\rtf1\ansi{\*\unknown Target}{\fonttbl{\f0 Target;}}{\*\userprops{\propname Target}\proptype30{\staticval Target}}{\*\docvar {Target}{Target}}\pard Replaced {\b Replaced}\par{\field{\*\fldinst HYPERLINK ""https://example.test/Target""}{\fldrslt Replaced}}}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        int replacements = editor.ReplaceAll("Target", "Replaced");

        Assert.Equal(3, replacements);
        Assert.Equal(expected, editor.ToRtf());
        Assert.Contains("https://example.test/Target", editor.ToRtf(), StringComparison.Ordinal);
        Assert.Contains(@"{\*\userprops{\propname Target}\proptype30{\staticval Target}}", editor.ToRtf(), StringComparison.Ordinal);
        Assert.Contains(@"{\*\docvar {Target}{Target}}", editor.ToRtf(), StringComparison.Ordinal);
        IReadOnlyList<RtfParagraph> paragraphs = editor.ToDocument().Paragraphs;
        Assert.Collection(
            paragraphs,
            paragraph => Assert.Equal("Replaced Replaced", paragraph.ToPlainText()),
            paragraph => Assert.Equal("Replaced", paragraph.ToPlainText()));
    }

    [Fact]
    public void ReplaceText_Escapes_Inserted_Rtf_Text() {
        const string rtf = @"{\rtf1\ansi\pard Target\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.ReplaceAll("Target", @"A{\B} ż");

        Assert.Equal(@"{\rtf1\ansi\pard A\{\\B\} \u380?\par}", editor.ToRtf());
        Assert.Equal(@"A{\B} ż", editor.ToDocument().Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void ReplaceText_Matches_Regular_Expressions_With_Group_References() {
        const string rtf = @"{\rtf1\ansi{\fonttbl{\f0 Ticket-1;}}\pard Ticket-12 and {\b ticket-7}\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        int replacements = editor.ReplaceAll(@"Ticket-(\d+)", "#$1", new OfficeIMO.OfficeTextSearchOptions {
            MatchMode = OfficeIMO.OfficeTextMatchMode.RegularExpression,
            MatchCase = true
        });

        Assert.Equal(1, replacements);
        Assert.Equal(@"{\rtf1\ansi{\fonttbl{\f0 Ticket-1;}}\pard #12 and {\b ticket-7}\par}", editor.ToRtf());
    }

    [Fact]
    public void SetGenerator_Replaces_Duplicates_And_Preserves_Body() {
        const string rtf = @"{\rtf1\ansi{\*\generator Old;}{\*\generator Duplicate;}{\info{\title Keep}}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.Generator("New {generator} ż");

        const string expected = @"{\rtf1\ansi{\*\generator New \{generator\} \u380?;}{\info{\title Keep}}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());
        Assert.Equal("New {generator} ż", editor.ToDocument().Properties.Generator);
        Assert.Equal("Keep", editor.ToDocument().Properties.Title);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetGenerator_Creates_And_Removes_Root_Generator_Group() {
        const string rtf = @"{\rtf1\ansi\deff0\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.Generator("OfficeIMO");

        Assert.Equal(@"{\rtf1\ansi\deff0{\*\generator OfficeIMO;}\pard Body\par}", editor.ToRtf());
        Assert.Equal("OfficeIMO", editor.ToDocument().Properties.Generator);

        editor.Generator(null);

        Assert.Equal(rtf, editor.ToRtf());
        Assert.Null(editor.ToDocument().Properties.Generator);
    }

    [Fact]
    public void SetRootSettings_Replaces_Duplicates_And_Preserves_Tables_And_Body() {
        const string rtf = @"{\rtf1\ansi\mac\ansicpg1250\deff1\uc2{\fonttbl{\f0 Calibri;}{\f1 Consolas;}}{\info{\title Keep}}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.CharacterSet(RtfDocumentCharacterSet.Mac, 1252);
        editor.DefaultFont(0);
        editor.UnicodeSkipCount(0);

        const string expected = @"{\rtf1\mac\ansicpg1252\deff0\uc0{\fonttbl{\f0 Calibri;}{\f1 Consolas;}}{\info{\title Keep}}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocumentSettings settings = editor.ToDocument().Settings;
        Assert.Equal(RtfDocumentCharacterSet.Mac, settings.CharacterSet);
        Assert.Equal(1252, settings.AnsiCodePage);
        Assert.Equal(0, settings.DefaultFontId);
        Assert.Equal(0, settings.UnicodeSkipCount);
        Assert.Contains(@"{\fonttbl{\f0 Calibri;}{\f1 Consolas;}}", editor.ToRtf(), StringComparison.Ordinal);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetRootSettings_Creates_And_Removes_Optional_Header_Controls_Before_Metadata() {
        const string rtf = @"{\rtf1{\info{\title Keep}}\pard Body \u380??\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.CharacterSet(RtfDocumentCharacterSet.Ansi, 1250);
        editor.DefaultFont(2);
        editor.UnicodeSkipCount(2);

        Assert.Equal(@"{\rtf1\ansi\ansicpg1250\deff2\uc2{\info{\title Keep}}\pard Body \u380??\par}", editor.ToRtf());
        RtfDocumentSettings settings = editor.ToDocument().Settings;
        Assert.Equal(RtfDocumentCharacterSet.Ansi, settings.CharacterSet);
        Assert.Equal(1250, settings.AnsiCodePage);
        Assert.Equal(2, settings.DefaultFontId);
        Assert.Equal(2, settings.UnicodeSkipCount);

        editor.AnsiCodePage(null);
        editor.DefaultFont(null);
        editor.UnicodeSkipCount(null);

        Assert.Equal(@"{\rtf1\ansi{\info{\title Keep}}\pard Body \u380??\par}", editor.ToRtf());
        settings = editor.ToDocument().Settings;
        Assert.Equal(RtfDocumentCharacterSet.Ansi, settings.CharacterSet);
        Assert.Null(settings.AnsiCodePage);
        Assert.Null(settings.DefaultFontId);
        Assert.Null(settings.UnicodeSkipCount);
    }

    [Fact]
    public void SetRootPageSetup_Replaces_Duplicates_And_Preserves_Metadata_And_Body() {
        const string rtf = @"{\rtf1\ansi\paperw1000\paperw1111\paperh2000\psz4\binfsxn2\binsxn3\margl100\margr200\margt300\margb400\headery50\footery60\gutter70\rtlgutter\landscape\titlepg{\fonttbl{\f0 Calibri;}}{\info{\title Keep}}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.PageSize(OfficeLength.Points(612), OfficeLength.Points(792));
        editor.PrinterPaper(9, 7, 8);
        editor.Margins(OfficeLength.Points(36), OfficeLength.Points(72), OfficeLength.Points(54), OfficeLength.Points(45));
        editor.GutterWidth(OfficeLength.Points(9));
        editor.HeaderFooterDistance(OfficeLength.Points(18), OfficeLength.Points(27));
        editor.RtlGutter(false);
        editor.Landscape(false);
        editor.DifferentFirstPageHeaderFooter(false);

        const string expected = @"{\rtf1\ansi\paperw12240\paperh15840\psz9\binfsxn7\binsxn8\margl720\margr1440\margt1080\margb900\gutter180\headery360\footery540{\fonttbl{\f0 Calibri;}}{\info{\title Keep}}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        RtfPageSetup pageSetup = read.PageSetup;
        Assert.Equal(12240, pageSetup.PaperWidthTwips);
        Assert.Equal(15840, pageSetup.PaperHeightTwips);
        Assert.Equal(9, pageSetup.PrinterPaperSize);
        Assert.Equal(7, pageSetup.FirstPagePaperSource);
        Assert.Equal(8, pageSetup.OtherPagesPaperSource);
        Assert.Equal(720, pageSetup.MarginLeftTwips);
        Assert.Equal(1440, pageSetup.MarginRightTwips);
        Assert.Equal(1080, pageSetup.MarginTopTwips);
        Assert.Equal(900, pageSetup.MarginBottomTwips);
        Assert.Equal(180, pageSetup.GutterWidthTwips);
        Assert.Equal(360, pageSetup.HeaderDistanceTwips);
        Assert.Equal(540, pageSetup.FooterDistanceTwips);
        Assert.False(pageSetup.RtlGutter);
        Assert.False(pageSetup.Landscape);
        Assert.False(pageSetup.DifferentFirstPageHeaderFooter);
        Assert.Equal("Keep", read.Properties.Title);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetRootPageSetup_Creates_And_Removes_Optional_Controls_Before_Metadata() {
        const string rtf = @"{\rtf1\ansi{\info{\title Keep}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.PageSize(OfficeLength.Points(400), OfficeLength.Points(500));
        editor.Margins(left: OfficeLength.Points(36), top: OfficeLength.Points(18));
        editor.HeaderFooterDistance(OfficeLength.Points(15), OfficeLength.Points(21));
        editor.RtlGutter();
        editor.Landscape();
        editor.DifferentFirstPageHeaderFooter();

        const string expected = @"{\rtf1\ansi\paperw8000\paperh10000\margl720\margt360\headery300\footery420\rtlgutter\landscape\titlepg{\info{\title Keep}}\pard Body\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfPageSetup pageSetup = editor.ToDocument().PageSetup;
        Assert.Equal(8000, pageSetup.PaperWidthTwips);
        Assert.Equal(10000, pageSetup.PaperHeightTwips);
        Assert.Equal(720, pageSetup.MarginLeftTwips);
        Assert.Null(pageSetup.MarginRightTwips);
        Assert.Equal(360, pageSetup.MarginTopTwips);
        Assert.Null(pageSetup.MarginBottomTwips);
        Assert.True(pageSetup.RtlGutter);
        Assert.True(pageSetup.Landscape);
        Assert.True(pageSetup.DifferentFirstPageHeaderFooter);

        editor.PageSize(null, null);
        editor.Margins();
        editor.HeaderFooterDistance();
        editor.RtlGutter(false);
        editor.Landscape(false);
        editor.DifferentFirstPageHeaderFooter(false);

        Assert.Equal(rtf, editor.ToRtf());
        pageSetup = editor.ToDocument().PageSetup;
        Assert.Null(pageSetup.PaperWidthTwips);
        Assert.Null(pageSetup.PaperHeightTwips);
        Assert.Null(pageSetup.MarginLeftTwips);
        Assert.Null(pageSetup.MarginTopTwips);
        Assert.Null(pageSetup.HeaderDistanceTwips);
        Assert.Null(pageSetup.FooterDistanceTwips);
        Assert.False(pageSetup.RtlGutter);
        Assert.False(pageSetup.Landscape);
        Assert.False(pageSetup.DifferentFirstPageHeaderFooter);
    }

    [Fact]
    public void SetInfo_Replaces_Adds_And_Removes_Metadata_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\info{\title Old}{\author Someone}}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.Property(RtfDocumentPropertyField.Title, "New {title} ż");
        editor.Property(RtfDocumentPropertyField.Author, null);
        editor.Property(RtfDocumentPropertyField.Company, "Evotec");
        editor.Property(RtfDocumentPropertyField.HyperlinkBase, "https://example.test/");

        const string expected = @"{\rtf1\ansi{\info{\title New \{title\} \u380?}{\company Evotec}{\hlinkbase https://example.test/}}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Equal("New {title} ż", read.Properties.Title);
        Assert.Equal("Evotec", read.Properties.Company);
        Assert.Equal("https://example.test/", read.Properties.HyperlinkBase);
        Assert.Null(read.Properties.Author);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetInfo_Creates_Info_Group_When_Missing() {
        const string rtf = @"{\rtf1\ansi\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.Property(RtfDocumentPropertyField.Title, "Created");

        Assert.Equal(@"{\rtf1\ansi{\info{\title Created}}\pard Body\par}", editor.ToRtf());
        Assert.Equal("Created", editor.ToDocument().Properties.Title);
    }

    [Fact]
    public void SetInfo_Removes_Info_Group_When_Last_Field_Is_Removed() {
        const string rtf = @"{\rtf1\ansi{\info{\title Gone}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.Property(RtfDocumentPropertyField.Title, null);

        Assert.Equal(@"{\rtf1\ansi\pard Body\par}", editor.ToRtf());
        Assert.Null(editor.ToDocument().Properties.Title);
    }

    [Fact]
    public void SetPropertyTimestamp_Replaces_Adds_And_Removes_Metadata_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\info{\title Keep}{\creatim\yr2020\mo1\dy2\hr3\min4\sec5}\edmins10\nofpages2}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.PropertyTimestamp(RtfDocumentPropertyTimestampField.Created, new DateTimeOffset(2026, 6, 15, 10, 20, 30, TimeSpan.Zero));
        editor.PropertyTimestamp(RtfDocumentPropertyTimestampField.Modified, new DateTimeOffset(2026, 6, 16, 11, 21, 31, TimeSpan.Zero));
        editor.PropertyNumber(RtfDocumentPropertyNumberField.EditingMinutes, 42);
        editor.PropertyNumber(RtfDocumentPropertyNumberField.NumberOfPages, null);
        editor.PropertyNumber(RtfDocumentPropertyNumberField.NumberOfWords, 120);

        const string expected = @"{\rtf1\ansi{\info{\title Keep}{\creatim\yr2026\mo6\dy15\hr10\min20\sec30}\edmins42{\revtim\yr2026\mo6\dy16\hr11\min21\sec31}\nofwords120}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocumentProperties info = editor.ToDocument().Properties;
        Assert.Equal(new DateTimeOffset(2026, 6, 15, 10, 20, 30, TimeSpan.Zero), info.Created);
        Assert.Equal(new DateTimeOffset(2026, 6, 16, 11, 21, 31, TimeSpan.Zero), info.Modified);
        Assert.Equal(42, info.EditingMinutes);
        Assert.Null(info.NumberOfPages);
        Assert.Equal(120, info.NumberOfWords);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetPropertyTimestamp_And_Number_Create_Info_Group_When_Missing() {
        const string rtf = @"{\rtf1\ansi\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.PropertyTimestamp(RtfDocumentPropertyTimestampField.LastPrinted, new DateTimeOffset(2026, 1, 2, 3, 4, 5, TimeSpan.Zero));
        editor.PropertyNumber(RtfDocumentPropertyNumberField.InternalVersion, 123);

        Assert.Equal(@"{\rtf1\ansi{\info{\printim\yr2026\mo1\dy2\hr3\min4\sec5}\vern123}\pard Body\par}", editor.ToRtf());
        RtfDocumentProperties info = editor.ToDocument().Properties;
        Assert.Equal(new DateTimeOffset(2026, 1, 2, 3, 4, 5, TimeSpan.Zero), info.LastPrinted);
        Assert.Equal(123, info.InternalVersion);
    }

    [Fact]
    public void SetDocumentVariable_Replaces_Adds_And_Removes_Metadata_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\info{\title Keep}}{\*\userprops{\propname Owner}\proptype30{\staticval Evotec}}{\*\docvar {Client}{Old}}{\*\docvar {Remove}{Gone}}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetDocumentVariable("Client", "New {client} ż");
        editor.SetDocumentVariable("Region", "EMEA");
        editor.SetDocumentVariable("Remove", null);

        const string expected = @"{\rtf1\ansi{\info{\title Keep}}{\*\userprops{\propname Owner}\proptype30{\staticval Evotec}}{\*\docvar {Client}{New \{client\} \u380?}}{\*\docvar {Region}{EMEA}}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Collection(
            read.DocumentVariables,
            variable => {
                Assert.Equal("Client", variable.Name);
                Assert.Equal("New {client} ż", variable.Value);
            },
            variable => {
                Assert.Equal("Region", variable.Name);
                Assert.Equal("EMEA", variable.Value);
            });
        Assert.Equal("Keep", read.Properties.Title);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetDocumentVariable_Creates_DocVar_After_Header_When_Metadata_Is_Missing() {
        const string rtf = @"{\rtf1\ansi\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetDocumentVariable("Mode", string.Empty);

        Assert.Equal(@"{\rtf1\ansi{\*\docvar {Mode}{}}\pard Body\par}", editor.ToRtf());
        RtfDocumentVariable variable = Assert.Single(editor.ToDocument().DocumentVariables);
        Assert.Equal("Mode", variable.Name);
        Assert.Equal(string.Empty, variable.Value);
    }

    [Fact]
    public void SetUserProperty_Replaces_Adds_And_Removes_Metadata_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\info{\title Keep}}{\*\userprops{\propname Client}\proptype30{\staticval Old}{\propname Remove}\proptype30{\staticval Gone}{\propname External}{\linkval Sheet1!A1}}{\*\docvar {Mode}{Draft}}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.UserProperty(RtfUserProperty.Text("Client", "New {client} ż"));
        editor.UserProperty(RtfUserProperty.Boolean("Approved", true));
        editor.RemoveUserProperty("Remove");

        const string expected = @"{\rtf1\ansi{\info{\title Keep}}{\*\userprops{\propname Client}\proptype30{\staticval New \{client\} \u380?}{\propname External}{\linkval Sheet1!A1}{\propname Approved}\proptype11{\staticval 1}}{\*\docvar {Mode}{Draft}}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Collection(
            read.UserProperties,
            property => {
                Assert.Equal("Client", property.Name);
                Assert.Equal(RtfUserProperty.TextType, property.TypeCode);
                Assert.Equal("New {client} ż", property.StaticValue);
            },
            property => {
                Assert.Equal("External", property.Name);
                Assert.Equal("Sheet1!A1", property.LinkedValue);
            },
            property => {
                Assert.Equal("Approved", property.Name);
                Assert.Equal(RtfUserProperty.BooleanType, property.TypeCode);
                Assert.Equal("1", property.StaticValue);
            });
        Assert.DoesNotContain(read.UserProperties, property => property.Name == "Remove");
        Assert.Equal("Draft", Assert.Single(read.DocumentVariables).Value);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetUserProperty_Creates_UserProps_Before_Existing_DocVars() {
        const string rtf = @"{\rtf1\ansi{\*\docvar {Mode}{Draft}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.UserProperty("Client", "Contoso");

        Assert.Equal(@"{\rtf1\ansi{\*\userprops{\propname Client}\proptype30{\staticval Contoso}}{\*\docvar {Mode}{Draft}}\pard Body\par}", editor.ToRtf());
        RtfUserProperty property = Assert.Single(editor.ToDocument().UserProperties);
        Assert.Equal("Client", property.Name);
        Assert.Equal("Contoso", property.StaticValue);
    }

    [Fact]
    public void SetXmlNamespace_Replaces_Adds_And_Removes_Metadata_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\*\xmlnstbl{\xmlns1 old;}{\xmlns2 remove;}{\xmlns1 duplicate;}}{\info{\title Keep}}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetXmlNamespace(1, "urn:new {ns} ż");
        editor.SetXmlNamespace(3, "urn:add");
        editor.RemoveXmlNamespace(2);

        const string expected = @"{\rtf1\ansi{\*\xmlnstbl{\xmlns1 urn:new \{ns\} \u380?;}{\xmlns3 urn:add;}}{\info{\title Keep}}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Collection(
            read.XmlNamespaces,
            xmlNamespace => {
                Assert.Equal(1, xmlNamespace.Id);
                Assert.Equal("urn:new {ns} ż", xmlNamespace.Uri);
            },
            xmlNamespace => {
                Assert.Equal(3, xmlNamespace.Id);
                Assert.Equal("urn:add", xmlNamespace.Uri);
            });
        Assert.Equal("Keep", read.Properties.Title);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetXmlNamespace_Creates_And_Removes_Namespace_Table() {
        const string rtf = @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\info{\title Keep}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetXmlNamespace(7, "urn:created");

        Assert.Equal(@"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\*\xmlnstbl{\xmlns7 urn:created;}}{\info{\title Keep}}\pard Body\par}", editor.ToRtf());
        RtfXmlNamespace xmlNamespace = Assert.Single(editor.ToDocument().XmlNamespaces);
        Assert.Equal(7, xmlNamespace.Id);
        Assert.Equal("urn:created", xmlNamespace.Uri);

        editor.RemoveXmlNamespace(7);

        Assert.Equal(rtf, editor.ToRtf());
        Assert.Empty(editor.ToDocument().XmlNamespaces);
    }

    [Fact]
    public void SetFont_Replaces_Adds_And_Removes_Font_Table_Entries_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\fonttbl{\f0\fswiss Calibri;}{\f1\froman Old;}{\f1 Duplicate;}}{\info{\title Keep}}\pard\f1 Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetFont(new RtfFont(1, "New {Font} ż") {
            Family = RtfFontFamily.Modern,
            Charset = 238,
            Pitch = 1,
            CodePage = 1250,
            Bias = 0,
            Panose = "020F0502020204030204",
            NonTaggedName = "New Font",
            AlternateName = "Fallback",
            Embedding = new RtfFontEmbedding {
                Type = RtfEmbeddedFontType.TrueType,
                FileCodePage = 1250,
                FileName = "NewFont.ttf",
                Data = new byte[] { 0x01, 0x02, 0xFF }
            }
        });
        editor.SetFont(2, "Added");
        editor.RemoveFont(0);

        const string expected = @"{\rtf1\ansi{\fonttbl{\f1\fmodern\fcharset238\fprq1\cpg1250\fbias0{\*\panose 020F0502020204030204}{\*\fname New Font}{\*\fontemb\fttruetype{\*\fontfile\cpg1250 NewFont.ttf} 0102ff} New \{Font\} \u380?{\*\falt Fallback};}{\f2 Added;}}{\info{\title Keep}}\pard\f1 Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Collection(
            read.Fonts,
            font => {
                Assert.Equal(1, font.Id);
                Assert.Equal("New {Font} ż", font.Name);
                Assert.Equal(RtfFontFamily.Modern, font.Family);
                Assert.Equal(238, font.Charset);
                Assert.Equal(1, font.Pitch);
                Assert.Equal(1250, font.CodePage);
                Assert.Equal(0, font.Bias);
                Assert.Equal("020F0502020204030204", font.Panose);
                Assert.Equal("New Font", font.NonTaggedName);
                Assert.Equal("Fallback", font.AlternateName);
                Assert.NotNull(font.Embedding);
                Assert.Equal(RtfEmbeddedFontType.TrueType, font.Embedding!.Type);
                Assert.Equal(1250, font.Embedding.FileCodePage);
                Assert.Equal("NewFont.ttf", font.Embedding.FileName);
                Assert.Equal(new byte[] { 0x01, 0x02, 0xFF }, font.Embedding.Data);
            },
            font => {
                Assert.Equal(2, font.Id);
                Assert.Equal("Added", font.Name);
            });
        Assert.Equal("Keep", read.Properties.Title);
        Assert.Contains(@"\pard\f1 Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetFont_Creates_And_Removes_Font_Table_Before_Metadata() {
        const string rtf = @"{\rtf1\ansi{\info{\title Keep}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetFont(new RtfFont(0, "Calibri") {
            Family = RtfFontFamily.Swiss,
            Charset = 0
        });

        Assert.Equal(@"{\rtf1\ansi{\fonttbl{\f0\fswiss\fcharset0 Calibri;}}{\info{\title Keep}}\pard Body\par}", editor.ToRtf());
        RtfFont font = Assert.Single(editor.ToDocument().Fonts);
        Assert.Equal(0, font.Id);
        Assert.Equal("Calibri", font.Name);
        Assert.Equal(RtfFontFamily.Swiss, font.Family);
        Assert.Equal(0, font.Charset);

        editor.RemoveFont(0);

        Assert.Equal(rtf, editor.ToRtf());
        Assert.Equal("Calibri", Assert.Single(editor.ToDocument().Fonts).Name);
    }

    [Fact]
    public void SetStyleName_Renames_Adds_Deduplicates_And_Removes_Styles_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\stylesheet{\s1\sbasedon0\snext1\b Old;}{\*\cs2\additive Link;}{\s1 Duplicate;}}\pard\s1 Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetStyleName(1, "Heading {One} ż");
        editor.SetStyleName(3, "Added", RtfStyleKind.Character);
        editor.RemoveStyle(2, RtfStyleKind.Character);

        const string expected = @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\stylesheet{\s1\sbasedon0\snext1\b Heading \{One\} \u380?;}{\*\cs3 Added;}}\pard\s1 Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Collection(
            read.Styles,
            style => {
                Assert.Equal(1, style.Id);
                Assert.Equal(RtfStyleKind.Paragraph, style.Kind);
                Assert.Equal("Heading {One} ż", style.Name);
                Assert.Equal(0, style.BasedOnStyleId);
                Assert.Equal(1, style.NextStyleId);
                Assert.True(style.Bold);
            },
            style => {
                Assert.Equal(3, style.Id);
                Assert.Equal(RtfStyleKind.Character, style.Kind);
                Assert.Equal("Added", style.Name);
            });
        Assert.Contains(@"\pard\s1 Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetStyleName_Creates_And_Removes_Stylesheet_Before_Revision_Table() {
        const string rtf = @"{\rtf1\ansi{\*\revtbl{Alice;}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetStyleName(9, "Table Grid", RtfStyleKind.Table);

        Assert.Equal(@"{\rtf1\ansi{\stylesheet{\*\ts9 Table Grid;}}{\*\revtbl{Alice;}}\pard Body\par}", editor.ToRtf());
        RtfStyle style = Assert.Single(editor.ToDocument().Styles);
        Assert.Equal(9, style.Id);
        Assert.Equal(RtfStyleKind.Table, style.Kind);
        Assert.Equal("Table Grid", style.Name);

        editor.RemoveStyle(9, RtfStyleKind.Table);

        Assert.Equal(rtf, editor.ToRtf());
        Assert.Empty(editor.ToDocument().Styles);
    }

    [Fact]
    public void SetRevisionAuthor_Replaces_Adds_And_Removes_Authors_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\*\revtbl{Alice;}{Bob;}{Remove;}}{\*\rsidtbl\rsidroot7}\pard\revised\revauth1 Body \'80\revised0\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetRevisionAuthor(1, "Bób {Two}");
        editor.SetRevisionAuthor(3, "Dana");
        editor.RemoveRevisionAuthor(2);

        const string expected = @"{\rtf1\ansi{\*\revtbl{Alice;}{B\u243?b \{Two\};}{Dana;}}{\*\rsidtbl\rsidroot7}\pard\revised\revauth1 Body \'80\revised0\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Collection(
            read.RevisionAuthors,
            author => Assert.Equal("Alice", author.Name),
            author => Assert.Equal("Bób {Two}", author.Name),
            author => Assert.Equal("Dana", author.Name));
        Assert.Equal(7, read.RevisionRootSaveId);
        Assert.Contains(@"\pard\revised\revauth1 Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetRevisionAuthor_Creates_And_Removes_Revision_Table_Before_SaveIds() {
        const string rtf = @"{\rtf1\ansi{\*\rsidtbl\rsidroot7}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetRevisionAuthor(0, "Alice");
        editor.SetRevisionAuthor(1, "Bob");

        Assert.Equal(@"{\rtf1\ansi{\*\revtbl{Alice;}{Bob;}}{\*\rsidtbl\rsidroot7}\pard Body\par}", editor.ToRtf());
        Assert.Collection(
            editor.ToDocument().RevisionAuthors,
            author => Assert.Equal("Alice", author.Name),
            author => Assert.Equal("Bob", author.Name));

        editor.RemoveRevisionAuthor(1);
        editor.RemoveRevisionAuthor(0);

        Assert.Equal(rtf, editor.ToRtf());
        Assert.Empty(editor.ToDocument().RevisionAuthors);
    }

    [Fact]
    public void SetFileReference_Replaces_Adds_And_Removes_Metadata_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\*\filetbl{\file\fid0\frelative18\fvalidntfs Old.docx}{\file\fid1\fvalidmac Remove.doc}{\file\fid0 Duplicate.docx}}{\*\xmlnstbl{\xmlns1 urn:keep;}}{\info{\title Keep}}\pard Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetFileReference(new RtfFileReference(0, @"C:\New {file} ż.docx") {
            RelativePathStart = 3,
            OperatingSystemNumber = 42,
            Sources = RtfFileSources.Ntfs | RtfFileSources.Network
        });
        editor.SetFileReference(new RtfFileReference(2, @"\\Server\Share\Added.docx") {
            Sources = RtfFileSources.Network
        });
        editor.RemoveFileReference(1);

        const string expected = @"{\rtf1\ansi{\*\filetbl{\file\fid0\frelative3\fosnum42\fvalidntfs\fnetwork C:\\New \{file\} \u380?.docx}{\file\fid2\fnetwork \\\\Server\\Share\\Added.docx}}{\*\xmlnstbl{\xmlns1 urn:keep;}}{\info{\title Keep}}\pard Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument(RtfLoadOptions.CreateCompatibilityProfile());
        Assert.Collection(
            read.FileReferences,
            file => {
                Assert.Equal(0, file.Id);
                Assert.Equal(@"C:\New {file} ż.docx", file.Path);
                Assert.Equal(3, file.RelativePathStart);
                Assert.Equal(42, file.OperatingSystemNumber);
                Assert.Equal(RtfFileSources.Ntfs | RtfFileSources.Network, file.Sources);
            },
            file => {
                Assert.Equal(2, file.Id);
                Assert.Equal(@"\\Server\Share\Added.docx", file.Path);
                Assert.Null(file.RelativePathStart);
                Assert.Null(file.OperatingSystemNumber);
                Assert.Equal(RtfFileSources.Network, file.Sources);
            });
        Assert.Equal("urn:keep", Assert.Single(read.XmlNamespaces).Uri);
        Assert.Equal("Keep", read.Properties.Title);
        Assert.Contains(@"Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetFileReference_Creates_And_Removes_File_Table() {
        const string rtf = @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\*\xmlnstbl{\xmlns1 urn:keep;}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetFileReference(new RtfFileReference(4, "created.docx") {
            Sources = RtfFileSources.Dos
        });

        Assert.Equal(@"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\*\filetbl{\file\fid4\fvaliddos created.docx}}{\*\xmlnstbl{\xmlns1 urn:keep;}}\pard Body\par}", editor.ToRtf());
        RtfFileReference file = Assert.Single(editor.ToDocument(RtfLoadOptions.CreateCompatibilityProfile()).FileReferences);
        Assert.Equal(4, file.Id);
        Assert.Equal("created.docx", file.Path);
        Assert.Equal(RtfFileSources.Dos, file.Sources);

        editor.RemoveFileReference(4);

        Assert.Equal(rtf, editor.ToRtf());
        Assert.Empty(editor.ToDocument().FileReferences);
    }

    [Fact]
    public void SetColor_Replaces_Adds_And_Removes_Color_Table_Entries_Without_Normalizing_Body() {
        const string rtf = @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\colortbl;\red1\green2\blue3;\red4\green5\blue6\caccenttwo\cshade25;}{\stylesheet{\s1\cf1 Style;}}\pard\cf1 Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetColor(1, new RtfColor(10, 20, 30) {
            ThemeColor = RtfThemeColor.AccentOne,
            Tint = 40
        });
        editor.SetColor(3, 7, 8, 9);
        editor.RemoveColor(2);

        const string expected = @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\colortbl;\red10\green20\blue30\caccentone\ctint40;\red7\green8\blue9;}{\stylesheet{\s1\cf1 Style;}}\pard\cf1 Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Collection(
            read.Colors,
            color => {
                Assert.Equal(10, color.Red);
                Assert.Equal(20, color.Green);
                Assert.Equal(30, color.Blue);
                Assert.Equal(RtfThemeColor.AccentOne, color.ThemeColor);
                Assert.Equal(40, color.Tint);
                Assert.Null(color.Shade);
            },
            color => {
                Assert.Equal(7, color.Red);
                Assert.Equal(8, color.Green);
                Assert.Equal(9, color.Blue);
                Assert.Null(color.ThemeColor);
            });
        Assert.Contains(@"\pard\cf1 Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void SetColor_Creates_And_Removes_Color_Table_Before_Stylesheet() {
        const string rtf = @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\stylesheet{\s1 Style;}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.SetColor(1, new RtfColor(68, 114, 196) {
            ThemeColor = RtfThemeColor.Hyperlink,
            Shade = 25
        });

        Assert.Equal(@"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}{\colortbl;\red68\green114\blue196\chyperlink\cshade25;}{\stylesheet{\s1 Style;}}\pard Body\par}", editor.ToRtf());
        RtfColor color = Assert.Single(editor.ToDocument().Colors);
        Assert.Equal(68, color.Red);
        Assert.Equal(114, color.Green);
        Assert.Equal(196, color.Blue);
        Assert.Equal(RtfThemeColor.Hyperlink, color.ThemeColor);
        Assert.Equal(25, color.Shade);

        editor.RemoveColor(1);

        Assert.Equal(rtf, editor.ToRtf());
        Assert.Empty(editor.ToDocument().Colors);
    }

    [Fact]
    public void RevisionSaveIds_Update_Root_Add_Remove_And_Preserve_Body() {
        const string rtf = @"{\rtf1\ansi{\*\rsidtbl\rsidroot7\rsid15\rsid1024\rsid15}{\info{\title Keep}}\pard\pararsid20 Body \'80\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.RevisionRootSaveId(9);
        editor.AddRevisionSaveId(2048);
        editor.AddRevisionSaveId(15);
        editor.RemoveRevisionSaveId(1024);

        const string expected = @"{\rtf1\ansi{\*\rsidtbl\rsidroot9\rsid15\rsid2048}{\info{\title Keep}}\pard\pararsid20 Body \'80\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Equal(9, read.RevisionRootSaveId);
        Assert.Equal(new[] { 15, 2048 }, read.RevisionSaveIds);
        Assert.Equal("Keep", read.Properties.Title);
        Assert.Contains(@"\pararsid20 Body \'80", editor.ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void RevisionSaveIds_Create_And_Remove_Rsid_Table() {
        const string rtf = @"{\rtf1\ansi{\*\revtbl{Alice;}}\pard Body\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.RevisionRootSaveId(7);
        editor.AddRevisionSaveId(15);

        Assert.Equal(@"{\rtf1\ansi{\*\revtbl{Alice;}}{\*\rsidtbl\rsidroot7\rsid15}\pard Body\par}", editor.ToRtf());
        RtfDocument read = editor.ToDocument();
        Assert.Equal(7, read.RevisionRootSaveId);
        Assert.Equal(new[] { 15 }, read.RevisionSaveIds);
        Assert.Equal("Alice", Assert.Single(read.RevisionAuthors).Name);

        editor.RevisionRootSaveId(null);
        editor.RemoveRevisionSaveId(15);

        Assert.Equal(rtf, editor.ToRtf());
        RtfDocument removed = editor.ToDocument();
        Assert.Null(removed.RevisionRootSaveId);
        Assert.Empty(removed.RevisionSaveIds);
    }

    [Fact]
    public void AddParagraph_Preserves_Existing_Syntax_And_Escapes_Text() {
        const string rtf = @"{\rtf1\ansi{\*\unknown Keep}{\pict\pngblip\bin3 abc}\pard Existing\par}";

        RtfLosslessEditor editor = RtfDocument.Parse(rtf).EditLossless();
        editor.AddParagraph(@"Next {\line} ż");

        const string expected = @"{\rtf1\ansi{\*\unknown Keep}{\pict\pngblip\bin3 abc}\pard Existing\par\pard Next \{\\line\} \u380?\par}";
        Assert.Equal(expected, editor.ToRtf());

        RtfDocument read = editor.ToDocument();
        Assert.Collection(
            read.Paragraphs,
            paragraph => Assert.Equal("Existing", paragraph.ToPlainText()),
            paragraph => Assert.Equal(@"Next {\line} ż", paragraph.ToPlainText()));
        Assert.IsType<RtfImage>(read.Blocks[0]);
    }

    [Fact]
    public void SaveLossless_Writes_Edited_Rtf_To_Stream_And_File_Without_Normalizing_Untouched_Bytes() {
        byte[] sourceBytes = new byte[] {
            123, 92, 114, 116, 102, 49, 92, 97, 110, 115, 105, 123, 92, 42, 92, 117, 110, 107, 110, 111, 119, 110, 32, 0x80, 125,
            92, 112, 97, 114, 100, 32, 79, 108, 100, 92, 112, 97, 114, 125
        };
        string outputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".rtf");

        try {
            using var input = new MemoryStream(sourceBytes);
            RtfLosslessEditor editor = RtfDocument.Load(input).EditLossless();
            editor.ReplaceAll("Old", "New");

            using var output = new MemoryStream();
            editor.Save(output);
            editor.Save(outputPath);

            byte[] expected = new byte[] {
                123, 92, 114, 116, 102, 49, 92, 97, 110, 115, 105, 123, 92, 42, 92, 117, 110, 107, 110, 111, 119, 110, 32, 0x80, 125,
                92, 112, 97, 114, 100, 32, 78, 101, 119, 92, 112, 97, 114, 125
            };
            Assert.Equal(expected, editor.ToBytes());
            Assert.Equal(expected, output.ToArray());
            Assert.Equal(expected, File.ReadAllBytes(outputPath));
        } finally {
            if (File.Exists(outputPath)) {
                File.Delete(outputPath);
            }
        }
    }
}
