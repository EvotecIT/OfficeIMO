using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void ReadOnlySettingsReadDefaultTypographyAndObserveLiveStyleChanges() {
            using WordDocument original = WordDocument.Create();
            original.Settings.FontSize = OfficeLength.Points(26);
            original.Settings.Language = "pl-PL";
            using var source = new MemoryStream(original.ToBytes());
            using WordDocument document = WordDocument.Load(source, new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });

            var styles = document._wordprocessingDocument.MainDocumentPart!.StyleDefinitionsPart!;
            Assert.Equal(26, document.Settings.FontSize?.ToPoints());
            Assert.Equal("pl-PL", document.Settings.Language);
            Assert.False(styles.IsRootElementLoaded);

            var liveStyles = document._wordprocessingDocument.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            liveStyles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.FontSize!.Val = "56";
            Assert.Equal(28, document.Settings.FontSize?.ToPoints());
        }

        [Fact]
        public void DefaultTypographySurvivesAddingATableStyle() {
            using WordDocument document = WordDocument.Create();
            document.Settings.FontSize = OfficeLength.Points(26);
            _ = document._wordprocessingDocument;
            document.AddTable(1, 1);
            using var saved = new MemoryStream(document.ToBytes());
            using WordDocument reopened = WordDocument.Load(saved);
            Assert.Equal(26, reopened.Settings.FontSize?.ToPoints());
        }

        [Fact]
        public void Test_CreatingDocumentWithSettings() {
            string filePath = Path.Combine(_directoryWithFiles, "CreatingDocumentWithSettings.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {

                Assert.True(document.CompatibilitySettings.CompatibilityMode == WordCompatibilityMode.Word2013);

                document.Settings.ProtectionPassword = "Test";

                Assert.True(document.Settings.ProtectionType == WordDocumentProtectionType.ReadOnly);

                Assert.True(document.Settings.Language == "en-US");

                document.Settings.Language = "pl-PL";

                Assert.True(document.Settings.Language == "pl-PL");

                document.Settings.SetBackgroundColor(Color.BlueViolet);

                Assert.True(document.Settings.BackgroundColor == OfficeColor.Parse("8A2BE2"));

                document.Settings.ZoomPercentage = 150;

                Assert.True(document.Settings.ZoomPercentage == 150);

                Assert.True(document.Settings.UpdateFieldsOnOpen == false);

                document.Settings.UpdateFieldsOnOpen = true;

                Assert.True(document.Settings.UpdateFieldsOnOpen == true);

                Assert.True(document.Settings.FontSize?.ToPoints() == 11); // default value

                document.Settings.FontSize = global::OfficeIMO.OfficeLength.Points(30);

                Assert.True(document.Settings.FontSize?.ToPoints() == 30);

                Assert.True(document.Settings.FontSizeComplexScript?.ToPoints() == 11);

                document.Settings.FontSizeComplexScript = global::OfficeIMO.OfficeLength.Points(20);

                Assert.True(document.Settings.FontSizeComplexScript?.ToPoints() == 20);

                // those are default values
                Assert.Equal(OfficeTheme.Default.Fonts.Body.Family, document.Settings.FontFamily);
                Assert.Equal(OfficeTheme.Default.Fonts.Body.Family, document.Settings.FontFamilyHighAnsi);

                document.Settings.FontFamily = "Courier New";

                Assert.True(document.Settings.FontFamily == "Courier New");
                Assert.True(document.Settings.FontFamilyEastAsia == "Courier New");
                Assert.True(document.Settings.FontFamilyComplexScript == "Courier New");
                Assert.True(document.Settings.FontFamilyHighAnsi == "Courier New");

                document.Settings.FontFamilyHighAnsi = "Arial";
                Assert.True(document.Settings.FontFamilyHighAnsi == "Arial");
                Assert.True(document.Settings.FontFamily == "Courier New");
                Assert.True(document.Settings.FontFamilyEastAsia == "Courier New");
                Assert.True(document.Settings.FontFamilyComplexScript == "Courier New");

                document.Settings.FontFamily = "Times New Roman";
                Assert.True(document.Settings.FontFamily == "Times New Roman");
                Assert.True(document.Settings.FontFamilyHighAnsi == "Times New Roman");
                Assert.True(document.Settings.FontFamilyEastAsia == "Times New Roman");
                Assert.True(document.Settings.FontFamilyComplexScript == "Times New Roman");

                document.Settings.FontFamilyHighAnsi = "Arial";
                Assert.True(document.Settings.FontFamilyHighAnsi == "Arial");
                Assert.True(document.Settings.FontFamily == "Times New Roman");
                Assert.True(document.Settings.FontFamilyEastAsia == "Times New Roman");
                Assert.True(document.Settings.FontFamilyComplexScript == "Times New Roman");

                document.Settings.FontFamilyEastAsia = null!;
                Assert.True(document.Settings.FontFamilyEastAsia == null);

                document.Settings.FontFamilyComplexScript = null!;
                Assert.True(document.Settings.FontFamilyComplexScript == null);

                document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2003;
                Assert.True(document.CompatibilitySettings.CompatibilityMode == WordCompatibilityMode.Word2003);

                Assert.True(document.Settings.ReadOnlyRecommended == false);
                document.Settings.ReadOnlyRecommended = true;
                Assert.True(document.Settings.ReadOnlyRecommended == true);
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatingDocumentWithSettings.docx"))) {
                Assert.True(document.CompatibilitySettings.CompatibilityMode == WordCompatibilityMode.Word2003);
                document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2007;
                Assert.True(document.CompatibilitySettings.CompatibilityMode == WordCompatibilityMode.Word2007);

                Assert.True(document.Settings.FontFamilyHighAnsi == "Arial");
                Assert.True(document.Settings.Language == "pl-PL");

                document.Settings.Language = "en-US";

                Assert.True(document.Settings.Language == "en-US");

                Assert.True(document.Settings.ProtectionType == WordDocumentProtectionType.ReadOnly);

                document.Settings.RemoveProtection();

                Assert.True(document.Settings.BackgroundColor == OfficeColor.Parse("8A2BE2"));

                document.Settings.SetBackgroundColor(OfficeColor.Parse("FFA07A"));

                Assert.True(document.Settings.ZoomPercentage == 150);

                document.Settings.ZoomPercentage = 100;

                Assert.True(document.Settings.ZoomPercentage == 100);

                Assert.True(document.Settings.UpdateFieldsOnOpen == true);

                document.Settings.UpdateFieldsOnOpen = false;

                Assert.True(document.Settings.FontSizeComplexScript?.ToPoints() == 20);
                Assert.True(document.Settings.FontSize?.ToPoints() == 30);
                Assert.True(document.Settings.FontFamily == "Times New Roman");

                document.Settings.FontFamilyHighAnsi = "Abadi";

                Assert.True(document.Settings.ReadOnlyRecommended == true);
                document.Settings.ReadOnlyRecommended = false;
                Assert.True(document.Settings.ReadOnlyRecommended == false);
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatingDocumentWithSettings.docx"))) {
                Assert.True(document.CompatibilitySettings.CompatibilityMode == WordCompatibilityMode.Word2007);
                document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
                Assert.True(document.CompatibilitySettings.CompatibilityMode == WordCompatibilityMode.Word2010);

                Assert.True(document.Settings.FontFamilyHighAnsi == "Abadi");
                Assert.True(document.Settings.FontFamily == "Times New Roman");

                Assert.True(document.Settings.ProtectionType == null);
                Assert.True(document.Settings.BackgroundColor == OfficeColor.Parse("FFA07A"));
                Assert.True(document.Settings.ZoomPercentage == 100);
                Assert.True(document.Settings.UpdateFieldsOnOpen == false);

                Assert.True(document.Settings.ReadOnlyRecommended == false);

                Assert.True(document.Settings.FinalDocument == false);
                document.Settings.FinalDocument = true;
                Assert.True(document.Settings.FinalDocument == true);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatingDocumentWithSettings.docx"))) {

                Assert.True(document.CompatibilitySettings.CompatibilityMode == WordCompatibilityMode.Word2010);
                document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.None;
                Assert.True(document.CompatibilitySettings.CompatibilityMode == WordCompatibilityMode.None);

                document.Settings.ZoomPreset = WordZoomPreset.BestFit;

                Assert.True(document.Settings.ZoomPreset == WordZoomPreset.BestFit);

                document.Settings.ZoomPreset = WordZoomPreset.FullPage;

                Assert.True(document.Settings.ZoomPreset == WordZoomPreset.FullPage);

                document.Settings.ZoomPreset = WordZoomPreset.None;

                Assert.True(document.Settings.ZoomPreset == WordZoomPreset.None);

                document.Settings.ZoomPreset = WordZoomPreset.TextFit;

                Assert.True(document.Settings.ZoomPreset == WordZoomPreset.TextFit);

                Assert.True(document.Settings.FinalDocument == true);
                document.Settings.FinalDocument = false;
                Assert.True(document.Settings.FinalDocument == false);

                document.Save();
            }
        }

        [Fact]
        public void Test_Protection_ReadOnlyRecommended() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_ReadOnlyRecommended.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test ReadOnlyRecommended");
                document.Settings.ReadOnlyRecommended = true;
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Settings.ReadOnlyRecommended == true);
            }
        }

        [Fact]
        public void Test_Protection_FinalDocument() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_FinalDocument.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test FinalDocument");
                document.Settings.FinalDocument = true;
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Settings.FinalDocument == true);
            }
        }

        [Theory]
        [InlineData("1", true)]
        [InlineData("0", false)]
        [InlineData(null!, false)]
        public void Test_FinalDocument_CustomPropertyValues(string? value, bool expected) {
            string filePath = Path.Combine(_directoryWithFiles, $"Test_FinalDocument_Value_{expected}.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test FinalDocument values");
                if (value != null) {
                    document.CustomProperties.Add("_MarkAsFinal", new WordCustomProperty(value));
                }
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Settings.FinalDocument == expected);
            }
        }

        [Fact]
        public void Test_Protection_ReadOnlyEnforced() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_ReadOnlyEnforced.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test ReadOnlyEnforced");
                document.Settings.ProtectionPassword = "Test123";
                document.Settings.ProtectionType = WordDocumentProtectionType.Comments;
                document.Settings.ProtectionPassword = "UpdatedProtection";
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Settings.ProtectionType == WordDocumentProtectionType.ReadOnly);
                document.Settings.RemoveProtection();
                Assert.Null(document.Settings.ProtectionType);
            }
            using (WordDocument document = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly })) {
                Assert.Throws<IOException>(() => document.Settings.ProtectionPassword = "ReadOnlyProtection");
            }
        }
    }
}
