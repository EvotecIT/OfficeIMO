using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void ConditionalFormattingLifecycle_AuthorsSchemaLexicalNamesAndChildOrder() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Schema");
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Source = ExcelConditionalFormattingSource.Office2010Extension,
                Range = "A1:A3",
                Type = ExcelConditionalFormatType.Expression,
                Formulas = new[] { "A1>0" },
                DifferentialFillColor = OfficeColor.Parse("#FFC000")
            });
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Source = ExcelConditionalFormattingSource.Office2010Extension,
                Range = "B1:B3",
                Type = ExcelConditionalFormatType.IconSet,
                IconSet = ExcelIconSet.ThreeStars,
                IconSetCustom = true,
                IconSetThresholds = new[] {
                    new ExcelConditionalIconSetThreshold { Type = ExcelConditionalFormatThresholdType.Percent, Value = "0" },
                    new ExcelConditionalIconSetThreshold { Type = ExcelConditionalFormatThresholdType.Percent, Value = "33" },
                    new ExcelConditionalIconSetThreshold { Type = ExcelConditionalFormatThresholdType.Percent, Value = "67" }
                },
                CustomIcons = new[] {
                    new ExcelConditionalFormatIcon { IconSet = ExcelIconSet.ThreeSymbols, IconId = 0 },
                    new ExcelConditionalFormatIcon { IconSet = ExcelIconSet.ThreeSymbols, IconId = 1 },
                    new ExcelConditionalFormatIcon { IconSet = ExcelIconSet.ThreeSymbols, IconId = 2 }
                }
            });

            using var saved = SdkPackageSnapshot.Open(document);
            Worksheet savedWorksheet = saved.Worksheet("Schema").Worksheet;
            X14.ConditionalFormattingRule expression = savedWorksheet
                .Descendants<X14.ConditionalFormattingRule>()
                .Single(rule => rule.Type?.InnerText == "expression");
            Assert.True(expression.ChildElements.ToList().FindIndex(child => child is Xm.Formula) <
                expression.ChildElements.ToList().FindIndex(child => child is X14.DifferentialType));
            X14.IconSet iconSet = savedWorksheet.Descendants<X14.IconSet>().Single();
            Assert.Equal("3Stars", iconSet.GetAttribute("iconSet", string.Empty).Value);
            Assert.All(iconSet.Elements<X14.ConditionalFormattingIcon>(), icon =>
                Assert.Equal("3Symbols", icon.GetAttribute("iconSet", string.Empty).Value));
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void ConditionalFormattingLifecycle_RejectsStaleSnapshotsAndInvalidTypeConversions() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Rules");
            var firstRule = new ConditionalFormattingRule(new Formula("A1>0")) {
                Type = ConditionalFormatValues.Expression,
                Priority = 1
            };
            var secondRule = new ConditionalFormattingRule(new Formula("A1<0")) {
                Type = ConditionalFormatValues.Expression,
                Priority = 2
            };
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "Rules", worksheet =>
                worksheet.Append(new ConditionalFormatting(firstRule, secondRule) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A3" }
                }));
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Rules");
            ExcelConditionalFormat current = sheet.GetConditionalFormattingRules().Single(rule => rule.Priority == 1);
            ExcelConditionalFormat stale = sheet.GetConditionalFormattingRules().Single(rule => rule.Priority == 1);
            current.Range = "B1:B3";
            sheet.UpdateConditionalFormattingRule(current);
            stale.Range = "C1:C3";
            Assert.Throws<InvalidOperationException>(() => sheet.UpdateConditionalFormattingRule(stale));
            Assert.Equal("A1:A3", sheet.GetConditionalFormattingRules().Single(rule => rule.Priority == 2).Range);

            ExcelConditionalFormat detached = sheet.GetConditionalFormattingRules().Single(rule => rule.Priority == 2);
            sheet.ClearConditionalFormatting();
            Assert.Throws<InvalidOperationException>(() => sheet.RemoveConditionalFormattingRule(detached));

            ExcelConditionalFormat top = sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Range = "D1:D3",
                Type = ExcelConditionalFormatType.Top10,
                TopBottomRank = 1
            });
            top.Type = ExcelConditionalFormatType.Expression;
            Assert.Throws<ArgumentException>(() => sheet.UpdateConditionalFormattingRule(top));
            top.Type = null;
            Assert.Throws<ArgumentException>(() => sheet.UpdateConditionalFormattingRule(top));
            Assert.Throws<ArgumentException>(() => sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Range = "E1:E3",
                Type = ExcelConditionalFormatType.CellIs,
                Operator = ExcelConditionalFormattingOperator.Between,
                Formulas = new[] { "1" }
            }));
        }

        [Fact]
        public void ConditionalFormattingLifecycle_VisualEditsPreserveImportedThemeAndUnknownMarkup() {
            const string vendorNamespace = "urn:officeimo:test:conditional-visual";
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Imported");
            var minimum = new X14.ConditionalFormattingValueObject();
            minimum.SetAttribute(new OpenXmlAttribute("type", string.Empty, "autoMin"));
            var maximum = new X14.ConditionalFormattingValueObject();
            maximum.SetAttribute(new OpenXmlAttribute("type", string.Empty, "autoMax"));
            var themeColor = new X14.FillColor { Theme = 4U, Tint = 0.25D };
            var dataBar = new X14.DataBar(minimum, maximum, themeColor) {
                MinLength = 10,
                MaxLength = 90,
                ShowValue = true
            };
            dataBar.SetAttribute(new OpenXmlAttribute("v", "profile", vendorNamespace, "retained"));
            var importedRule = new X14.ConditionalFormattingRule(dataBar) {
                Type = ConditionalFormatValues.DataBar,
                Priority = 1,
                Id = "{8C23A8FB-C99C-4607-BA26-4363664ACED3}"
            };
            var standardColor = new DocumentFormat.OpenXml.Spreadsheet.Color { Theme = 5U, Tint = -0.15D };
            var standardDataBar = new DataBar(
                new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Min },
                new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Max },
                standardColor) { ShowValue = true };
            standardDataBar.SetAttribute(new OpenXmlAttribute("v", "profile", vendorNamespace, "standard-retained"));
            var standardRule = new ConditionalFormattingRule(standardDataBar) {
                Type = ConditionalFormatValues.DataBar,
                Priority = 2
            };
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "Imported", worksheet => {
                worksheet.Append(new WorksheetExtensionList(
                    new WorksheetExtension(new X14.ConditionalFormattings(
                        new X14.ConditionalFormatting(importedRule, new Xm.ReferenceSequence("A1:A3")))) {
                        Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                    }));
                worksheet.InsertBefore(new ConditionalFormatting(
                    standardRule) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "B1:B3" }
                }, worksheet.GetFirstChild<WorksheetExtensionList>());
            });
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Imported");

            ExcelConditionalFormat imported = sheet.GetConditionalFormattingRules()
                .Single(rule => rule.Source == ExcelConditionalFormattingSource.Office2010Extension);
            Assert.Null(imported.DataBarColor);
            imported.DataBarMaximumLength = 80;
            sheet.UpdateConditionalFormattingRule(imported);
            ExcelConditionalFormat importedStandard = sheet.GetConditionalFormattingRules()
                .Single(rule => rule.Source == ExcelConditionalFormattingSource.Standard);
            Assert.Null(importedStandard.DataBarColor);
            importedStandard.DataBarShowValue = false;
            sheet.UpdateConditionalFormattingRule(importedStandard);

            using var saved = SdkPackageSnapshot.Open(document);
            Worksheet savedWorksheet = saved.Worksheet("Imported").Worksheet;
            X14.DataBar savedDataBar = Assert.Single(savedWorksheet.Descendants<X14.ConditionalFormattingRule>()
                .Single(rule => rule.Id?.Value == "{8C23A8FB-C99C-4607-BA26-4363664ACED3}").Elements<X14.DataBar>());
            Assert.Equal((uint)80, savedDataBar.MaxLength!.Value);
            Assert.Equal("retained", savedDataBar.GetAttribute("profile", vendorNamespace).Value);
            X14.FillColor savedThemeColor = savedDataBar.GetFirstChild<X14.FillColor>()!;
            Assert.Equal((uint)4, savedThemeColor.Theme!.Value);
            Assert.Equal(0.25D, savedThemeColor.Tint!.Value);
            DataBar savedStandardDataBar = Assert.Single(savedWorksheet.Elements<ConditionalFormatting>()
                .SelectMany(owner => owner.Elements<ConditionalFormattingRule>()).Single().Elements<DataBar>());
            Assert.False(savedStandardDataBar.ShowValue!.Value);
            Assert.Equal("standard-retained", savedStandardDataBar.GetAttribute("profile", vendorNamespace).Value);
            DocumentFormat.OpenXml.Spreadsheet.Color savedStandardColor = savedStandardDataBar.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Color>()!;
            Assert.Equal((uint)5, savedStandardColor.Theme!.Value);
            Assert.Equal(-0.15D, savedStandardColor.Tint!.Value);
        }

        [Fact]
        public void ConditionalFormattingLifecycle_VisualEditsPreserveTintedAndMixedColorKinds() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("MixedColors");

            var standardBarColor = new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FF112233", Tint = 0.2D };
            var standardBar = new DataBar(
                new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Min },
                new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Max },
                standardBarColor) { ShowValue = true };
            var standardBarRule = new ConditionalFormattingRule(standardBar) {
                Type = ConditionalFormatValues.DataBar,
                Priority = 1
            };

            var standardScaleRgb = new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FFFF0000", Tint = -0.1D };
            var standardScaleTheme = new DocumentFormat.OpenXml.Spreadsheet.Color { Theme = 4U, Tint = 0.3D };
            var standardScaleEnd = new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FF00FF00" };
            var standardScale = new ColorScale(
                new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Min },
                new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Percentile, Val = "50" },
                new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Max },
                standardScaleRgb,
                standardScaleTheme,
                standardScaleEnd);
            var standardScaleRule = new ConditionalFormattingRule(standardScale) {
                Type = ConditionalFormatValues.ColorScale,
                Priority = 2
            };

            X14.ConditionalFormattingValueObject NewExtensionThreshold(string type, string value) {
                var threshold = new X14.ConditionalFormattingValueObject(new Xm.Formula(value));
                threshold.SetAttribute(new OpenXmlAttribute("type", string.Empty, type));
                return threshold;
            }
            var extensionBarColor = new X14.FillColor { Rgb = "FF445566", Tint = -0.2D };
            var extensionBar = new X14.DataBar(
                NewExtensionThreshold("autoMin", "0"),
                NewExtensionThreshold("autoMax", "0"),
                extensionBarColor) { MinLength = 10U, MaxLength = 90U, ShowValue = true };
            var extensionBarRule = new X14.ConditionalFormattingRule(extensionBar) {
                Type = ConditionalFormatValues.DataBar,
                Priority = 3,
                Id = "{15AD5EA4-67B6-475D-BF93-3B57814E4BB0}"
            };
            var extensionScaleRgb = new X14.Color { Rgb = "FF0000FF", Tint = 0.15D };
            var extensionScaleTheme = new X14.Color { Theme = 5U, Tint = -0.25D };
            var extensionScaleEnd = new X14.Color { Rgb = "FFFFFF00" };
            var extensionScale = new X14.ColorScale(
                NewExtensionThreshold("autoMin", "0"),
                NewExtensionThreshold("percentile", "50"),
                NewExtensionThreshold("autoMax", "0"),
                extensionScaleRgb,
                extensionScaleTheme,
                extensionScaleEnd);
            var extensionScaleRule = new X14.ConditionalFormattingRule(extensionScale) {
                Type = ConditionalFormatValues.ColorScale,
                Priority = 4,
                Id = "{7838BFCD-70E6-4D78-B426-9D1223287AE1}"
            };
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "MixedColors", worksheet => {
                worksheet.Append(
                    new ConditionalFormatting(standardBarRule) {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A3" }
                    },
                    new ConditionalFormatting(standardScaleRule) {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "B1:B3" }
                    });
                worksheet.Append(new WorksheetExtensionList(
                    new WorksheetExtension(new X14.ConditionalFormattings(
                        new X14.ConditionalFormatting(extensionBarRule, new Xm.ReferenceSequence("C1:C3")),
                        new X14.ConditionalFormatting(extensionScaleRule, new Xm.ReferenceSequence("D1:D3")))) {
                            Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                        }));
            });
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "MixedColors");

            IReadOnlyList<ExcelConditionalFormat> rules = sheet.GetConditionalFormattingRules();
            ExcelConditionalFormat standardBarInfo = rules.Single(rule => rule.Range == "A1:A3");
            ExcelConditionalFormat standardScaleInfo = rules.Single(rule => rule.Range == "B1:B3");
            ExcelConditionalFormat extensionBarInfo = rules.Single(rule => rule.Range == "C1:C3");
            ExcelConditionalFormat extensionScaleInfo = rules.Single(rule => rule.Range == "D1:D3");
            Assert.Equal(new OfficeColor?[] { OfficeColor.Parse("#FF0000"), null, OfficeColor.Parse("#00FF00") }, standardScaleInfo.ColorScaleColors);
            Assert.Equal(new OfficeColor?[] { OfficeColor.Parse("#0000FF"), null, OfficeColor.Parse("#FFFF00") }, extensionScaleInfo.ColorScaleColors);

            standardBarInfo.DataBarShowValue = false;
            standardScaleInfo.ColorScaleThresholds[1].Value = "60";
            extensionBarInfo.DataBarMaximumLength = 80U;
            extensionScaleInfo.ColorScaleThresholds[1].Value = "60";
            sheet.UpdateConditionalFormattingRule(standardBarInfo);
            sheet.UpdateConditionalFormattingRule(standardScaleInfo);
            sheet.UpdateConditionalFormattingRule(extensionBarInfo);
            sheet.UpdateConditionalFormattingRule(extensionScaleInfo);

            using (var saved = SdkPackageSnapshot.Open(document)) {
                Worksheet savedWorksheet = saved.Worksheet("MixedColors").Worksheet;
                DocumentFormat.OpenXml.Spreadsheet.Color savedStandardBarColor = savedWorksheet.Descendants<DataBar>().Single()
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Color>()!;
                DocumentFormat.OpenXml.Spreadsheet.Color[] savedStandardScale = savedWorksheet.Descendants<ColorScale>().Single()
                    .Elements<DocumentFormat.OpenXml.Spreadsheet.Color>().ToArray();
                X14.FillColor savedExtensionBarColor = savedWorksheet.Descendants<X14.DataBar>().Single().GetFirstChild<X14.FillColor>()!;
                X14.Color[] savedExtensionScale = savedWorksheet.Descendants<X14.ColorScale>().Single().Elements<X14.Color>().ToArray();
                Assert.Equal(0.2D, savedStandardBarColor.Tint!.Value);
                Assert.Equal(-0.1D, savedStandardScale[0].Tint!.Value);
                Assert.Equal((uint)4, savedStandardScale[1].Theme!.Value);
                Assert.Equal(0.3D, savedStandardScale[1].Tint!.Value);
                Assert.Equal(-0.2D, savedExtensionBarColor.Tint!.Value);
                Assert.Equal(0.15D, savedExtensionScale[0].Tint!.Value);
                Assert.Equal((uint)5, savedExtensionScale[1].Theme!.Value);
                Assert.Equal(-0.25D, savedExtensionScale[1].Tint!.Value);
            }

            // A theme slot reads back as null, so assigning the same accent is an explicit choice and drops the tint.
            standardScaleInfo.ColorScaleColors = new OfficeColor?[] { OfficeColor.Parse("#FF0000"), OfficeColor.Accent1, OfficeColor.Parse("#00FF00") };
            sheet.UpdateConditionalFormattingRule(standardScaleInfo);
            using (var saved = SdkPackageSnapshot.Open(document)) {
                DocumentFormat.OpenXml.Spreadsheet.Color[] savedStandardScale = saved.Worksheet("MixedColors").Worksheet.Descendants<ColorScale>().Single()
                    .Elements<DocumentFormat.OpenXml.Spreadsheet.Color>().ToArray();
                Assert.Equal(-0.1D, savedStandardScale[0].Tint!.Value);
                Assert.Equal((uint)4, savedStandardScale[1].Theme!.Value);
                Assert.Null(savedStandardScale[1].Tint);
            }
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void ConditionalFormattingLifecycle_StylesApplyBordersAndCanBeCleared() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Styles");
            ExcelConditionalFormat rule = sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Range = "A1",
                Type = ExcelConditionalFormatType.Expression,
                Formulas = new[] { "A1>0" },
                DifferentialFillColor = OfficeColor.Parse("#FFC000")
            });
            rule.DifferentialFillColor = null;
            rule.DifferentialBorder = new ExcelCellBorderInfo(
                left: ExcelBorderSideInfo.FromArgb("Thin", "FFFF0000"));
            sheet.UpdateConditionalFormattingRule(rule);

            ExcelConditionalFormat bordered = Assert.Single(sheet.GetConditionalFormattingRules());
            Assert.Null(bordered.DifferentialFillColor);
            Assert.Equal("thin", bordered.DifferentialBorder!.Left!.Style, ignoreCase: true);
            Assert.Equal("FFFF0000", bordered.DifferentialBorder.Left.ColorArgb);
            bordered.DifferentialBorder = null;
            sheet.UpdateConditionalFormattingRule(bordered);
            ExcelConditionalFormat cleared = Assert.Single(sheet.GetConditionalFormattingRules());
            Assert.Null(cleared.DifferentialFormatId);
            Assert.Null(cleared.DifferentialBorder);

            ExcelConditionalFormat invalid = sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Range = "B1",
                Type = ExcelConditionalFormatType.Expression,
                Formulas = new[] { "B1>0" }
            });
            invalid.DifferentialBorder = new ExcelCellBorderInfo(
                left: new ExcelBorderSideInfo("unsupported-border"));
            Assert.Throws<ArgumentException>(() => sheet.UpdateConditionalFormattingRule(invalid));
            Assert.Null(sheet.GetConditionalFormattingRules().Single(item => item.Range == "B1").DifferentialBorder);
        }

        [Fact]
        public void ConditionalFormattingLifecycle_PartialClearTranslatesFormulaAnchors() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Anchors");
            var standard = new ConditionalFormattingRule(new Formula("A1>0")) {
                Type = ConditionalFormatValues.Expression,
                Priority = 1
            };
            var extension = new X14.ConditionalFormattingRule(new Xm.Formula("A1<0")) {
                Type = ConditionalFormatValues.Expression,
                Priority = 2,
                Id = "{21649510-B00F-47B0-88FB-34E65C996A32}"
            };
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "Anchors", worksheet => {
                worksheet.Append(new ConditionalFormatting(standard) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A3 C1:C3" }
                });
                worksheet.Append(new WorksheetExtensionList(
                    new WorksheetExtension(new X14.ConditionalFormattings(
                        new X14.ConditionalFormatting(extension, new Xm.ReferenceSequence("A1:A3 C1:C3")))) {
                        Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                    }));
            });
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Anchors");

            sheet.ClearConditionalFormatting("A1:A3");

            IReadOnlyList<ExcelConditionalFormat> rules = sheet.GetConditionalFormattingRules();
            Assert.Equal(2, rules.Count);
            Assert.All(rules, rule => Assert.Equal("C1:C3", rule.Range));
            Assert.Equal("C1>0", rules.Single(rule => rule.Source == ExcelConditionalFormattingSource.Standard).Formulas.Single());
            Assert.Equal("C1<0", rules.Single(rule => rule.Source == ExcelConditionalFormattingSource.Office2010Extension).Formulas.Single());
        }

        [Fact]
        public void ConditionalFormattingLifecycle_FeatureReportCountsRulesInsideSharedOwners() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Imported");
            var extensionOwner = new X14.ConditionalFormatting(
                new X14.ConditionalFormattingRule(new Xm.Formula("A1=1")) {
                    Type = ConditionalFormatValues.Expression,
                    Priority = 3,
                    Id = "{569D66B8-A1BC-4D07-9E68-86C5D7EC5B8A}"
                },
                new X14.ConditionalFormattingRule(new Xm.Formula("A1=2")) {
                    Type = ConditionalFormatValues.Expression,
                    Priority = 4,
                    Id = "{FB80FE64-771C-45F8-842A-C449CBEDC7CE}"
                },
                new Xm.ReferenceSequence("A1:A3"));
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "Imported", worksheet => {
                worksheet.Append(new ConditionalFormatting(
                    new ConditionalFormattingRule(new Formula("A1>0")) { Type = ConditionalFormatValues.Expression, Priority = 1 },
                    new ConditionalFormattingRule(new Formula("A1<0")) { Type = ConditionalFormatValues.Expression, Priority = 2 }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A3" }
                });
                worksheet.Append(new WorksheetExtensionList(
                    new WorksheetExtension(new X14.ConditionalFormattings(extensionOwner)) {
                        Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                    }));
            });
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Imported");

            ExcelFeatureFinding feature = Assert.Single(document.InspectFeatures().FindFeatures("Conditional formatting"));
            Assert.Equal(4, feature.Count);
            Assert.Equal(4, sheet.GetConditionalFormattingRules().Count);
        }
    }
}
