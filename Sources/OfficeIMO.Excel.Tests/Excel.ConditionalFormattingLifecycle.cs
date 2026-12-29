using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void ConditionalFormattingLifecycle_UsesTheOwnerOfASelectedCompatibilityRule() {
            using var package = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").Cell("A1").Value(1);
                document.Save(package);
            }

            const string partName = "xl/worksheets/sheet1.xml";
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = zip.GetEntry(partName)!;
                XElement worksheet;
                using (Stream input = entry.Open()) worksheet = XElement.Load(input);
                XNamespace main = worksheet.Name.Namespace;
                worksheet.SetAttributeValue(XNamespace.Xmlns + "x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
                XElement Rule(string formula) => new XElement(main + "cfRule", new XAttribute("type", "expression"),
                    new XAttribute("priority", 1), new XElement(main + "formula", formula));
                XElement Alternate(XElement chosen, XElement fallback) => new XElement(mc + "AlternateContent",
                    new XElement(mc + "Choice", new XAttribute("Requires", "x14"), chosen),
                    new XElement(mc + "Fallback", fallback));
                worksheet.Add(Alternate(
                    new XElement(main + "conditionalFormatting", new XAttribute("sqref", "A2"), Alternate(Rule("1=1"), Rule("2=2"))),
                    new XElement(main + "conditionalFormatting", new XAttribute("sqref", "D2"), Rule("3=3"))));
                entry.Delete();
                using Stream output = zip.CreateEntry(partName).Open();
                worksheet.Save(output, SaveOptions.DisableFormatting);
            }

            package.Position = 0;
            using var edited = new MemoryStream();
            using (var document = ExcelDocument.Load(package)) {
                ExcelSheet sheet = document.Sheets[0];
                ExcelConditionalFormat rule = Assert.Single(sheet.GetConditionalFormattingRules());
                Assert.Equal(new[] { "1=1" }, rule.Formulas);
                rule.Range = "B2";
                sheet.UpdateConditionalFormattingRule(rule);
                Assert.Equal("B2", Assert.Single(sheet.GetConditionalFormattingRules()).Range);

                sheet.CloneConditionalFormattingRule(rule, "C4", priority: 2);
                sheet.InsertRows(2, 1);
                Assert.Equal(new[] { "B3", "C5" }, sheet.GetConditionalFormattingRules().Select(ruleInfo => ruleInfo.Range).OrderBy(range => range, StringComparer.Ordinal).ToArray());
                sheet.RemoveConditionalFormattingRule(sheet.GetConditionalFormattingRules().Single(ruleInfo => ruleInfo.Range == "B3"));
                Assert.Equal("C5", Assert.Single(sheet.GetConditionalFormattingRules()).Range);
                document.Save(edited);
            }

            edited.Position = 0;
            using var savedPackage = new ZipArchive(edited, ZipArchiveMode.Read);
            using Stream part = savedPackage.GetEntry(partName)!.Open();
            XElement saved = XElement.Load(part);
            XNamespace schema = saved.Name.Namespace;
            XElement wrapper = Assert.Single(saved.Elements(mc + "AlternateContent"));
            XElement inactive = Assert.Single(wrapper.Element(mc + "Fallback")!.Elements(schema + "conditionalFormatting"));
            Assert.Equal("D2", (string?)inactive.Attribute("sqref"));
            Assert.Equal("3=3", Assert.Single(inactive.Descendants(schema + "formula")).Value);
            XElement[] selected = wrapper.Element(mc + "Choice")!.Elements(schema + "conditionalFormatting").ToArray();
            Assert.Equal(new[] { "B3", "C5" }, selected.Select(owner => (string?)owner.Attribute("sqref")).ToArray());
            Assert.Equal("2=2", Assert.Single(selected[0].Descendants(schema + "formula")).Value);
            XElement cloned = Assert.Single(selected[1].Element(mc + "AlternateContent")!.Element(mc + "Choice")!.Elements(schema + "cfRule"));
            Assert.Equal("2", (string?)cloned.Attribute("priority"));
            Assert.Equal("1=1", Assert.Single(cloned.Elements(schema + "formula")).Value);
        }

        [Fact]
        public void ConditionalFormattingLifecycle_UnifiesStandardAndOfficeExtensionRules() {
            string path = Path.Combine(_directoryWithFiles, "ConditionalFormattingLifecycle.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row - 2);

                ExcelConditionalFormat extension = sheet.AddConditionalFormattingRule(
                    new ExcelConditionalFormat {
                        Source = ExcelConditionalFormattingSource.Office2010Extension,
                        Range = "A1:A3",
                        Type = ExcelConditionalFormatType.DataBar,
                        Priority = 2,
                        DataBarColor = OfficeColor.Parse("#4472C4"),
                        DataBarBorderColor = OfficeColor.Parse("#203864"),
                        DataBarNegativeColor = OfficeColor.Parse("#C00000"),
                        DataBarAxisColor = OfficeColor.Parse("#000000"),
                        DataBarMinimumLength = 5,
                        DataBarMaximumLength = 95,
                        DataBarBorder = true,
                        DataBarGradient = false,
                        DataBarDirection = ExcelDataBarDirection.LeftToRight,
                        DataBarAxisPosition = ExcelDataBarAxisPosition.Middle,
                        DataBarThresholds = new[] {
                            new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.AutoMinimum },
                            new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.AutoMaximum }
                        }
                    });
                ExcelConditionalFormat standard = sheet.AddConditionalFormattingRule(
                    new ExcelConditionalFormat {
                        Range = "A1:A3",
                        Type = ExcelConditionalFormatType.Expression,
                        Priority = 1,
                        StopIfTrue = true,
                        Formulas = new[] { "A1<0" }
                    });

                IReadOnlyList<ExcelConditionalFormat> rules = sheet.GetConditionalFormattingRules("A1:A3");
                Assert.Equal(2, rules.Count);
                ExcelConditionalFormat inspectedExtension = Assert.Single(rules, item =>
                    item.Source == ExcelConditionalFormattingSource.Office2010Extension);
                Assert.Equal(ExcelConditionalFormatType.DataBar, inspectedExtension.Type);
                Assert.Equal(OfficeColor.Parse("#4472C4"), inspectedExtension.DataBarColor);
                Assert.Equal(OfficeColor.Parse("#C00000"), inspectedExtension.DataBarNegativeColor);
                Assert.Equal((uint)5, inspectedExtension.DataBarMinimumLength);
                Assert.Equal(ExcelDataBarAxisPosition.Middle, inspectedExtension.DataBarAxisPosition);

                // Excel shows no bars or icons when a letter of this id has another case.
                Assert.Equal("{78C0D931-6437-407d-A8EE-F0AAD7539E65}",
                    Assert.Single(sheet.SdkWorksheetPart().Worksheet.Elements<WorksheetExtensionList>().Single().Elements<WorksheetExtension>()).Uri!.Value);

                extension.Range = "B1:B3";
                extension.DataBarMaximumLength = 90;
                sheet.UpdateConditionalFormattingRule(extension);
                ExcelConditionalFormat clone = sheet.CloneConditionalFormattingRule(extension, "C1:C3");
                sheet.ReorderConditionalFormattingRules(new[] { extension, clone, standard });
                Assert.Equal(1, extension.Priority);
                Assert.Equal(2, clone.Priority);
                Assert.Equal(3, standard.Priority);
                Assert.Equal(new[] { 1, 2, 3 }, sheet.GetConditionalFormattingRules()
                    .Select(item => item.Priority)
                    .OrderBy(priority => priority));
                Assert.NotEqual(extension.ExtensionId, clone.ExtensionId);

                ExcelFeatureFinding feature = Assert.Single(document.InspectFeatures().FindFeatures("Conditional formatting"));
                Assert.Equal(OfficeFeatureSupportLevel.Editable, feature.SupportLevel);
                Assert.Equal(3, feature.Count);

                OfficeImageExportResult rendered = sheet.Range("B1:B3").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png });
                OfficeDiagnostic approximation = Assert.Single(rendered.Diagnostics, item =>
                    item.Code == ExcelImageExportDiagnosticCodes.ConditionalExtensionApproximation);
                Assert.Equal(OfficeDiagnosticSeverity.Information, approximation.Severity);
                Assert.Equal(OfficeConversionLossKind.Approximation, approximation.LossKind);

                sheet.RemoveConditionalFormattingRule(standard);
                document.Save();
            }

            using (var document = ExcelDocument.Load(path)) {
                ExcelSheet sheet = document.Sheets[0];
                IReadOnlyList<ExcelConditionalFormat> rules = sheet.GetConditionalFormattingRules();
                Assert.Equal(2, rules.Count);
                Assert.All(rules, item => Assert.Equal(ExcelConditionalFormattingSource.Office2010Extension, item.Source));
                Assert.Equal(new[] { "B1:B3", "C1:C3" }, rules.OrderBy(item => item.Priority).Select(item => item.Range));
                Assert.All(rules, item => Assert.Equal((uint)90, item.DataBarMaximumLength));
                Assert.Empty(document.ValidateDocument());
                sheet.ClearConditionalFormatting("B1:B3");
                Assert.Single(sheet.GetConditionalFormattingRules());
                sheet.ClearConditionalFormatting();
                Assert.Empty(sheet.GetConditionalFormattingRules());
            }
        }

        [Fact]
        public void ConditionalFormattingLifecycle_PreservesImportedUnknownMarkupDuringUpdateAndClone() {
            string path = Path.Combine(_directoryWithFiles, "ConditionalFormattingUnknownRoundTrip.xlsx");
            const string vendorNamespace = "urn:officeimo:test:conditional-formatting";
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Imported");
                var unknown = new OpenXmlUnknownElement("v", "state", vendorNamespace);
                unknown.SetAttribute(new OpenXmlAttribute("mode", string.Empty, "retained"));
                var importedRule = new X14.ConditionalFormattingRule(
                    new Xm.Formula("A1>0"),
                    new X14.ExtensionList(unknown)) {
                    Type = ConditionalFormatValues.Expression,
                    Priority = 7,
                    Id = "{E98C471C-34A0-47B6-B139-7623F7B48D76}"
                };
                importedRule.SetAttribute(new OpenXmlAttribute("v", "owner", vendorNamespace, "producer"));
                var importedContainer = new X14.ConditionalFormatting(
                    importedRule,
                    new Xm.ReferenceSequence("A1:A2"));
                importedContainer.SetAttribute(new OpenXmlAttribute("v", "container", vendorNamespace, "retained-owner"));
                using ExcelDocument document = ReloadWithWorksheetEdit(created, "Imported", worksheet => worksheet.Append(
                    new WorksheetExtensionList(
                        new WorksheetExtension(new X14.ConditionalFormattings(importedContainer)) {
                            Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                        })));
                ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Imported");

                ExcelConditionalFormat imported = Assert.Single(sheet.GetConditionalFormattingRules());
                Assert.True(imported.HasPreservedUnknownMarkup);
                imported.Range = "B1:B2";
                imported.Priority = 1;
                imported.Formulas = new[] { "B1>0" };
                sheet.UpdateConditionalFormattingRule(imported);
                ExcelConditionalFormat clone = sheet.CloneConditionalFormattingRule(imported, "C1:C2", priority: 2);
                Assert.True(clone.HasPreservedUnknownMarkup);
                document.Save(path);
            }

            using SpreadsheetDocument package = SpreadsheetDocument.Open(path, false);
            Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
            X14.ConditionalFormattingRule[] rules = worksheet.Descendants<X14.ConditionalFormattingRule>().ToArray();
            Assert.Equal(2, rules.Length);
            Assert.Equal(new[] { "B1:B2", "C1:C2" }, worksheet.Descendants<X14.ConditionalFormatting>()
                .Select(item => item.GetFirstChild<Xm.ReferenceSequence>()!.Text));
            Assert.Equal(new[] { "B1>0", "B1>0" }, rules.Select(item => item.GetFirstChild<Xm.Formula>()!.Text));
            Assert.All(rules, item => Assert.Equal("producer", item.GetAttribute("owner", vendorNamespace).Value));
            Assert.All(worksheet.Descendants<X14.ConditionalFormatting>(), item =>
                Assert.Equal("retained-owner", item.GetAttribute("container", vendorNamespace).Value));
            Assert.All(rules, item => Assert.Equal("retained", item.Descendants<OpenXmlUnknownElement>()
                .Single(element => element.LocalName == "state")
                .GetAttribute("mode", string.Empty).Value));
        }

        [Fact]
        public void ConditionalFormattingLifecycle_RejectsUnknownAuthoredTypesButEditsImportedTypes() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authored = created.AddSheet("Imported");

            Assert.Throws<ArgumentException>(() => authored.AddConditionalFormattingRule(
                new ExcelConditionalFormat {
                    Range = "A1",
                    Type = null
                }));
            Assert.Empty(authored.GetConditionalFormattingRules());

            var importedRule = new X14.ConditionalFormattingRule {
                Priority = 1,
                Id = "{9AD8DD4D-C1D1-4978-93D7-A92C6B3C20A1}"
            };
            importedRule.SetAttribute(new OpenXmlAttribute("type", string.Empty, "futureRule"));
            var importedContainer = new X14.ConditionalFormatting(
                importedRule,
                new Xm.ReferenceSequence("A1"));
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "Imported", worksheet =>
                worksheet.Append(new WorksheetExtensionList(
                    new WorksheetExtension(new X14.ConditionalFormattings(importedContainer)) {
                        Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                    })));
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Imported");

            ExcelConditionalFormat imported = Assert.Single(sheet.GetConditionalFormattingRules());
            Assert.Null(imported.Type);
            imported.Range = "B2";
            imported.Priority = 2;
            sheet.UpdateConditionalFormattingRule(imported);

            using var saved = SdkPackageSnapshot.Open(document);
            X14.ConditionalFormatting savedContainer = saved.Worksheet("Imported").Worksheet
                .Descendants<X14.ConditionalFormatting>().Single();
            X14.ConditionalFormattingRule savedRule = savedContainer.Elements<X14.ConditionalFormattingRule>().Single();
            Assert.Equal("futureRule", savedRule.GetAttribute("type", string.Empty).Value);
            Assert.Equal("B2", savedContainer.GetFirstChild<Xm.ReferenceSequence>()!.Text);
            Assert.Equal(2, savedRule.Priority!.Value);
        }

        [Fact]
        public void ConditionalFormattingLifecycle_ClearPreservesUnrelatedWorksheetExtensions() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Extensions").AddConditionalFormattingRule(new ExcelConditionalFormat {
                Source = ExcelConditionalFormattingSource.Office2010Extension,
                Range = "A1",
                Type = ExcelConditionalFormatType.Expression,
                Formulas = new[] { "A1>0" }
            });
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "Extensions", worksheet => {
                WorksheetExtensionList extensions = worksheet.GetFirstChild<WorksheetExtensionList>()!;
                var unrelated = new WorksheetExtension { Uri = "{FA4B2191-6B46-40F0-8D7F-1039A67097C9}" };
                unrelated.SetAttribute(new OpenXmlAttribute("v", "state", "urn:officeimo:test:extension", "retained"));
                extensions.Append(unrelated);
            });
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Extensions");

            sheet.ClearConditionalFormatting();

            using var saved = SdkPackageSnapshot.Open(document);
            WorksheetExtension retained = Assert.Single(
                saved.Worksheet("Extensions").Worksheet.GetFirstChild<WorksheetExtensionList>()!
                    .Elements<WorksheetExtension>());
            Assert.Equal("{FA4B2191-6B46-40F0-8D7F-1039A67097C9}", retained.Uri?.Value);
            Assert.Equal("retained", retained.GetAttribute("state", "urn:officeimo:test:extension").Value);
        }

        [Fact]
        public void ConditionalFormattingLifecycle_LegacyXlsRejectsOfficeExtensionRulesInsteadOfDroppingThem() {
            AssertNativeXlsSaveNotSupported("Office 2010 conditional formatting extension rules", (_, sheet) => {
                sheet.Cell(1, 1).Value(1);
                sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Source = ExcelConditionalFormattingSource.Office2010Extension,
                    Range = "A1",
                    Type = ExcelConditionalFormatType.Expression,
                    Formulas = new[] { "A1>0" }
                });
            });
        }

        [Fact]
        public void ConditionalFormattingLifecycle_AuthorsOfficeExtensionColorScalesAndCustomIcons() {
            string path = Path.Combine(_directoryWithFiles, "ConditionalFormattingExtensionVisuals.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Visuals");
                for (int row = 1; row <= 4; row++) sheet.Cell(row, 1).Value(row);

                sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Source = ExcelConditionalFormattingSource.Office2010Extension,
                    Range = "A1:A4",
                    Type = ExcelConditionalFormatType.ColorScale,
                    ColorScaleThresholds = new[] {
                        new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Minimum },
                        new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Percentile, Value = "50" },
                        new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Maximum }
                    },
                    ColorScaleColors = new OfficeColor?[] { OfficeColor.Parse("#F8696B"), OfficeColor.Parse("#FFEB84"), OfficeColor.Parse("#63BE7B") }
                });
                sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Source = ExcelConditionalFormattingSource.Office2010Extension,
                    Range = "A1:A4",
                    Type = ExcelConditionalFormatType.IconSet,
                    IconSet = ExcelIconSet.ThreeStars,
                    IconSetCustom = true,
                    IconSetShowValue = false,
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
                document.Save();
            }

            using (var document = ExcelDocument.Load(path)) {
                IReadOnlyList<ExcelConditionalFormat> rules = document.Sheets[0].GetConditionalFormattingRules();
                ExcelConditionalFormat scale = Assert.Single(rules, item => item.Type == ExcelConditionalFormatType.ColorScale);
                Assert.Equal(3, scale.ColorScaleColors.Count);
                Assert.Equal("50", scale.ColorScaleThresholds[1].Value);
                ExcelConditionalFormat icons = Assert.Single(rules, item => item.Type == ExcelConditionalFormatType.IconSet);
                Assert.True(icons.IconSetCustom);
                Assert.False(icons.IconSetShowValue);
                Assert.Equal(3, icons.CustomIcons.Count);
                IReadOnlyList<OfficeOpenXmlValidationError> validation = document.ValidateDocument();
                Assert.True(validation.Count == 0, string.Join(Environment.NewLine, validation));
            }
        }

        [Fact]
        public void ConditionalFormattingLifecycle_CommonEditsPreserveUnprojectedVisualsAndValidateBeforeMutation() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Imported");
            var firstThreshold = new X14.ConditionalFormattingValueObject();
            firstThreshold.SetAttribute(new OpenXmlAttribute("type", string.Empty, "autoMin"));
            var secondThreshold = new X14.ConditionalFormattingValueObject();
            secondThreshold.SetAttribute(new OpenXmlAttribute("type", string.Empty, "autoMax"));
            var themeFill = new X14.FillColor { Theme = 4U, Tint = 0.25D };
            themeFill.SetAttribute(new OpenXmlAttribute("v", "profile", "urn:officeimo:test:conditional-formatting", "theme"));
            var dataBar = new X14.DataBar(firstThreshold, secondThreshold, themeFill) {
                MinLength = 10,
                MaxLength = 90,
                ShowValue = true
            };
            var importedRule = new X14.ConditionalFormattingRule(dataBar) {
                Type = ConditionalFormatValues.DataBar,
                Priority = 1,
                Id = "{55ED4312-5798-4510-89B8-2D917154423B}"
            };
            var importedContainer = new X14.ConditionalFormatting(
                importedRule,
                new Xm.ReferenceSequence("A1:A2"));
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "Imported", worksheet =>
                worksheet.Append(new WorksheetExtensionList(
                    new WorksheetExtension(new X14.ConditionalFormattings(importedContainer)) {
                        Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                    })));
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Imported");
            X14.ConditionalFormatting SavedContainer(SdkPackageSnapshot snapshot) =>
                snapshot.Worksheet("Imported").Worksheet.Descendants<X14.ConditionalFormatting>().Single();
            string importedVisual;
            using (var before = SdkPackageSnapshot.Open(document)) {
                importedVisual = SavedContainer(before).Descendants<X14.DataBar>().Single().OuterXml;
            }

            ExcelConditionalFormat imported = Assert.Single(sheet.GetConditionalFormattingRules());
            Assert.Null(imported.DataBarColor);
            imported.Range = "B1:B2";
            sheet.UpdateConditionalFormattingRule(imported);
            using (var updated = SdkPackageSnapshot.Open(document)) {
                X14.ConditionalFormatting container = SavedContainer(updated);
                Assert.Equal(importedVisual, container.Descendants<X14.DataBar>().Single().OuterXml);
                Assert.Equal("B1:B2", container.GetFirstChild<Xm.ReferenceSequence>()!.Text);
            }

            imported.Range = "C1:C2";
            imported.DataBarMaximumLength = 101;
            Assert.ThrowsAny<ArgumentException>(() => sheet.UpdateConditionalFormattingRule(imported));
            using (var rejected = SdkPackageSnapshot.Open(document)) {
                X14.ConditionalFormatting container = SavedContainer(rejected);
                Assert.Equal("B1:B2", container.GetFirstChild<Xm.ReferenceSequence>()!.Text);
                Assert.Equal((uint)90, container.Descendants<X14.DataBar>().Single().MaxLength!.Value);
            }
        }

        [Fact]
        public void ConditionalFormattingLifecycle_RangeUpdateSplitsSharedImportedOwners() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Imported");
            var first = new ConditionalFormattingRule(new Formula("A1>0")) {
                Type = ConditionalFormatValues.Expression,
                Priority = 1
            };
            var second = new ConditionalFormattingRule(new Formula("A1<0")) {
                Type = ConditionalFormatValues.Expression,
                Priority = 2
            };
            using ExcelDocument document = ReloadWithWorksheetEdit(created, "Imported", worksheet =>
                worksheet.Append(new ConditionalFormatting(first, second) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1:A3" }
                }));
            ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Imported");

            ExcelConditionalFormat moved = sheet.GetConditionalFormattingRules()
                .Single(rule => rule.Priority == 1);
            moved.Range = "B1:B3";
            sheet.UpdateConditionalFormattingRule(moved);

            IReadOnlyList<ExcelConditionalFormat> rules = sheet.GetConditionalFormattingRules();
            Assert.Equal("B1:B3", rules.Single(rule => rule.Priority == 1).Range);
            Assert.Equal("A1:A3", rules.Single(rule => rule.Priority == 2).Range);
            Assert.Equal(2, sheet.SdkWorksheetPart().Worksheet.Elements<ConditionalFormatting>().Count());
        }

        [Fact]
        public void ConditionalFormattingLifecycle_AuthorsStandardAndInlineExtensionDifferentialStyles() {
            string path = Path.Combine(_directoryWithFiles, "ConditionalFormattingDifferentialStyles.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Styles");
                sheet.Cell(1, 1).Value(1);
                sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Range = "A1",
                    Type = ExcelConditionalFormatType.Expression,
                    Formulas = new[] { "A1>0" },
                    DifferentialFillColor = OfficeColor.Parse("#FFC000"),
                    DifferentialFontColor = OfficeColor.Parse("#9C0006"),
                    DifferentialFontBold = true
                });
                sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Source = ExcelConditionalFormattingSource.Office2010Extension,
                    Range = "A1",
                    Type = ExcelConditionalFormatType.Expression,
                    Formulas = new[] { "A1<0" },
                    DifferentialFillColor = OfficeColor.Parse("#C6EFCE"),
                    DifferentialFontColor = OfficeColor.Parse("#006100"),
                    DifferentialFontItalic = true
                });
                document.Save();
            }

            using (var document = ExcelDocument.Load(path)) {
                IReadOnlyList<ExcelConditionalFormat> rules = document.Sheets[0].GetConditionalFormattingRules();
                ExcelConditionalFormat standard = Assert.Single(rules, rule => rule.Source == ExcelConditionalFormattingSource.Standard);
                Assert.NotNull(standard.DifferentialFormatId);
                Assert.Equal(OfficeColor.Parse("#FFC000"), standard.DifferentialFillColor);
                Assert.Equal(OfficeColor.Parse("#9C0006"), standard.DifferentialFontColor);
                Assert.True(standard.DifferentialFontBold);
                ExcelConditionalFormat extension = Assert.Single(rules, rule => rule.Source == ExcelConditionalFormattingSource.Office2010Extension);
                Assert.Null(extension.DifferentialFormatId);
                Assert.Equal(OfficeColor.Parse("#C6EFCE"), extension.DifferentialFillColor);
                Assert.Equal(OfficeColor.Parse("#006100"), extension.DifferentialFontColor);
                Assert.True(extension.DifferentialFontItalic);
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ConditionalFormattingLifecycle_PreservesExplicitFontOffValues(bool officeExtension) {
            string path = Path.Combine(_directoryWithFiles,
                officeExtension ? "ConditionalFontOffExtension.xlsx" : "ConditionalFontOffStandard.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Styles");
                sheet.Cell(1, 1).Value(1);
                ExcelConditionalFormat authored = sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Source = officeExtension
                        ? ExcelConditionalFormattingSource.Office2010Extension
                        : ExcelConditionalFormattingSource.Standard,
                    Range = "A1",
                    Type = ExcelConditionalFormatType.CellIs,
                    Operator = ExcelConditionalFormattingOperator.GreaterThan,
                    Formulas = new[] { "0" },
                    DifferentialFontBold = false,
                    DifferentialFontItalic = false,
                    DifferentialFontStrikethrough = false,
                    DifferentialFontUnderline = false,
                    DifferentialFontName = "Liberation Serif",
                    DifferentialFontSize = global::OfficeIMO.OfficeLength.Pixels(46D / 3D)
                });
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(11.5D), authored.DifferentialFontSize);
                foreach (global::OfficeIMO.OfficeLength size in new[] {
                    global::OfficeIMO.OfficeLength.Points(1),
                    global::OfficeIMO.OfficeLength.Inches(0.25D),
                    global::OfficeIMO.OfficeLength.Points(409)
                }) {
                    authored.DifferentialFontSize = size;
                    sheet.UpdateConditionalFormattingRule(authored);
                    Assert.Equal(size, Assert.Single(sheet.GetConditionalFormattingRules()).DifferentialFontSize);
                }
                authored.DifferentialFontSize = global::OfficeIMO.OfficeLength.Pixels(46D / 3D);
                sheet.UpdateConditionalFormattingRule(authored);
                ExcelConditionalFormat clone = sheet.CloneConditionalFormattingRule(authored, "B1");
                Assert.Equal(authored.DifferentialFontSize, clone.DifferentialFontSize);
                sheet.RemoveConditionalFormattingRule(clone);
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, false)) {
                WorkbookPart workbook = package.WorkbookPart!;
                Worksheet worksheet = workbook.WorksheetParts.Single().Worksheet;
                Font nativeFont = officeExtension
                    ? worksheet.Descendants<X14.DifferentialType>().Single().Font!
                    : workbook.WorkbookStylesPart!.Stylesheet!.DifferentialFormats!
                        .Elements<DifferentialFormat>().ElementAt(checked((int)worksheet
                            .Descendants<ConditionalFormattingRule>().Single().FormatId!.Value)).Font!;
                Assert.Equal(11.5D, nativeFont.FontSize!.Val!.Value);
            }

            using (var document = ExcelDocument.Load(path)) {
                ExcelConditionalFormat rule = Assert.Single(document.Sheets[0].GetConditionalFormattingRules());
                Assert.False(rule.DifferentialFontBold);
                Assert.False(rule.DifferentialFontItalic);
                Assert.False(rule.DifferentialFontStrikethrough);
                Assert.False(rule.DifferentialFontUnderline);
                Assert.Equal("Liberation Serif", rule.DifferentialFontName);
                Assert.Equal(11.5D, rule.DifferentialFontSize?.ToPoints());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Theory]
        [InlineData(false, OfficeTextDecorationStyle.Double)]
        [InlineData(true, OfficeTextDecorationStyle.DoubleAccounting)]
        public void ConditionalFormattingLifecycle_PreservesExactUnderline(bool extension, OfficeTextDecorationStyle style) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Styles");
            sheet.Cell(1, 1).Value(1);
            var rule = new ExcelConditionalFormat {
                Source = extension ? ExcelConditionalFormattingSource.Office2010Extension : ExcelConditionalFormattingSource.Standard,
                Range = "A1", Type = ExcelConditionalFormatType.CellIs, Operator = ExcelConditionalFormattingOperator.GreaterThan, Formulas = new[] { "0" }
            };
            rule.DifferentialFontUnderlineStyle(style).DifferentialFontUnderline(true);
            sheet.AddConditionalFormattingRule(rule);
            using var saved = new MemoryStream(document.ToBytes());
            using var reopened = ExcelDocument.Load(saved);
            var restored = Assert.Single(reopened.Sheets[0].GetConditionalFormattingRules());
            Assert.Equal(style, restored.DifferentialFontUnderlineStyle);
            restored.DifferentialFontUnderline = false;
            Assert.Equal(OfficeTextDecorationStyle.None, restored.DifferentialFontUnderlineStyle);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ConditionalFormattingLifecycle_PreservesStrikeOnlyStyle(bool officeExtension) {
            string path = Path.Combine(_directoryWithFiles,
                officeExtension ? "ConditionalStrikeExtension.xlsx" : "ConditionalStrikeStandard.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Styles");
                sheet.Cell(1, 1).Value(1);
                sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                    Source = officeExtension
                        ? ExcelConditionalFormattingSource.Office2010Extension
                        : ExcelConditionalFormattingSource.Standard,
                    Range = "A1",
                    Type = ExcelConditionalFormatType.CellIs,
                    Operator = ExcelConditionalFormattingOperator.GreaterThan,
                    Formulas = new[] { "0" },
                    DifferentialFontStrikethrough = true
                });
                document.Save();
            }

            using (var document = ExcelDocument.Load(path)) {
                ExcelConditionalFormat rule = Assert.Single(document.Sheets[0].GetConditionalFormattingRules());
                Assert.True(rule.DifferentialFontStrikethrough);
                Assert.Null(rule.DifferentialFontSize);
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Theory]
        [InlineData(false, 0.5D)]
        [InlineData(false, 410D)]
        [InlineData(true, 0.5D)]
        [InlineData(true, 410D)]
        public void ConditionalFormattingLifecycle_RejectsOutOfRangeFontSize(bool officeExtension, double fontSize) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Styles");
            var definition = new ExcelConditionalFormat {
                Source = officeExtension
                    ? ExcelConditionalFormattingSource.Office2010Extension
                    : ExcelConditionalFormattingSource.Standard,
                Range = "A1",
                Type = ExcelConditionalFormatType.CellIs,
                Operator = ExcelConditionalFormattingOperator.GreaterThan,
                Formulas = new[] { "0" },
                DifferentialFontSize = global::OfficeIMO.OfficeLength.Points(fontSize)
            };
            foreach (global::OfficeIMO.OfficeLength invalidSize in new[] {
                global::OfficeIMO.OfficeLength.Points(fontSize),
                global::OfficeIMO.OfficeLength.Pixels(fontSize * 4D / 3D),
                global::OfficeIMO.OfficeLength.Emus(fontSize < 1D ? 12699L : 5194301L)
            }) {
                definition.DifferentialFontSize = invalidSize;
                (string worksheetBefore, string? stylesBefore) = ReadConditionalFormattingMarkup(document, sheet.Name);
                Assert.Throws<ArgumentOutOfRangeException>(() => sheet.AddConditionalFormattingRule(definition));
                (string worksheetAfter, string? stylesAfter) = ReadConditionalFormattingMarkup(document, sheet.Name);
                Assert.Equal(worksheetBefore, worksheetAfter);
                Assert.Equal(stylesBefore, stylesAfter);
            }
            definition.DifferentialFontSize = global::OfficeIMO.OfficeLength.Points(11);
            ExcelConditionalFormat existing = sheet.AddConditionalFormattingRule(definition);
            existing.DifferentialFontSize = global::OfficeIMO.OfficeLength.Inches(fontSize / 72D);
            (string existingWorksheet, string? existingStyles) = ReadConditionalFormattingMarkup(document, sheet.Name);
            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.UpdateConditionalFormattingRule(existing));
            (string rejectedWorksheet, string? rejectedStyles) = ReadConditionalFormattingMarkup(document, sheet.Name);
            Assert.Equal(existingWorksheet, rejectedWorksheet);
            Assert.Equal(existingStyles, rejectedStyles);
        }

        private static (string Worksheet, string? Styles) ReadConditionalFormattingMarkup(ExcelDocument document, string sheetName) {
            using var snapshot = SdkPackageSnapshot.Open(document);
            return (snapshot.Worksheet(sheetName).Worksheet.OuterXml, snapshot.WorkbookPart.WorkbookStylesPart?.Stylesheet?.OuterXml);
        }

        /// <summary>Saves <paramref name="document"/>, edits the named worksheet's markup with the SDK and loads the result.</summary>
        private static ExcelDocument ReloadWithWorksheetEdit(ExcelDocument document, string sheetName, Action<Worksheet> edit) =>
            SdkPackageSnapshot.EditAndLoad(document, package => {
                Sheet entry = package.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>().First(candidate => candidate.Name?.Value == sheetName);
                edit(((WorksheetPart)package.WorkbookPart.GetPartById(entry.Id!.Value!)).Worksheet);
            });
    }
}
