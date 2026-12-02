using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MapsAnchoredFormulaTargetsIndependentlyFromRuleAnchors() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(1, 1).SetValue(1);
            originalSheet.Cell(3, 1).SetValue(3);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(new DataValidations(
                    new DataValidation(new Formula1("A3>0")) {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "B1" }
                    },
                    new DataValidation(new Formula1("A1>0")) {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "B3" }
                    }) { Count = 2U }));
            ExcelSheet sheet = document["Data"];
            (DataValidation Stationary, DataValidation Moving) Rules(SdkPackageSnapshot snapshot) {
                DataValidation[] rules = snapshot.Worksheet("Data").Worksheet.Descendants<DataValidation>().ToArray();
                Assert.Equal(2, rules.Length);
                return (rules[0], rules[1]);
            }

            sheet.InsertRows(2);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                var (stationaryRule, movingRule) = Rules(snapshot);
                Assert.Equal("B1", stationaryRule.SequenceOfReferences!.InnerText);
                Assert.Equal("A4>0", stationaryRule.Formula1!.Text);
                Assert.Equal("B4", movingRule.SequenceOfReferences!.InnerText);
                Assert.Equal("A1>0", movingRule.Formula1!.Text);
            }

            sheet.DeleteRows(2);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                var (stationaryRule, movingRule) = Rules(snapshot);
                Assert.Equal("B1", stationaryRule.SequenceOfReferences!.InnerText);
                Assert.Equal("A3>0", stationaryRule.Formula1!.Text);
                Assert.Equal("B3", movingRule.SequenceOfReferences!.InnerText);
                Assert.Equal("A1>0", movingRule.Formula1!.Text);
            }
        }

        [Fact]
        public void Test_StructuralRows_RewritesUnicodeBareSheetQualifiers() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("数据");
            ExcelSheet summary = document.AddSheet("Summary");
            data.Cell(3, 1).SetValue(3);
            summary.Cell(1, 1).SetFormula("数据!A3");

            data.InsertRows(3);

            Assert.Equal("数据!A4", summary.GetFormulaText(1, 1));
        }

        [Fact]
        public void Test_StructuralRows_RemapsWorkbookDataConsolidationSources() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalData = original.AddSheet("Data");
            original.AddSheet("Summary");
            originalData.Cell(5, 1).SetValue(5);
            originalData.Cell(6, 1).SetValue(6);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Summary").Worksheet.Append(
                    new DataConsolidate(new DataReferences(
                        new DataReference {
                            Sheet = "Data",
                            Reference = "A5:A6"
                        },
                        new DataReference {
                            Sheet = "Data",
                            Reference = "B5:B6",
                            Id = "rIdExternal"
                        }) { Count = 2U }) {
                        Function = DataConsolidateFunctionValues.Sum
                    }));
            ExcelSheet data = document["Data"];

            data.InsertRows(5);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                DataReferences sources = Assert.Single(snapshot.Worksheet("Summary").Worksheet.Descendants<DataReferences>());
                DataReference[] references = sources.Elements<DataReference>().ToArray();
                Assert.Equal("A6:A7", references[0].Reference!.Value);
                Assert.Equal("B5:B6", references[1].Reference!.Value);
                Assert.Equal(2U, sources.Count!.Value);
            }

            data.DeleteRows(5);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                DataReference[] references = snapshot.Worksheet("Summary").Worksheet.Descendants<DataReference>().ToArray();
                Assert.Equal("A5:A6", references[0].Reference!.Value);
                Assert.Equal("B5:B6", references[1].Reference!.Value);
            }
        }

        [Fact]
        public void Test_StructuralRows_ShiftsAndRemovesCellWatches() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(5, 1).SetValue(5);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(new CellWatches(new CellWatch { CellReference = "A5" })));
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(5);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal("A6", Assert.Single(snapshot.Worksheet("Data").Worksheet.Descendants<CellWatch>()).CellReference!.Value);
            }

            sheet.DeleteRows(6);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Null(snapshot.Worksheet("Data").Worksheet.GetFirstChild<CellWatches>());
            }
        }
    }
}
