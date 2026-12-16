using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioStencilMigrationArtifactTests {
        [Fact]
        public void SavedMigrationPlanArtifactCanBeLoadedAndAppliedLater() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string planPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".txt");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument2 = VisioDocument.Create(filePath);
            nativeDocument2.AddPageWith("First", page => page.AddStencilShapeAtPin(id: "worker", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "Worker A=B\\C"));
            nativeDocument2.AddPageWith("Second", page => page.AddStencilShapeAtPin(id: "queue", stencil: VisioStencils.Flowchart.Get("data"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "Queue\nLine 2"));
            nativeDocument2.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => {
                builder.MapStencilId("flow.process", VisioStencils.Infrastructure.Get("server"), resizeToStencil: true);
                builder.MapStencilId("flow.data", VisioStencils.DataPlatform.Get("stream"), resizeToStencil: true);
            });

            VisioStencilMigrationPlan reviewPlan = VisioDocument.Load(filePath).PlanStencilMigration(map);
            File.WriteAllText(planPath, reviewPlan.ToText());
            string artifactText = File.ReadAllText(planPath);
            Assert.Contains("migration.artifactVersion=1", artifactText, StringComparison.Ordinal);
            Assert.Contains("migration.replacement[0].text.isNull=false", artifactText, StringComparison.Ordinal);
            Assert.Contains(@"Worker A=B\\C", artifactText, StringComparison.Ordinal);
            Assert.Contains(@"Queue\nLine 2", artifactText, StringComparison.Ordinal);

            VisioStencilMigrationPlan approvedPlan = VisioStencilMigrationPlan.FromText(File.ReadAllText(planPath));
            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(approvedPlan, map);
            loaded.Save(updatedPath);

            Assert.Equal(2, approvedPlan.Count);
            Assert.Equal(2, result.Count);

            VisioDocument updated = VisioDocument.Load(updatedPath);
            Assert.Equal("infra.server", updated.Pages[0].GetShape("worker")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.stream", updated.Pages[1].GetShape("queue")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void MigrationPlanArtifactPreservesShapeTextNullStateForDriftValidation() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string planPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".txt");

            using var nativeDocument1 = VisioDocument.Create(filePath);
            nativeDocument1.AddPageWith("Empty Text", page => page.AddRectangleAtPin("empty", OfficeLength.Inches(2), OfficeLength.Inches(5), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), string.Empty));
            nativeDocument1.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => builder.MapMaster("Rectangle", VisioStencils.Flowchart.Get("process"), resizeToStencil: true));

            VisioStencilMigrationPlan plan = VisioDocument.Load(filePath).PlanStencilMigration(map);
            File.WriteAllText(planPath, plan.ToText());
            VisioStencilMigrationPlan loadedPlan = VisioStencilMigrationPlan.FromText(File.ReadAllText(planPath));
            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(loadedPlan, map);

            Assert.Single(loadedPlan.Replacements);
            Assert.Null(loadedPlan.Replacements[0].Text);
            Assert.Equal(1, result.Count);
            Assert.Equal("flow.process", loaded.Pages[0].GetShape("empty")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
        }

        [Fact]
        public void MigrationPlanArtifactPreservesExplicitEmptyShapeText() {
            VisioStencilMigrationPlan plan = new(new[] {
                new VisioStencilMigrationPlannedReplacement(
                    pageId: 1,
                    pageName: "Page",
                    pageNameU: "Page",
                    shapeId: "shape",
                    text: string.Empty,
                    matchKind: VisioStencilMigrationMatchKind.MasterNameU,
                    matchValue: "Rectangle",
                    oldMasterNameU: "Rectangle",
                    newMasterNameU: "Process",
                    oldStencilId: null,
                    newStencilId: "flow.process",
                    replacementStencilName: "Process",
                    replacementStencilCategory: "Flowchart",
                    resizeToStencil: true)
            });

            VisioStencilMigrationPlan loaded = VisioStencilMigrationPlan.FromText(plan.ToText());

            Assert.Single(loaded.Replacements);
            Assert.Equal(string.Empty, loaded.Replacements[0].Text);
            Assert.Null(loaded.Replacements[0].OldStencilId);
        }

        [Fact]
        public void MigrationPlanArtifactRejectsMalformedCount() {
            InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
                VisioStencilMigrationPlan.FromText("migration.count=not-a-number"));

            Assert.Contains("migration.count", exception.Message, StringComparison.Ordinal);
        }
    }
}
