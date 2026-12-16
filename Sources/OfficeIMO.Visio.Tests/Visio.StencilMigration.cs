using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public class VisioStencilMigrationTests {
        [Fact]
        public void StencilMigrationMapAppliesFirstMatchingRulesAndReportsChanges() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Migration", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            VisioShape intake = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "intake", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), "Intake");
            VisioShape review = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "review", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), "Review");
            VisioShape archive = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("data"), "archive", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), "Archive");
            VisioShape custom = new("custom", OfficeLength.Inches(5), OfficeLength.Inches(3), OfficeLength.Inches(2.5), OfficeLength.Inches(1), "Custom") { NameU = "LegacyCustom" };
            page.ShapeList.Add(custom);
            review.FillColor = Color.LightYellow;
            review.SetShapeData("Owner", "Ops");
            review.SetUserCell("Stage", "Review", "STR");
            review.AddHyperlink("https://example.org/review");
            page.AddConnector(intake, review, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left).Label = "submit";
            page.AddConnector(review, archive, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left).Label = "store";
            document.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => {
                builder.MapStencilId("flow.process", VisioStencils.Flowchart.Get("preparation"), resizeToStencil: true);
                builder.MapMaster("Process", VisioStencils.Flowchart.Get("decision"), resizeToStencil: true);
                builder.MapMaster("Data", VisioStencils.DataPlatform.Get("database"), resizeToStencil: true);
                builder.MapNameU("LegacyCustom", VisioStencils.Network.Get("server"), resizeToStencil: true);
            });

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.True(result.HasChanges);
            Assert.Equal(4, result.Count);
            Assert.Equal(new[] { "archive", "custom", "intake", "review" }, result.Replacements.Select(replacement => replacement.ShapeId).OrderBy(id => id).ToArray());
            Assert.Contains(result.Replacements, replacement =>
                replacement.ShapeId == "review" &&
                replacement.OldStencilId == "flow.process" &&
                replacement.NewStencilId == "flow.preparation" &&
                replacement.OldMasterNameU == "Process" &&
                replacement.NewMasterNameU == "Preparation");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage updatedPage = Assert.Single(updated.Pages);
            VisioShape migratedReview = updatedPage.GetShape("review")!;
            VisioShape migratedCustom = updatedPage.GetShape("custom")!;
            VisioShape migratedArchive = updatedPage.GetShape("archive")!;

            Assert.Equal("Preparation", migratedReview.MasterNameU);
            Assert.Equal("flow.preparation", migratedReview.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal(Color.LightYellow, migratedReview.FillColor);
            Assert.Equal("Ops", migratedReview.GetShapeDataValue("Owner"));
            Assert.Equal("Review", migratedReview.GetUserCellValue("Stage"));
            Assert.Equal("https://example.org/review", migratedReview.Hyperlinks.Single().Address);
            Assert.Single(updatedPage.IncomingConnectors(migratedReview));
            Assert.Single(updatedPage.OutgoingConnectors(migratedReview));
            Assert.Equal("Process", migratedCustom.MasterNameU);
            Assert.Equal("net.server", migratedCustom.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("Data", migratedArchive.MasterNameU);
            Assert.Equal("data.database", migratedArchive.GetUserCellValue(VisioSemanticUserCells.StencilId));

            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void NativeCanApplyStencilMigrationToLoadedPage() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument15 = VisioDocument.Create(filePath);
            nativeDocument15.AddPageWith("Fluent Migration", page => {
                page.AddStencilShapeAtPin(id: "worker", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "Worker");
                page.AddStencilShapeAtPin(id: "queue", stencil: VisioStencils.Flowchart.Get("data"), x: OfficeLength.Inches(5), y: OfficeLength.Inches(5), text: "Queue");
                page.AddRectangleAtPin("legacy", OfficeLength.Inches(8), OfficeLength.Inches(5), OfficeLength.Inches(2), OfficeLength.Inches(1), "Legacy");
                page.GetShapeWith("legacy", shape => shape.SetUserCell("Family", "Legacy"));
            });
            nativeDocument15.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => {
                builder.MapStencilId("flow.process", VisioStencils.Infrastructure.Get("server"), resizeToStencil: true);
                builder.Map(shape => string.Equals(shape.GetUserCellValue("Family"), "Legacy", StringComparison.OrdinalIgnoreCase),
                    VisioStencils.CollaborationBusiness.Get("system"),
                    resizeToStencil: true); });

            using var nativeDocument14 = VisioDocument.Load(filePath);
            nativeDocument14.GetPageWith("Fluent Migration", page => page.ApplyStencilMigration(map));
            nativeDocument14.Save(updatedPath);

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            VisioShape worker = page.GetShape("worker")!;
            VisioShape legacy = page.GetShape("legacy")!;
            VisioShape queue = page.GetShape("queue")!;

            Assert.Equal("Process", worker.MasterNameU);
            Assert.Equal("infra.server", worker.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("Process", legacy.MasterNameU);
            Assert.Equal("collab.system", legacy.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("Legacy", legacy.GetUserCellValue("Family"));
            Assert.Equal("Data", queue.MasterNameU);

            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void CatalogQueryHelpersResolveMigrationTargets() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Catalog Queries", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "worker", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), "Worker");
            VisioShape custom = new("legacy-system", OfficeLength.Inches(5), OfficeLength.Inches(5), OfficeLength.Inches(2.2), OfficeLength.Inches(1), "Legacy System") { NameU = "LegacySystem" };
            page.ShapeList.Add(custom);
            VisioShape database = new("legacy-db", OfficeLength.Inches(8), OfficeLength.Inches(5), OfficeLength.Inches(2.2), OfficeLength.Inches(1), "Legacy DB") { NameU = "LegacyDataStore" };
            database.SetUserCell("Family", "DataStore");
            page.ShapeList.Add(database);
            document.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => {
                builder.MapStencilId("flow.process", VisioStencils.Infrastructure, new[] {
                    "host", "server"
                }, resizeToStencil: true);
                builder.MapNameU("LegacySystem", VisioStencils.CollaborationBusiness, "business system", resizeToStencil: true);
                builder.Map(shape => string.Equals(shape.GetUserCellValue("Family"), "DataStore", StringComparison.OrdinalIgnoreCase),
                    VisioStencils.DataPlatform,
                    new[] { "relational", "database" },
                    resizeToStencil: true); });

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(3, result.Count);

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage updatedPage = Assert.Single(updated.Pages);
            Assert.Equal("infra.server", updatedPage.GetShape("worker")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.system", updatedPage.GetShape("legacy-system")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.database", updatedPage.GetShape("legacy-db")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void BasicFlowchartPresetMigratesUnstenciledShapesOnly() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument13 = VisioDocument.Create(filePath);
            nativeDocument13.AddPageWith("Legacy Flow", page => {
                page.AddEllipseAtPin("start", OfficeLength.Inches(2), OfficeLength.Inches(6), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), "Start");
                page.AddRectangleAtPin("task", OfficeLength.Inches(4), OfficeLength.Inches(6), OfficeLength.Inches(2), OfficeLength.Inches(0.9), "Task");
                page.AddDiamondAtPin("choice", OfficeLength.Inches(6.5), OfficeLength.Inches(6), OfficeLength.Inches(1.6), OfficeLength.Inches(1.1), "Choice?");
                page.AddParallelogramAtPin("input", OfficeLength.Inches(8.7), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Input");
                page.AddHexagonAtPin("setup", OfficeLength.Inches(4), OfficeLength.Inches(4), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Setup");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(7), y: OfficeLength.Inches(4), text: "Already stenciled");
            });
            nativeDocument13.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.BasicFlowchart(VisioStencils.Flowchart);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(5, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("flow.start-end", page.GetShape("start")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("flow.process", page.GetShape("task")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("flow.decision", page.GetShape("choice")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("flow.data", page.GetShape("input")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("flow.preparation", page.GetShape("setup")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("flow.process", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void PlanStencilMigrationReportsChangesWithoutMutatingDocument() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument12 = VisioDocument.Create(filePath);
            nativeDocument12.AddPageWith("Plan", page => {
                page.AddStencilShapeAtPin(id: "worker", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "Worker");
                page.AddStencilShapeAtPin(id: "queue", stencil: VisioStencils.Flowchart.Get("data"), x: OfficeLength.Inches(5), y: OfficeLength.Inches(5), text: "Queue");
            });
            nativeDocument12.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => builder.MapStencilId("flow.process", VisioStencils.Infrastructure, "server", resizeToStencil: true));

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioPage page = Assert.Single(loaded.Pages);

            VisioStencilMigrationPlan documentPlan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationPlan pagePlan = page.PlanStencilMigration(map);
            VisioStencilMigrationPlan selectionPlan = page.SelectByMaster("Process").PlanStencilMigration(map);

            Assert.Equal(1, documentPlan.Count);
            Assert.Equal(1, pagePlan.Count);
            Assert.Equal(1, selectionPlan.Count);
            Assert.True(documentPlan.HasChanges);

            VisioStencilMigrationPlannedReplacement replacement = documentPlan.Replacements.Single();
            Assert.Equal("Plan", replacement.PageName);
            Assert.Equal("worker", replacement.ShapeId);
            Assert.Equal("flow.process", replacement.OldStencilId);
            Assert.Equal("infra.server", replacement.NewStencilId);
            Assert.Equal("Process", replacement.OldMasterNameU);
            Assert.Equal("Process", replacement.NewMasterNameU);
            Assert.Equal(VisioStencilMigrationMatchKind.StencilId, replacement.MatchKind);
            Assert.Equal("flow.process", replacement.MatchValue);
            Assert.Equal("Server", replacement.ReplacementStencilName);
            Assert.Equal("Infrastructure", replacement.ReplacementStencilCategory);
            Assert.True(replacement.ResizeToStencil);

            string report = documentPlan.ToText();
            Assert.Contains("migration.hasChanges=true", report, StringComparison.Ordinal);
            Assert.Contains("migration.count=1", report, StringComparison.Ordinal);
            Assert.Contains("migration.replacement[0].shapeId=worker", report, StringComparison.Ordinal);
            Assert.Contains("migration.replacement[0].newStencilId=infra.server", report, StringComparison.Ordinal);
            Assert.Contains("migration.replacement[0].resizeToStencil=true", report, StringComparison.Ordinal);

            VisioShape worker = page.GetShape("worker")!;
            Assert.Equal("flow.process", worker.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("Process", worker.MasterNameU);
            Assert.Equal("flow.data", page.GetShape("queue")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
        }

        [Fact]
        public void DocumentStencilMigrationSkipsBackgroundPages() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage background = document.AddBackgroundPage("Watermark", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            background.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "background-process", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, background.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(7, background.DefaultUnit)), "Background process");
            VisioPage page = document.AddPage("Foreground", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            page.BackgroundPage(background);
            page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "foreground-process", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), "Foreground process");
            document.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => builder.MapStencilId("flow.process", VisioStencils.Infrastructure.Get("server"), resizeToStencil: true));

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);

            Assert.Single(plan.Replacements);
            Assert.Single(result.Replacements);
            Assert.Equal("foreground-process", plan.Replacements.Single().ShapeId);
            Assert.Equal("flow.process", loaded.Pages.Single(current => current.IsBackground).GetShape("background-process")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("infra.server", loaded.Pages.Single(current => !current.IsBackground).GetShape("foreground-process")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
        }

        [Fact]
        public void ApplyStencilMigrationPlanValidatesReviewedPlanAndDisambiguatesPages() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument11 = VisioDocument.Create(filePath);
            nativeDocument11.AddPageWith("First", page => page.AddStencilShapeAtPin(id: "worker", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "First worker"));
            nativeDocument11.AddPageWith("Second", page => page.AddStencilShapeAtPin(id: "worker", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "Second worker"));
            nativeDocument11.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => builder.MapStencilId("flow.process", VisioStencils.Infrastructure.Get("server"), resizeToStencil: true));

            VisioDocument reviewCopy = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = reviewCopy.PlanStencilMigration(map);
            string report = plan.ToText();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(plan, map);
            loaded.Save(updatedPath);

            Assert.Equal(2, plan.Count);
            Assert.Equal(2, result.Count);
            Assert.Contains("migration.replacement[0].pageId=", report, StringComparison.Ordinal);
            Assert.Contains("migration.replacement[0].pageNameU=First", report, StringComparison.Ordinal);
            Assert.Contains("migration.replacement[1].pageNameU=Second", report, StringComparison.Ordinal);

            VisioDocument updated = VisioDocument.Load(updatedPath);
            Assert.Equal("infra.server", updated.Pages[0].GetShape("worker")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("infra.server", updated.Pages[1].GetShape("worker")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void ApplyStencilMigrationPlanFailsWhenShapeChangedAfterReview() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument10 = VisioDocument.Create(filePath);
            nativeDocument10.AddPageWith("Drift", page => page.AddStencilShapeAtPin(id: "worker", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "Worker"));
            nativeDocument10.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => builder.MapStencilId("flow.process", VisioStencils.Infrastructure.Get("server"), resizeToStencil: true));

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            loaded.Pages[0].GetShape("worker")!.Text = "Worker changed after review";

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => loaded.ApplyStencilMigration(plan, map));

            Assert.Contains("text changed", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal("flow.process", loaded.Pages[0].GetShape("worker")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
        }

        [Fact]
        public void ApplyStencilMigrationPlanValidatesAllShapesBeforeMutating() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument9 = VisioDocument.Create(filePath);
            nativeDocument9.AddPageWith("Atomic", page => {
                page.AddStencilShapeAtPin(id: "first", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "First");
                page.AddStencilShapeAtPin(id: "second", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(5), y: OfficeLength.Inches(5), text: "Second");
            });
            nativeDocument9.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationMap.Create(builder => builder.MapStencilId("flow.process", VisioStencils.Infrastructure.Get("server"), resizeToStencil: true));

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            loaded.Pages[0].GetShape("second")!.Text = "Second changed after review";

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => loaded.ApplyStencilMigration(plan, map));

            Assert.Contains("text changed", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal("flow.process", loaded.Pages[0].GetShape("first")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("flow.process", loaded.Pages[0].GetShape("second")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
        }

        [Fact]
        public void NetworkInfrastructurePresetMigratesLegacyNetworkLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument8 = VisioDocument.Create(filePath);
            nativeDocument8.AddPageWith("Legacy Network", page => {
                page.AddRectangleAtPin("server", OfficeLength.Inches(2), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Web Server");
                page.AddDataAtPin("database", OfficeLength.Inches(4.5), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "SQL Database");
                page.AddDiamondAtPin("firewall", OfficeLength.Inches(7), OfficeLength.Inches(6), OfficeLength.Inches(1.3), OfficeLength.Inches(1.0), "Firewall");
                page.AddRectangleAtPin("switch", OfficeLength.Inches(2), OfficeLength.Inches(4), OfficeLength.Inches(1.8), OfficeLength.Inches(0.7), "Core Switch");
                page.AddEllipseAtPin("internet", OfficeLength.Inches(4.5), OfficeLength.Inches(4), OfficeLength.Inches(1.0), OfficeLength.Inches(1.0), "Internet");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.Network.Get("server"), x: OfficeLength.Inches(7), y: OfficeLength.Inches(4), text: "Already stenciled");
            });
            nativeDocument8.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.NetworkInfrastructure(VisioStencils.Network);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(5, plan.Count);
            Assert.Equal(5, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("net.server", page.GetShape("server")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("net.database", page.GetShape("database")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("net.firewall", page.GetShape("firewall")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("net.switch", page.GetShape("switch")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("net.internet", page.GetShape("internet")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("net.server", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void ArchitectureInfrastructurePresetMigratesLegacyArchitectureLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument7 = VisioDocument.Create(filePath);
            nativeDocument7.AddPageWith("Legacy Architecture", page => {
                page.AddRectangleAtPin("api", OfficeLength.Inches(2), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "API Service");
                page.AddRectangleAtPin("worker", OfficeLength.Inches(4.2), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Worker VM");
                page.AddDataAtPin("database", OfficeLength.Inches(6.4), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "SQL Database");
                page.AddDataAtPin("queue", OfficeLength.Inches(8.6), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Message Queue");
                page.AddDiamondAtPin("gateway", OfficeLength.Inches(2), OfficeLength.Inches(4), OfficeLength.Inches(1.4), OfficeLength.Inches(1.0), "API Gateway");
                page.AddRectangleAtPin("region", OfficeLength.Inches(5.5), OfficeLength.Inches(3.7), OfficeLength.Inches(3.2), OfficeLength.Inches(1.4), "Region Boundary");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.Architecture.Get("service"), x: OfficeLength.Inches(9), y: OfficeLength.Inches(4), text: "Already stenciled");
            });
            nativeDocument7.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.ArchitectureInfrastructure(VisioStencils.Architecture);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(6, plan.Count);
            Assert.Equal(6, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("arch.service", page.GetShape("api")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("arch.compute", page.GetShape("worker")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("arch.database", page.GetShape("database")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("arch.queue", page.GetShape("queue")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("arch.gateway", page.GetShape("gateway")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("arch.region", page.GetShape("region")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("arch.service", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void OrgChartPresetMigratesLegacyOrganizationLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument6 = VisioDocument.Create(filePath);
            nativeDocument6.AddPageWith("Legacy Org", page => {
                page.AddRectangleAtPin("ceo", OfficeLength.Inches(2), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "CEO Executive");
                page.AddRectangleAtPin("manager", OfficeLength.Inches(4.2), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Engineering Manager");
                page.AddRectangleAtPin("employee", OfficeLength.Inches(6.4), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Platform Engineer");
                page.AddRectangleAtPin("assistant", OfficeLength.Inches(2), OfficeLength.Inches(4.5), OfficeLength.Inches(1.6), OfficeLength.Inches(0.65), "Executive Assistant");
                page.AddRectangleAtPin("vacancy", OfficeLength.Inches(4.2), OfficeLength.Inches(4.5), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Open Position");
                page.AddRectangleAtPin("external", OfficeLength.Inches(6.4), OfficeLength.Inches(4.5), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "External Advisor");
                page.AddRectangleAtPin("band", OfficeLength.Inches(4.2), OfficeLength.Inches(3.2), OfficeLength.Inches(3.2), OfficeLength.Inches(1.2), "Platform Team Band");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.OrgChart.Get("position"), x: OfficeLength.Inches(8.6), y: OfficeLength.Inches(6), text: "Already stenciled");
            });
            nativeDocument6.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.OrgChart(VisioStencils.OrgChart);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(7, plan.Count);
            Assert.Equal(7, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("org.executive", page.GetShape("ceo")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("org.manager", page.GetShape("manager")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("org.position", page.GetShape("employee")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("org.assistant", page.GetShape("assistant")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("org.vacancy", page.GetShape("vacancy")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("org.external", page.GetShape("external")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("org.team-band", page.GetShape("band")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("org.position", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void TimelinePresetMigratesLegacyRoadmapLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument5 = VisioDocument.Create(filePath);
            nativeDocument5.AddPageWith("Legacy Timeline", page => {
                page.AddRectangleAtPin("axis", OfficeLength.Inches(5), OfficeLength.Inches(6), OfficeLength.Inches(7.0), OfficeLength.Inches(0.08), "Timeline Axis");
                page.AddDiamondAtPin("milestone", OfficeLength.Inches(2), OfficeLength.Inches(5), OfficeLength.Inches(0.4), OfficeLength.Inches(0.4), "Milestone");
                page.AddEllipseAtPin("release", OfficeLength.Inches(3.5), OfficeLength.Inches(5), OfficeLength.Inches(0.4), OfficeLength.Inches(0.4), "Release Launch");
                page.AddEllipseAtPin("decision", OfficeLength.Inches(5), OfficeLength.Inches(5), OfficeLength.Inches(0.4), OfficeLength.Inches(0.4), "Approval Gate");
                page.AddEllipseAtPin("risk", OfficeLength.Inches(6.5), OfficeLength.Inches(5), OfficeLength.Inches(0.4), OfficeLength.Inches(0.4), "Risk Issue");
                page.AddRectangleAtPin("span", OfficeLength.Inches(4.2), OfficeLength.Inches(4), OfficeLength.Inches(2.6), OfficeLength.Inches(0.4), "Phase Duration");
                page.AddRectangleAtPin("label", OfficeLength.Inches(7.6), OfficeLength.Inches(4.2), OfficeLength.Inches(1.4), OfficeLength.Inches(0.5), "Callout Label");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.Timeline.Get("milestone"), x: OfficeLength.Inches(8.5), y: OfficeLength.Inches(5), text: "Already stenciled");
            });
            nativeDocument5.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.Timeline(VisioStencils.Timeline);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(7, plan.Count);
            Assert.Equal(7, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("time.axis", page.GetShape("axis")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("time.milestone", page.GetShape("milestone")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("time.release", page.GetShape("release")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("time.decision", page.GetShape("decision")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("time.risk", page.GetShape("risk")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("time.span", page.GetShape("span")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("time.label", page.GetShape("label")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("time.milestone", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void SequencePresetMigratesLegacySequenceLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument4 = VisioDocument.Create(filePath);
            nativeDocument4.AddPageWith("Legacy Sequence", page => {
                page.AddEllipseAtPin("actor", OfficeLength.Inches(1.5), OfficeLength.Inches(6), OfficeLength.Inches(0.8), OfficeLength.Inches(0.8), "Client Actor");
                page.AddRectangleAtPin("participant", OfficeLength.Inches(3), OfficeLength.Inches(6), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Payment Service");
                page.AddRectangleAtPin("boundary", OfficeLength.Inches(4.8), OfficeLength.Inches(6), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "API Boundary");
                page.AddRectangleAtPin("control", OfficeLength.Inches(6.6), OfficeLength.Inches(6), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Retry Controller");
                page.AddRectangleAtPin("entity", OfficeLength.Inches(8.4), OfficeLength.Inches(6), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Domain Object");
                page.AddDataAtPin("database", OfficeLength.Inches(3), OfficeLength.Inches(4.6), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Order Store");
                page.AddRectangleAtPin("activation", OfficeLength.Inches(4.8), OfficeLength.Inches(4.6), OfficeLength.Inches(0.3), OfficeLength.Inches(1.1), "Activation");
                page.AddRectangleAtPin("fragment", OfficeLength.Inches(6.6), OfficeLength.Inches(4.4), OfficeLength.Inches(2.2), OfficeLength.Inches(1.2), "alt retry fragment");
                page.AddRectangleAtPin("note", OfficeLength.Inches(8.8), OfficeLength.Inches(4.4), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), "Sequence Note");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.Sequence.Get("participant"), x: OfficeLength.Inches(1.5), y: OfficeLength.Inches(4.4), text: "Already stenciled");
            });
            nativeDocument4.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.Sequence(VisioStencils.Sequence);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(9, plan.Count);
            Assert.Equal(9, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("seq.actor", page.GetShape("actor")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.participant", page.GetShape("participant")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.boundary", page.GetShape("boundary")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.control", page.GetShape("control")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.entity", page.GetShape("entity")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.database", page.GetShape("database")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.activation", page.GetShape("activation")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.fragment", page.GetShape("fragment")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.note", page.GetShape("note")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("seq.participant", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void SwimlaneProcessMapPresetMigratesLegacyProcessLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument3 = VisioDocument.Create(filePath);
            nativeDocument3.AddPageWith("Legacy Swimlane", page => {
                page.AddRectangleAtPin("lane", OfficeLength.Inches(4.5), OfficeLength.Inches(6), OfficeLength.Inches(6.0), OfficeLength.Inches(1.1), "Responsibility Lane");
                page.AddRectangleAtPin("phase", OfficeLength.Inches(2), OfficeLength.Inches(7.2), OfficeLength.Inches(2.0), OfficeLength.Inches(0.5), "Phase Stage");
                page.AddRectangleAtPin("activity", OfficeLength.Inches(2), OfficeLength.Inches(5.8), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), "Review Task");
                page.AddDiamondAtPin("decision", OfficeLength.Inches(4), OfficeLength.Inches(5.8), OfficeLength.Inches(1.2), OfficeLength.Inches(0.9), "Decision Choice");
                page.AddDataAtPin("data", OfficeLength.Inches(6), OfficeLength.Inches(5.8), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), "Input Document");
                page.AddEllipseAtPin("start", OfficeLength.Inches(8), OfficeLength.Inches(5.8), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Start");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.Swimlane.Get("activity"), x: OfficeLength.Inches(8), y: OfficeLength.Inches(7.1), text: "Already stenciled");
            });
            nativeDocument3.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.SwimlaneProcessMap(VisioStencils.Swimlane);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(6, plan.Count);
            Assert.Equal(6, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("swim.lane", page.GetShape("lane")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("swim.phase", page.GetShape("phase")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("swim.activity", page.GetShape("activity")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("swim.decision", page.GetShape("decision")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("swim.data", page.GetShape("data")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("swim.start-end", page.GetShape("start")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("swim.activity", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void CloudInfrastructurePresetMigratesLegacyCloudLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument2 = VisioDocument.Create(filePath);
            nativeDocument2.AddPageWith("Legacy Cloud", page => {
                page.AddRectangleAtPin("subscription", OfficeLength.Inches(4.5), OfficeLength.Inches(6.4), OfficeLength.Inches(6.0), OfficeLength.Inches(1.1), "Subscription Boundary");
                page.AddRectangleAtPin("region", OfficeLength.Inches(2), OfficeLength.Inches(5), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Region Zone");
                page.AddRectangleAtPin("service", OfficeLength.Inches(4), OfficeLength.Inches(5), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Cloud Service");
                page.AddHexagonAtPin("function", OfficeLength.Inches(6), OfficeLength.Inches(5), OfficeLength.Inches(1.4), OfficeLength.Inches(0.8), "Serverless Function");
                page.AddDiamondAtPin("gateway", OfficeLength.Inches(8), OfficeLength.Inches(5), OfficeLength.Inches(1.2), OfficeLength.Inches(0.9), "API Gateway");
                page.AddDataAtPin("queue", OfficeLength.Inches(2), OfficeLength.Inches(3.8), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), "Message Queue");
                page.AddDataAtPin("secret", OfficeLength.Inches(4), OfficeLength.Inches(3.8), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), "Secret Store");
                page.AddEllipseAtPin("monitoring", OfficeLength.Inches(6), OfficeLength.Inches(3.8), OfficeLength.Inches(0.9), OfficeLength.Inches(0.9), "Monitoring Logs");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.Cloud.Get("service"), x: OfficeLength.Inches(8), y: OfficeLength.Inches(3.8), text: "Already stenciled");
            });
            nativeDocument2.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.CloudInfrastructure(VisioStencils.Cloud);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(8, plan.Count);
            Assert.Equal(8, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("cloud.subscription", page.GetShape("subscription")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("cloud.region", page.GetShape("region")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("cloud.service", page.GetShape("service")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("cloud.function", page.GetShape("function")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("cloud.gateway", page.GetShape("gateway")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("cloud.queue", page.GetShape("queue")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("cloud.secret-store", page.GetShape("secret")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("cloud.monitoring", page.GetShape("monitoring")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("cloud.service", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void SecurityIdentityPresetMigratesLegacySecurityLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument1 = VisioDocument.Create(filePath);
            nativeDocument1.AddPageWith("Legacy Security", page => {
                page.AddRectangleAtPin("idp", OfficeLength.Inches(2), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Identity Provider");
                page.AddEllipseAtPin("user", OfficeLength.Inches(4), OfficeLength.Inches(6), OfficeLength.Inches(0.8), OfficeLength.Inches(0.8), "User Principal");
                page.AddRectangleAtPin("group", OfficeLength.Inches(6), OfficeLength.Inches(6), OfficeLength.Inches(1.5), OfficeLength.Inches(0.8), "Security Group");
                page.AddDiamondAtPin("policy", OfficeLength.Inches(8), OfficeLength.Inches(6), OfficeLength.Inches(1.3), OfficeLength.Inches(0.9), "Conditional Access Policy");
                page.AddDiamondAtPin("key", OfficeLength.Inches(2), OfficeLength.Inches(4.5), OfficeLength.Inches(0.9), OfficeLength.Inches(0.75), "Certificate Secret");
                page.AddDiamondAtPin("firewall", OfficeLength.Inches(4), OfficeLength.Inches(4.5), OfficeLength.Inches(1.3), OfficeLength.Inches(0.9), "Firewall Policy");
                page.AddDataAtPin("audit", OfficeLength.Inches(6), OfficeLength.Inches(4.5), OfficeLength.Inches(1.6), OfficeLength.Inches(0.8), "Audit Log");
                page.AddRectangleAtPin("boundary", OfficeLength.Inches(8), OfficeLength.Inches(4.5), OfficeLength.Inches(2.0), OfficeLength.Inches(1.0), "Trust Boundary");
                page.AddTriangleAtPin("alert", OfficeLength.Inches(2), OfficeLength.Inches(3.2), OfficeLength.Inches(0.9), OfficeLength.Inches(0.8), "Security Alert");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.SecurityIdentity.Get("user"), x: OfficeLength.Inches(4), y: OfficeLength.Inches(3.2), text: "Already stenciled");
            });
            nativeDocument1.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.SecurityIdentity(VisioStencils.SecurityIdentity);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(9, plan.Count);
            Assert.Equal(9, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("sec.identity-provider", page.GetShape("idp")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.user", page.GetShape("user")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.group", page.GetShape("group")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.policy", page.GetShape("policy")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.key", page.GetShape("key")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.firewall", page.GetShape("firewall")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.audit", page.GetShape("audit")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.trust-boundary", page.GetShape("boundary")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.alert", page.GetShape("alert")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("sec.user", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }
    }
}
