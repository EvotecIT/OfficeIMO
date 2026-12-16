using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioStencilMigrationDomainPresetTests {
        [Fact]
        public void ContainersKubernetesPresetMigratesLegacyPlatformLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument3 = VisioDocument.Create(filePath);
            nativeDocument3.AddPageWith("Legacy Kubernetes", page => {
                page.AddRectangleAtPin("cluster", OfficeLength.Inches(5), OfficeLength.Inches(6.5), OfficeLength.Inches(5.0), OfficeLength.Inches(1.1), "AKS Cluster");
                page.AddRectangleAtPin("namespace", OfficeLength.Inches(2), OfficeLength.Inches(5.2), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Tenant Namespace");
                page.AddRectangleAtPin("node", OfficeLength.Inches(4), OfficeLength.Inches(5.2), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Worker Node");
                page.AddRectangleAtPin("cluster-node", OfficeLength.Inches(6), OfficeLength.Inches(6.5), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Cluster Node");
                page.AddHexagonAtPin("pod", OfficeLength.Inches(6), OfficeLength.Inches(5.2), OfficeLength.Inches(1.4), OfficeLength.Inches(0.8), "Workload Pod");
                page.AddRectangleAtPin("container", OfficeLength.Inches(8), OfficeLength.Inches(5.2), OfficeLength.Inches(1.6), OfficeLength.Inches(0.8), "Container Image");
                page.AddRectangleAtPin("service", OfficeLength.Inches(2), OfficeLength.Inches(4.0), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Kubernetes Service");
                page.AddDiamondAtPin("ingress", OfficeLength.Inches(4), OfficeLength.Inches(4.0), OfficeLength.Inches(1.3), OfficeLength.Inches(0.9), "Ingress Route");
                page.AddDataAtPin("config", OfficeLength.Inches(6), OfficeLength.Inches(4.0), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), "Config Map");
                page.AddDataAtPin("secret", OfficeLength.Inches(8), OfficeLength.Inches(4.0), OfficeLength.Inches(1.6), OfficeLength.Inches(0.7), "Secret Credential");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.ContainersKubernetes.Get("pod"), x: OfficeLength.Inches(5), y: OfficeLength.Inches(2.8), text: "Already stenciled");
            });
            nativeDocument3.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.ContainersKubernetes(VisioStencils.ContainersKubernetes);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(10, plan.Count);
            Assert.Equal(10, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("k8s.cluster", page.GetShape("cluster")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.namespace", page.GetShape("namespace")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.node", page.GetShape("node")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.node", page.GetShape("cluster-node")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.pod", page.GetShape("pod")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.container", page.GetShape("container")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.service", page.GetShape("service")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.ingress", page.GetShape("ingress")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.config", page.GetShape("config")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.secret", page.GetShape("secret")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("k8s.pod", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void DataPlatformPresetMigratesLegacyDataLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument2 = VisioDocument.Create(filePath);
            nativeDocument2.AddPageWith("Legacy Data Platform", page => {
                page.AddDataAtPin("lake", OfficeLength.Inches(2), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Lake Storage");
                page.AddDataAtPin("warehouse", OfficeLength.Inches(4), OfficeLength.Inches(6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Data Warehouse");
                page.AddDataAtPin("stream", OfficeLength.Inches(6), OfficeLength.Inches(6), OfficeLength.Inches(1.7), OfficeLength.Inches(0.75), "Event Stream");
                page.AddRectangleAtPin("pipeline", OfficeLength.Inches(8), OfficeLength.Inches(6), OfficeLength.Inches(1.7), OfficeLength.Inches(0.75), "ETL Pipeline");
                page.AddRectangleAtPin("catalog", OfficeLength.Inches(2), OfficeLength.Inches(4.6), OfficeLength.Inches(1.8), OfficeLength.Inches(0.8), "Metadata Catalog");
                page.AddRectangleAtPin("api", OfficeLength.Inches(4), OfficeLength.Inches(4.6), OfficeLength.Inches(1.6), OfficeLength.Inches(0.8), "Query API");
                page.AddDiamondAtPin("quality", OfficeLength.Inches(6), OfficeLength.Inches(4.6), OfficeLength.Inches(1.3), OfficeLength.Inches(0.9), "Quality Gate");
                page.AddDataAtPin("database", OfficeLength.Inches(8), OfficeLength.Inches(4.6), OfficeLength.Inches(1.7), OfficeLength.Inches(0.8), "SQL Database");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.DataPlatform.Get("database"), x: OfficeLength.Inches(5), y: OfficeLength.Inches(3.2), text: "Already stenciled");
            });
            nativeDocument2.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.DataPlatform(VisioStencils.DataPlatform);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(8, plan.Count);
            Assert.Equal(8, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("data.lake", page.GetShape("lake")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.warehouse", page.GetShape("warehouse")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.stream", page.GetShape("stream")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.pipeline", page.GetShape("pipeline")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.catalog", page.GetShape("catalog")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.api", page.GetShape("api")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.quality", page.GetShape("quality")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.database", page.GetShape("database")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("data.database", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void CollaborationBusinessPresetMigratesLegacyBusinessLabels() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument1 = VisioDocument.Create(filePath);
            nativeDocument1.AddPageWith("Legacy Business Process", page => {
                page.AddRectangleAtPin("lane", OfficeLength.Inches(4.5), OfficeLength.Inches(6.4), OfficeLength.Inches(6.0), OfficeLength.Inches(1.1), "Responsibility Lane");
                page.AddDiamondAtPin("approval", OfficeLength.Inches(2), OfficeLength.Inches(5), OfficeLength.Inches(1.3), OfficeLength.Inches(0.9), "Approval Review");
                page.AddDataAtPin("document", OfficeLength.Inches(4), OfficeLength.Inches(5), OfficeLength.Inches(1.6), OfficeLength.Inches(0.8), "Policy Document");
                page.AddDataAtPin("message", OfficeLength.Inches(6), OfficeLength.Inches(5), OfficeLength.Inches(1.6), OfficeLength.Inches(0.8), "Email Notification");
                page.AddRectangleAtPin("meeting", OfficeLength.Inches(8), OfficeLength.Inches(5), OfficeLength.Inches(1.7), OfficeLength.Inches(0.8), "Planning Workshop");
                page.AddRectangleAtPin("system", OfficeLength.Inches(2), OfficeLength.Inches(3.8), OfficeLength.Inches(1.9), OfficeLength.Inches(0.85), "Business Application");
                page.AddRectangleAtPin("team", OfficeLength.Inches(4), OfficeLength.Inches(3.8), OfficeLength.Inches(1.7), OfficeLength.Inches(0.8), "Finance Team");
                page.AddEllipseAtPin("person", OfficeLength.Inches(6), OfficeLength.Inches(3.8), OfficeLength.Inches(0.9), OfficeLength.Inches(0.9), "Requester Person");
                page.AddStencilShapeAtPin(id: "already", stencil: VisioStencils.CollaborationBusiness.Get("team"), x: OfficeLength.Inches(8), y: OfficeLength.Inches(3.8), text: "Already stenciled");
            });
            nativeDocument1.Save();

            VisioStencilMigrationMap map = VisioStencilMigrationPresets.CollaborationBusiness(VisioStencils.CollaborationBusiness);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioStencilMigrationPlan plan = loaded.PlanStencilMigration(map);
            VisioStencilMigrationResult result = loaded.ApplyStencilMigration(map);
            loaded.Save(updatedPath);

            Assert.Equal(8, plan.Count);
            Assert.Equal(8, result.Count);
            Assert.DoesNotContain(result.Replacements, replacement => replacement.ShapeId == "already");

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("collab.lane", page.GetShape("lane")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.approval", page.GetShape("approval")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.document", page.GetShape("document")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.message", page.GetShape("message")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.meeting", page.GetShape("meeting")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.system", page.GetShape("system")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.team", page.GetShape("team")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.person", page.GetShape("person")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal("collab.team", page.GetShape("already")!.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Empty(VisioValidator.Validate(updatedPath));
        }
    }
}
