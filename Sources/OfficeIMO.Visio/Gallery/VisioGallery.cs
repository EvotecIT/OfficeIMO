using OfficeIMO.Visio.Diagrams;
using OfficeIMO.Visio.Stencils;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Generates a small gallery of polished OfficeIMO.Visio reference diagrams.
    /// </summary>
    public static class VisioGallery {
        /// <summary>
        /// Generates gallery documents into a folder and optionally validates them.
        /// </summary>
        /// <param name="folderPath">Target folder.</param>
        /// <param name="options">Gallery generation options.</param>
        public static IReadOnlyList<VisioGalleryResult> Create(string folderPath, VisioGalleryOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(folderPath);

            Directory.CreateDirectory(folderPath);
            VisioGalleryOptions resolvedOptions = options ?? new VisioGalleryOptions();
            List<VisioGalleryResult> results = new();
            results.Add(CreateResult("Approval Flowchart", Path.Combine(folderPath, "OfficeIMO Gallery - Approval Flowchart.vsdx"), CreateApprovalFlowchart, resolvedOptions));
            results.Add(CreateResult("Service Block Diagram", Path.Combine(folderPath, "OfficeIMO Gallery - Service Block Diagram.vsdx"), CreateServiceBlockDiagram, resolvedOptions));
            results.Add(CreateResult("Architecture Diagram", Path.Combine(folderPath, "OfficeIMO Gallery - Architecture Diagram.vsdx"), CreateArchitectureDiagram, resolvedOptions));
            results.Add(CreateResult("Network Diagram", Path.Combine(folderPath, "OfficeIMO Gallery - Network Diagram.vsdx"), CreateNetworkDiagram, resolvedOptions));
            results.Add(CreateResult("Swimlane Process", Path.Combine(folderPath, "OfficeIMO Gallery - Swimlane Process.vsdx"), CreateSwimlaneProcess, resolvedOptions));
            results.Add(CreateResult("Org Chart", Path.Combine(folderPath, "OfficeIMO Gallery - Org Chart.vsdx"), CreateOrgChart, resolvedOptions));
            results.Add(CreateResult("Timeline Roadmap", Path.Combine(folderPath, "OfficeIMO Gallery - Timeline Roadmap.vsdx"), CreateTimelineRoadmap, resolvedOptions));
            results.Add(CreateResult("Routed Decision Flow", Path.Combine(folderPath, "OfficeIMO Gallery - Routed Decision Flow.vsdx"), CreateRoutedDecisionFlow, resolvedOptions));
            results.Add(CreateResult("CI/CD Inventory Graph", Path.Combine(folderPath, "OfficeIMO Gallery - CI-CD Inventory Graph.vsdx"), VisioGallerySamples.CreateCiCdInventoryGraph, resolvedOptions));
            results.Add(CreateResult("Identity Authentication Graph", Path.Combine(folderPath, "OfficeIMO Gallery - Identity Authentication Graph.vsdx"), VisioGallerySamples.CreateIdentityAuthenticationGraph, resolvedOptions));
            results.Add(CreateResult("Privileged Access Review Graph", Path.Combine(folderPath, "OfficeIMO Gallery - Privileged Access Review Graph.vsdx"), VisioGallerySamples.CreatePrivilegedAccessReviewGraph, resolvedOptions));
            results.Add(CreateResult("Kubernetes Service Mesh Graph", Path.Combine(folderPath, "OfficeIMO Gallery - Kubernetes Service Mesh Graph.vsdx"), VisioGallerySamples.CreateKubernetesServiceMeshGraph, resolvedOptions));
            results.Add(CreateResult("Application Dependency Graph", Path.Combine(folderPath, "OfficeIMO Gallery - Application Dependency Graph.vsdx"), VisioGallerySamples.CreateApplicationDependencyGraph, resolvedOptions));
            results.Add(CreateResult("Data Platform Lineage Graph", Path.Combine(folderPath, "OfficeIMO Gallery - Data Platform Lineage Graph.vsdx"), VisioGallerySamples.CreateDataPlatformLineageGraph, resolvedOptions));
            results.Add(CreateResult("Hybrid Network Operations Graph", Path.Combine(folderPath, "OfficeIMO Gallery - Hybrid Network Operations Graph.vsdx"), VisioGallerySamples.CreateHybridNetworkOperationsGraph, resolvedOptions));
            results.Add(CreateResult("Process Governance Review Graph", Path.Combine(folderPath, "OfficeIMO Gallery - Process Governance Review Graph.vsdx"), VisioGallerySamples.CreateProcessGovernanceReviewGraph, resolvedOptions));
            results.Add(CreateResult("Incident Runbook Sequence", Path.Combine(folderPath, "OfficeIMO Gallery - Incident Runbook Sequence.vsdx"), VisioGallerySamples.CreateIncidentRunbookSequence, resolvedOptions));
            results.Add(CreateResult("Network Segmentation Diagram", Path.Combine(folderPath, "OfficeIMO Gallery - Network Segmentation Diagram.vsdx"), VisioGallerySamples.CreateNetworkSegmentationDiagram, resolvedOptions));
            return results;
        }

        private static VisioGalleryResult CreateResult(string name, string path, Func<string, VisioDocument> createDocument, VisioGalleryOptions options) {
            VisioDocument document = createDocument(path);
            document.Save();

            IReadOnlyList<string> packageIssues = options.ValidatePackage
                ? VisioValidator.Validate(path)
                : Array.Empty<string>();
            IReadOnlyList<VisioDiagramQualityIssue> qualityIssues = options.AnalyzeVisualQuality
                ? document.AnalyzeVisualQuality(options.QualityOptions)
                : Array.Empty<VisioDiagramQualityIssue>();
            return new VisioGalleryResult(name, path, packageIssues, qualityIssues);
        }

        private static VisioDocument CreateApprovalFlowchart(string path) {
            return VisioDocument.Create(path)
                .Flowchart("Approval Flow", flow => flow
                    .Theme(VisioStyleTheme.Modern())
                    .PageSize(OfficeLength.Inches(8.5), OfficeLength.Inches(11))
                    .Start("start", "Request received")
                    .Step("review", "Review request")
                    .Decision("approved", "Approved?")
                    .Step("publish", "Publish decision")
                    .End("done", "Done"));
        }

        private static VisioDocument CreateServiceBlockDiagram(string path) {
            return VisioDocument.Create(path)
                .BlockDiagram("Service Flow", diagram => diagram
                    .Theme(VisioStyleTheme.Technical())
                    .PageSize(OfficeLength.Inches(18), OfficeLength.Inches(9))
                    .Region("edge", "Edge", 0, 0, 2, 1)
                    .Region("core", "Core Services", 2, 0, 3, 2)
                    .Block("client", "Client", 0, 0)
                    .Block("gateway", "Gateway", 1, 0)
                    .EmphasisBlock("api", "API", 2, 0)
                    .Block("queue", "Queue", 3, 1, VisioBlockShapeKind.Data)
                    .Block("store", "Storage", 4, 0, VisioBlockShapeKind.Data)
                    .DataFlow("client", "gateway", "request")
                    .DataFlow("gateway", "api", "route")
                    .ControlFlow("api", "queue", "enqueue")
                    .DataFlow("api", "store", "persist"));
        }

        private static VisioDocument CreateArchitectureDiagram(string path) {
            return VisioDocument.Create(path)
                .ArchitectureDiagram("Jenkins on Azure", diagram => diagram
                    .Theme(VisioStyleTheme.Technical())
                    .PageSize(OfficeLength.Inches(14), OfficeLength.Inches(8.5))
                    .Region("vnet", "Virtual Network", 1, 0, 4, 3)
                    .Region("subnet", "Build Subnet", 1, 1, 4, 2)
                    .Actor("users", "Users", 0, 1)
                    .Gateway("public-ip", "Public IP", 1, 1)
                    .Service("jenkins", "Jenkins Server", 2, 1)
                    .Compute("agent", "Build Agent", 3, 1)
                    .Database("data", "Data", 2, 2)
                    .Storage("artifacts", "Artifacts", 4, 2)
                    .Security("vault", "Key Vault", 2, 0)
                    .DataFlow("users", "public-ip", "HTTPS")
                    .DataFlow("public-ip", "jenkins", "route")
                    .ControlFlow("jenkins", "agent", "scale")
                    .Dependency("jenkins", "data", "state")
                    .Dependency("jenkins", "vault", "secrets")
                    .DataFlow("agent", "artifacts", "publish"));
        }

        private static VisioDocument CreateNetworkDiagram(string path) {
            return VisioDocument.Create(path)
                .NetworkDiagram("Branch Network", network => network
                    .Theme(VisioStyleTheme.Technical())
                    .Zone("perimeter", "Perimeter", 0, 0, 3, 1)
                    .Zone("servers", "Server Zone", 3, 0, 3, 1)
                    .Zone("clients", "Client LAN", 1, 2, 5, 1)
                    .Internet("internet", "Internet", 0, 0)
                    .Firewall("firewall", "Firewall", 1, 0)
                    .Switch("core", "Core Switch", 2, 0)
                    .Server("app", "App Server", 3, 0)
                    .Database("db", "Database", 4, 0)
                    .Storage("backup", "Backup NAS", 5, 0)
                    .Workstation("pc1", "Finance PC", 1, 2)
                    .Workstation("pc2", "Support PC", 2, 2)
                    .Printer("printer", "Printer", 3, 2)
                    .Wireless("wifi", "Wi-Fi", 4, 2)
                    .Legend("legend", "solid: data\ndashed: mgmt", 5, 2)
                    .Ethernet("internet", "firewall", "WAN")
                    .Trunk("firewall", "core", "uplink")
                    .Trunk("core", "app", "10Gb")
                    .Ethernet("app", "db")
                    .Ethernet("db", "backup")
                    .Ethernet("core", "pc2")
                    .Ethernet("pc1", "pc2")
                    .Ethernet("pc2", "printer")
                    .WirelessLink("printer", "wifi", "wireless"));
        }

        private static VisioDocument CreateSwimlaneProcess(string path) {
            return VisioDocument.Create(path)
                .SwimlaneDiagram("Order Fulfillment", swim => swim
                    .Theme(VisioStyleTheme.Modern())
                    .PageSize(OfficeLength.Inches(14), OfficeLength.Inches(8.5))
                    .Lane("customer", "Customer")
                    .Lane("sales", "Sales")
                    .Lane("ops", "Operations")
                    .Phase("request", "Request")
                    .Phase("review", "Review")
                    .Phase("approval", "Approval")
                    .Phase("fulfill", "Fulfill")
                    .Start("start", "Submit order", "customer", "request")
                    .Step("qualify", "Qualify order", "sales", "review")
                    .Decision("approved", "Approved?", "sales", "approval")
                    .Step("revise", "Revise request", "customer", "approval")
                    .Step("pick", "Pick items", "ops", "approval")
                    .Data("invoice", "Create invoice", "sales", "fulfill")
                    .End("ship", "Ship order", "ops", "fulfill")
                    .Flow("start", "qualify", "handoff")
                    .Flow("qualify", "approved")
                    .Exception("approved", "revise", "no")
                    .Handoff("approved", "pick", "yes")
                    .Flow("pick", "invoice")
                    .Flow("invoice", "ship"));
        }

        private static VisioDocument CreateOrgChart(string path) {
            return VisioDocument.Create(path)
                .OrgChartDiagram("Leadership", org => org
                    .Theme(VisioStyleTheme.Modern())
                    .PageSize(OfficeLength.Inches(14), OfficeLength.Inches(8.5))
                    .Root("ceo", "Marta Nowak", "Chief Executive Officer")
                    .Assistant("ea", "Eli Green", "Executive Assistant", "ceo")
                    .Manager("cto", "Alex Chen", "Chief Technology Officer", "ceo")
                    .Manager("coo", "Sam Rivera", "Chief Operating Officer", "ceo")
                    .Manager("cfo", "Priya Shah", "Chief Financial Officer", "ceo")
                    .TeamBand("engineering", "Engineering", "cto")
                    .TeamBand("operations", "Operations", "coo")
                    .Position("platform", "Nina Patel", "Platform Lead", "cto", "engineering")
                    .Position("security", "Owen Brooks", "Security Lead", "cto", "engineering")
                    .Vacancy("sre", "Open SRE Role", "coo", "operations")
                    .External("advisor", "Taylor Reed", "Advisor", "cfo"));
        }

        private static VisioDocument CreateTimelineRoadmap(string path) {
            return VisioDocument.Create(path)
                .TimelineDiagram("Product Roadmap", timeline => timeline
                    .Theme(VisioStyleTheme.Modern())
                    .Range(new DateTime(2026, 1, 1), new DateTime(2026, 6, 30))
                    .Span("discovery", new DateTime(2026, 1, 8), new DateTime(2026, 2, 20), "Discovery", 0)
                    .Span("build", new DateTime(2026, 2, 21), new DateTime(2026, 5, 15), "Build", 1)
                    .Span("enablement", new DateTime(2026, 4, 1), new DateTime(2026, 6, 10), "Enablement", 0, VisioTimelinePlacement.Below)
                    .Milestone("kickoff", new DateTime(2026, 1, 12), "Kickoff", VisioTimelinePlacement.Above)
                    .Decision("gate", new DateTime(2026, 2, 25), "Go / no-go", VisioTimelinePlacement.Below)
                    .Risk("risk", new DateTime(2026, 3, 18), "Security review", VisioTimelinePlacement.Above)
                    .Release("preview", new DateTime(2026, 5, 20), "Public preview", VisioTimelinePlacement.Below)
                    .Milestone("ga", new DateTime(2026, 6, 25), "GA", VisioTimelinePlacement.Above));
        }

        private static VisioDocument CreateRoutedDecisionFlow(string path) {
            VisioDocument document = VisioDocument.Create(path);
            VisioStyleTheme theme = VisioStyleTheme.Minimal();
            VisioPage page = document.AddPageInches("Routed Decision", 10.5, 6.5);

            VisioShape intake = page.AddStencilShapeInches(VisioStencils.Flowchart.Get("process"), "intake", 1.8, 4.8, "Intake");
            VisioShape review = page.AddStencilShapeInches(VisioStencils.Flowchart.Get("decision"), "review", 4.7, 4.8, "Valid?");
            VisioShape accept = page.AddStencilShapeInches(VisioStencils.Flowchart.Get("process"), "accept", 7.6, 4.8, "Accept");
            VisioShape rework = page.AddStencilShapeInches(VisioStencils.Flowchart.Get("process"), "rework", 4.7, 2.1, "Rework");
            VisioShape archive = page.AddStencilShapeInches(VisioStencils.Flowchart.Get("data"), "archive", 7.6, 2.1, "Archive");

            page.SelectShapes(shape => shape.MasterNameU != null).Style(theme.Primary);
            review.ApplyStyle(theme.Decision);
            archive.ApplyStyle(theme.Success);

            page.AddConnector(intake, review, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .RouteOrthogonal()
                .ApplyStyle(theme.DataConnector);

            VisioConnector yes = page.AddConnector(review, accept, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .RouteOrthogonal()
                .PlaceLabelInches(0.55, offsetY: 0.18)
                .ApplyStyle(theme.Connector);
            yes.Label = "yes";

            VisioConnector no = page.AddConnector(review, rework, ConnectorKind.Dynamic, VisioSide.Bottom, VisioSide.Top)
                .RouteOrthogonalInches(VisioConnectorRouteStyle.VerticalThenHorizontal, -0.2)
                .PlaceLabelInches(0.55, offsetX: -0.25)
                .ApplyStyle(theme.ControlConnector);
            no.Label = "no";

            page.AddConnector(rework, archive, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .RouteThrough(new VisioConnectorWaypoint(6.15, 2.1), new VisioConnectorWaypoint(6.15, 2.8))
                .ApplyStyle(theme.ControlConnector);

            return document;
        }
    }
}
