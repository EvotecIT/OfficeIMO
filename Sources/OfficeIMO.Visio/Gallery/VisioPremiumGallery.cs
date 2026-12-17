using OfficeIMO.Visio.Diagrams;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Generates premium OfficeIMO.Visio reference diagrams used for showcase and visual baseline proof.
    /// </summary>
    public static class VisioPremiumGallery {
        private static readonly IReadOnlyList<VisioPremiumGalleryScenario> Scenarios = new[] {
            new VisioPremiumGalleryScenario("Premium Cloud Architecture", "Premium - Cloud Architecture.vsdx", CreateCloudArchitecture),
            new VisioPremiumGalleryScenario("Premium Network Segmentation", "Premium - Network Segmentation.vsdx", CreateNetworkSegmentation),
            new VisioPremiumGalleryScenario("Premium Executive Dependencies", "Premium - Executive Dependencies.vsdx", CreateExecutiveDependencyGraph),
            new VisioPremiumGalleryScenario("Premium Technical Topology", "Premium - Technical Topology.vsdx", CreateTechnicalTopology),
            new VisioPremiumGalleryScenario("Premium Print Audit Trail", "Premium - Print Audit Trail.vsdx", CreatePrintAuditTrail),
            new VisioPremiumGalleryScenario("Premium Incident Sequence", "Premium - Incident Sequence.vsdx", CreateIncidentSequence),
            new VisioPremiumGalleryScenario("Premium Release Timeline", "Premium - Release Timeline.vsdx", CreateReleaseTimeline),
            new VisioPremiumGalleryScenario("Premium Governed Process", "Premium - Governed Process.vsdx", CreateGovernedSwimlane)
        };

        /// <summary>
        /// Gets the premium gallery scenario names in gallery generation order.
        /// </summary>
        public static IReadOnlyList<string> ScenarioNames { get; } = CreateScenarioNames();

        /// <summary>
        /// Generates premium gallery documents into a folder and optionally validates them.
        /// </summary>
        /// <param name="folderPath">Target folder.</param>
        /// <param name="options">Gallery generation options.</param>
        public static IReadOnlyList<VisioGalleryResult> Create(string folderPath, VisioGalleryOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(folderPath);

            Directory.CreateDirectory(folderPath);
            VisioGalleryOptions resolvedOptions = options ?? new VisioGalleryOptions();
            List<VisioGalleryResult> results = new(Scenarios.Count);
            for (int i = 0; i < Scenarios.Count; i++) {
                results.Add(CreateResult(Scenarios[i], folderPath, resolvedOptions));
            }

            return results;
        }

        /// <summary>
        /// Generates one premium gallery document into a folder and optionally validates it.
        /// </summary>
        /// <param name="folderPath">Target folder.</param>
        /// <param name="scenarioName">Scenario name from <see cref="ScenarioNames"/>.</param>
        /// <param name="options">Gallery generation options.</param>
        public static VisioGalleryResult CreateScenario(string folderPath, string scenarioName, VisioGalleryOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(folderPath);

            ArgumentException.ThrowIfNullOrWhiteSpace(scenarioName);

            Directory.CreateDirectory(folderPath);
            VisioPremiumGalleryScenario scenario = FindScenario(scenarioName);
            return CreateResult(scenario, folderPath, options ?? new VisioGalleryOptions());
        }

        private static VisioGalleryResult CreateResult(VisioPremiumGalleryScenario scenario, string folderPath, VisioGalleryOptions options) {
            string filePath = Path.Combine(folderPath, scenario.FileName);
            VisioDocument document = scenario.CreateDocument(filePath);
            document.Save();

            IReadOnlyList<string> packageIssues = options.ValidatePackage
                ? VisioValidator.Validate(filePath)
                : Array.Empty<string>();
            IReadOnlyList<VisioDiagramQualityIssue> qualityIssues = options.AnalyzeVisualQuality
                ? document.AnalyzeVisualQuality(options.QualityOptions)
                : Array.Empty<VisioDiagramQualityIssue>();
            return new VisioGalleryResult(scenario.Name, filePath, packageIssues, qualityIssues);
        }

        private static VisioPremiumGalleryScenario FindScenario(string scenarioName) {
            for (int i = 0; i < Scenarios.Count; i++) {
                if (string.Equals(Scenarios[i].Name, scenarioName, StringComparison.Ordinal)) {
                    return Scenarios[i];
                }
            }

            throw new ArgumentException("Unknown premium Visio gallery scenario: " + scenarioName, nameof(scenarioName));
        }

        private static IReadOnlyList<string> CreateScenarioNames() {
            string[] names = new string[Scenarios.Count];
            for (int i = 0; i < Scenarios.Count; i++) {
                names[i] = Scenarios[i].Name;
            }

            return names;
        }

        private static VisioDocument CreateCloudArchitecture(string filePath) {
            return VisioDocument.Create(filePath)
                .ArchitectureDiagram("Premium Cloud Architecture", diagram => diagram
                    .Title("Customer Portal - Production Architecture")
                    .Legend()
                    .Theme(VisioStyleTheme.Cloud())
                    .PageSize(OfficeLength.Inches(18), OfficeLength.Inches(8.5))
                    .Margins(OfficeLength.Inches(0.85), OfficeLength.Inches(0.85))
                    .Spacing(OfficeLength.Inches(0.95), OfficeLength.Inches(0.9))
                    .ComponentSize(OfficeLength.Inches(1.55), OfficeLength.Inches(0.86))
                    .Region("edge", "Edge and Identity", 0, 0, 2, 3)
                    .Region("runtime", "Runtime Services", 2, 0, 3, 3)
                    .Region("data", "Data Platform", 5, 0, 2, 3)
                    .Actor("users", "Customers", 0, 1)
                    .Security("identity", "Identity", 1, 0)
                    .Gateway("front-door", "Front Door", 1, 1)
                    .Service("portal", "Portal", 2, 1)
                    .Service("api", "API", 3, 1)
                    .Queue("events", "Events", 3, 2)
                    .Compute("worker", "Worker", 4, 2)
                    .Database("sql", "SQL", 5, 1)
                    .Storage("archive", "Archive", 6, 2)
                    .DataFlow("users", "front-door", "HTTPS")
                    .Dependency("front-door", "identity", "auth")
                    .DataFlow("front-door", "portal", "route")
                    .ControlFlow("portal", "api", "REST")
                    .ControlFlow("api", "events", "publish")
                    .ControlFlow("events", "worker", "trigger")
                    .DataFlow("api", "sql", "SQL")
                    .DataFlow("worker", "archive", "export")
                    .Callout("sql", "confidential", "PII data boundary", VisioSide.Right));
        }

        private static VisioDocument CreateNetworkSegmentation(string filePath) {
            return VisioDocument.Create(filePath)
                .NetworkDiagram("Premium Network Segmentation", network => network
                    .Title("Branch Network - Segmented Access")
                    .Theme(VisioStyleTheme.Enterprise())
                    .PageSize(OfficeLength.Inches(18), OfficeLength.Inches(10.5))
                    .Margins(OfficeLength.Inches(0.85), OfficeLength.Inches(0.85))
                    .Spacing(OfficeLength.Inches(1.2), OfficeLength.Inches(0.95))
                    .NodeSize(OfficeLength.Inches(1.35), OfficeLength.Inches(0.78))
                    .Zone("perimeter", "Perimeter", 0, 0, 3, 2)
                    .Zone("servers", "Server Zone", 3, 0, 4, 3)
                    .Zone("clients", "Client LAN", 0, 3, 3, 2)
                    .Internet("internet", "Internet", 0, 1)
                    .Firewall("edge", "Edge Firewall", 1, 1)
                    .Switch("core", "Core Switch", 2, 1)
                    .Server("jump", "Jump Host", 4, 0)
                    .Server("app", "App Server", 4, 1)
                    .Database("db", "Database", 5, 1)
                    .Storage("backup", "Backup NAS", 4, 2)
                    .Switch("access", "Access Switch", 1, 3)
                    .Workstation("finance", "Finance PC", 0, 4)
                    .Workstation("support", "Support PC", 1, 4)
                    .Wireless("wifi", "Guest Wi-Fi", 2, 4)
                    .Ethernet("internet", "edge", "WAN")
                    .Trunk("edge", "core", "uplink")
                    .Management("core", "jump", "admin")
                    .Trunk("core", "app", "10Gb")
                    .Ethernet("app", "db", "SQL")
                    .Management("app", "backup", "backup")
                    .Trunk("core", "access", "client trunk")
                    .Ethernet("access", "finance", "wired")
                    .Ethernet("access", "support", "wired")
                    .WirelessLink("access", "wifi", "guest")
                    .Callout("core", "VLAN 20/30 and guest access", VisioSide.Top));
        }

        private static VisioDocument CreateExecutiveDependencyGraph(string filePath) {
            VisioDocument document = VisioDocument.Create(filePath);
            document.UseMastersByDefault = true;

            VisioDocument result = document.GraphDiagram("Premium Executive Dependencies", graph => graph
                    .Title("Revenue Platform - Critical Path")
                    .Theme(VisioStyleTheme.Enterprise())
                    .Layout(VisioGraphLayout.Layered)
                    .Direction(VisioGraphDirection.LeftToRight)
                    .PageSize(OfficeLength.Inches(16.5), OfficeLength.Inches(6.8))
                    .Margins(OfficeLength.Inches(0.8), OfficeLength.Inches(0.85), OfficeLength.Inches(0.8), OfficeLength.Inches(0.9))
                    .NodeSize(OfficeLength.Inches(1.35), OfficeLength.Inches(0.78))
                    .Spacing(OfficeLength.Inches(0.72), OfficeLength.Inches(0.9))
                    .StencilNode("sales", "Sales", VisioStencils.Architecture, "actor", "client")
                    .StencilNode("portal", "Portal", VisioStencils.Architecture, "service", "app")
                    .StencilNode("checkout", "Checkout", VisioStencils.Architecture, "service", "api")
                    .StencilNode("risk", "Risk", VisioStencils.Architecture, "security", "policy")
                    .StencilNode("payments", "Payments", VisioStencils.Architecture, "service", "api")
                    .StencilNode("ledger", "Ledger", VisioStencils.Architecture, "database", "sql")
                    .StencilNode("warehouse", "Warehouse", VisioStencils.Architecture, "storage", "object-store")
                    .Root("sales")
                    .NamedControlEdge("sales-portal", "sales", "portal", "qualified lead")
                    .NamedControlEdge("portal-checkout", "portal", "checkout", "order")
                    .NamedControlEdge("checkout-risk", "checkout", "risk", "score")
                    .NamedControlEdge("risk-payments", "risk", "payments", "approved")
                    .NamedDataEdge("payments-ledger", "payments", "ledger", "settle")
                    .NamedDataEdge("checkout-warehouse", "checkout", "warehouse", "reserve")
                    .NodeShapeData("portal", "Owner", "Digital", "Owner", VisioShapeDataType.String)
                    .NodeShapeData("payments", "Criticality", "Tier 0", "Criticality", VisioShapeDataType.String)
                    .NodeShapeData("warehouse", "Status", "Watch", "Status", VisioShapeDataType.FixedList, "Operational health", "Healthy;Watch;Critical")
                    .NodeShapeData("warehouse", "Slo", "91", "SLO", VisioShapeDataType.Number, "Current service objective score")
                    .EdgeShapeData("payments-ledger", "Sla", "15 minutes", "SLA", VisioShapeDataType.String));

            VisioPage page = result.Pages[0];
            VisioDataGraphic graphic = VisioDataGraphic.Create();
            graphic.Placement = VisioDataGraphicPlacement.Right;
            graphic.GapInches = 0.42D;
            graphic.ItemSpacingInches = 0.62D;
            graphic.Badge("Status", style: new VisioShapeStyle(Color.FromRgb(255, 247, 237), Color.FromRgb(234, 88, 12), 0.01D) {
                TextStyle = new VisioTextStyle {
                    FontFamily = "Aptos",
                    FontSizePoints = 7.5D,
                    Bold = true,
                    Color = Color.FromRgb(124, 45, 18),
                    HorizontalAlignment = OfficeAlignment.Center,
                    VerticalAlignment = OfficeTextVerticalAlignment.Center
                }
            });
            graphic.Bar("Slo", maximumValue: 100, label: "SLO", fillStyle: new VisioShapeStyle(Color.FromRgb(14, 165, 233), Color.FromRgb(2, 132, 199), 0.006D));
            page.SelectWithShapeData("Status", "Watch").AddDataGraphics(graphic);

            return result;
        }

        private static VisioDocument CreateTechnicalTopology(string filePath) {
            return VisioDocument.Create(filePath)
                .BlockDiagram("Premium Technical Topology", diagram => diagram
                    .Title("Zero Trust Runtime - Technical Topology")
                    .Theme(VisioStyleTheme.Technical())
                    .PageSize(OfficeLength.Inches(17.4), OfficeLength.Inches(9.2))
                    .Margins(OfficeLength.Inches(0.75), OfficeLength.Inches(0.75))
                    .Region("edge-zone", "Edge", 0, 0, 2, 3)
                    .Region("runtime-zone", "Runtime Mesh", 2, 0, 2, 3)
                    .Region("data-zone", "State", 4, 0, 1, 3)
                    .Block("endpoint", "Endpoint", 0, 1)
                    .Block("ingress", "Ingress", 1, 1, VisioBlockShapeKind.Decision)
                    .EmphasisBlock("api", "API Pod", 2, 1)
                    .Block("policy", "Policy", 3, 0, VisioBlockShapeKind.Decision)
                    .Block("worker", "Worker Pool", 3, 1)
                    .Block("events", "Event Bus", 2, 2, VisioBlockShapeKind.Data)
                    .Block("cache", "Cache", 4, 1, VisioBlockShapeKind.Data)
                    .Block("vault", "Secrets", 4, 0, VisioBlockShapeKind.Decision)
                    .ControlFlow("endpoint", "ingress", "mTLS")
                    .ControlFlow("ingress", "api", "route")
                    .ControlFlow("api", "policy", "authorize")
                    .ControlFlow("policy", "worker", "allow")
                    .ControlFlow("policy", "vault", "secret")
                    .DataFlow("api", "events", "publish")
                    .DataFlow("worker", "cache", "read/write"));
        }

        private static VisioDocument CreatePrintAuditTrail(string filePath) {
            return VisioDocument.Create(filePath)
                .Flowchart("Premium Print Audit Trail", flow => flow
                    .Title("Quarter-End Access Review - Print Audit Trail")
                    .Theme(VisioStyleTheme.Print())
                    .PageSize(OfficeLength.Inches(8.5), OfficeLength.Inches(13.5))
                    .Spacing(OfficeLength.Inches(0.36))
                    .Start("start", "Review window opens")
                    .Data("snapshot", "Export access snapshot")
                    .Step("owner-review", "Owner review")
                    .Decision("evidence-complete", "Evidence complete?")
                    .Step("remediate", "Remediate gaps")
                    .Step("evidence", "Attach evidence")
                    .End("archive", "Archive signed record"));
        }

        private static VisioDocument CreateIncidentSequence(string filePath) {
            return VisioDocument.Create(filePath)
                .SequenceDiagram("Premium Incident Sequence", sequence => sequence
                    .Title("Payment Timeout - Detection and Recovery")
                    .Theme(VisioStyleTheme.DarkSafe())
                    .PageSize(OfficeLength.Inches(14), OfficeLength.Inches(6.8))
                    .Margins(OfficeLength.Inches(0.8), OfficeLength.Inches(0.75), OfficeLength.Inches(0.8), OfficeLength.Inches(0.75))
                    .ParticipantSize(OfficeLength.Inches(1.25), OfficeLength.Inches(0.62))
                    .Spacing(OfficeLength.Inches(1.7), OfficeLength.Inches(0.74), OfficeLength.Inches(0.68))
                    .Actor("support", "Support")
                    .Participant("monitor", "Monitor")
                    .Control("api", "Payments API")
                    .Participant("queue", "Retry Queue")
                    .Database("ledger", "Ledger")
                    .Call("monitor", "support", "Alert: timeout spike", "alert")
                    .Call("support", "api", "Check health", "check")
                    .Return("api", "support", "Gateway latency")
                    .Async("support", "queue", "Pause retries", "pause")
                    .Call("api", "ledger", "Verify settlement", "verify")
                    .Return("ledger", "api", "Consistent")
                    .Async("queue", "api", "Resume controlled drain", "resume")
                    .SelfMessage("support", "Update incident record", id: "record")
                    .Activation("support", 0, 7, "support-active")
                    .Activation("api", 1, 6, "api-active")
                    .Activation("queue", 3, 6, "queue-active")
                    .Fragment("alt recovery", 2, 6, new[] { "support", "api", "queue", "ledger" }, "recovery-fragment")
                    .FragmentGuard("recovery-fragment", "[timeout elevated]", 2, "latency-guard")
                    .FragmentPartition("recovery-fragment", "[settlement confirmed]", 5, "settlement-partition")
                    .Note("support", "Runbook active", 2, VisioSide.Right, "runbook-note"));
        }

        private static VisioDocument CreateReleaseTimeline(string filePath) {
            return VisioDocument.Create(filePath)
                .TimelineDiagram("Premium Release Timeline", timeline => timeline
                    .Title("Visio Premium Gallery Roadmap")
                    .Theme(VisioStyleTheme.Process())
                    .PageSize(OfficeLength.Inches(13.5), OfficeLength.Inches(5.8))
                    .Margins(OfficeLength.Inches(0.65), OfficeLength.Inches(0.55), OfficeLength.Inches(0.65), OfficeLength.Inches(0.55))
                    .AxisY(OfficeLength.Inches(2.35))
                    .MilestoneSize(OfficeLength.Inches(0.22), OfficeLength.Inches(1.45), OfficeLength.Inches(0.48))
                    .SpanSize(OfficeLength.Inches(0.3), OfficeLength.Inches(0.14))
                    .Range(new DateTime(2026, 6, 1), new DateTime(2026, 9, 30))
                    .Span("gallery", new DateTime(2026, 6, 3), new DateTime(2026, 7, 12), "Premium gallery", 0)
                    .Span("stencils", new DateTime(2026, 6, 18), new DateTime(2026, 8, 9), "Stencil packs", 1)
                    .Span("baselines", new DateTime(2026, 7, 15), new DateTime(2026, 9, 10), "Visual baselines", 0, VisioTimelinePlacement.Below)
                    .Milestone("brief", new DateTime(2026, 6, 5), "Design brief", VisioTimelinePlacement.Above)
                    .Decision("gate", new DateTime(2026, 7, 19), "Visual gate", VisioTimelinePlacement.Below)
                    .Risk("risk", new DateTime(2026, 8, 14), "Export drift", VisioTimelinePlacement.Above)
                    .Release("preview", new DateTime(2026, 9, 4), "Preview", VisioTimelinePlacement.Below)
                    .Milestone("ship", new DateTime(2026, 9, 24), "Ship", VisioTimelinePlacement.Above));
        }

        private static VisioDocument CreateGovernedSwimlane(string filePath) {
            return VisioDocument.Create(filePath)
                .SwimlaneDiagram("Premium Governed Process", swim => swim
                    .Title("Access Request - Governed Fulfillment")
                    .Theme(VisioStyleTheme.Process())
                    .PageSize(OfficeLength.Inches(14), OfficeLength.Inches(8.5))
                    .Margins(OfficeLength.Inches(0.7), OfficeLength.Inches(0.7), OfficeLength.Inches(0.7), OfficeLength.Inches(0.7))
                    .GridSize(OfficeLength.Inches(2.65), OfficeLength.Inches(1.55), OfficeLength.Inches(1.45), OfficeLength.Inches(0.55))
                    .ActivitySize(OfficeLength.Inches(1.72), OfficeLength.Inches(0.74))
                    .Lane("requester", "Requester")
                    .Lane("manager", "Manager")
                    .Lane("identity", "Identity")
                    .Lane("security", "Security")
                    .Phase("submit", "Submit")
                    .Phase("approve", "Approve")
                    .Phase("provision", "Provision")
                    .Phase("review", "Review")
                    .Start("request", "Submit request", "requester", "submit")
                    .Step("manager-review", "Business approval", "manager", "approve")
                    .Decision("sensitive", "Sensitive?", "security", "approve")
                    .Step("provision", "Provision access", "identity", "provision")
                    .Data("evidence", "Record evidence", "identity", "review")
                    .End("notify", "Notify requester", "requester", "review")
                    .Handoff("request", "manager-review", "handoff")
                    .Flow("manager-review", "sensitive")
                    .Exception("sensitive", "manager-review")
                    .Handoff("sensitive", "provision")
                    .Flow("provision", "evidence")
                    .Flow("evidence", "notify")
                    .Callout("evidence", "Retention: 1 year", VisioSide.Bottom));
        }

        private sealed class VisioPremiumGalleryScenario {
            internal VisioPremiumGalleryScenario(string name, string fileName, Func<string, VisioDocument> createDocument) {
                Name = name;
                FileName = fileName;
                CreateDocument = createDocument;
            }

            internal string Name { get; }
            internal string FileName { get; }
            internal Func<string, VisioDocument> CreateDocument { get; }
        }
    }
}
