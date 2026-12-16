using OfficeIMO.Visio.Diagrams;
using OfficeIMO.Visio.Stencils;

namespace OfficeIMO.Visio {
    internal static partial class VisioGallerySamples {
        /// <summary>
        /// Creates a data-driven CI/CD inventory graph that demonstrates node, edge, cluster, Shape Data, hyperlink, stencil, and legend support.
        /// </summary>
        /// <param name="path">Target VSDX file path.</param>
        internal static VisioDocument CreateCiCdInventoryGraph(string path) {
            VisioGraphNodeRecord engineer = CreateNode("engineer", "Engineer", VisioStencils.CollaborationBusiness, "person", "actor");
            engineer.IsRoot = true;
            engineer.ShapeData.Add("Owner", "Platform Engineering");

            VisioGraphNodeRecord repository = CreateNode("repo", "Source Repo", VisioStencils.CollaborationBusiness, "document", "record");
            repository.ShapeData.Add("System", "Git");

            VisioGraphNodeRecord pipeline = CreateNode("pipeline", "Build Pipeline", VisioStencils.DataPlatform, "pipeline", "job");
            pipeline.ShapeData.Add("Sla", "15 minutes");
            pipeline.HyperlinkAddress = "https://example.org/pipelines/customer-api";
            pipeline.HyperlinkDescription = "Pipeline definition";

            VisioGraphNodeRecord agent = CreateNode("agent", "Build Agent", VisioStencils.Infrastructure, "server", "compute");
            agent.ShapeData.Add("Pool", "Linux");

            VisioGraphNodeRecord registry = CreateNode("registry", "Image Registry", VisioStencils.DataPlatform, "catalog", "metadata");
            registry.ShapeData.Add("Retention", "90 days");

            VisioGraphNodeRecord cluster = CreateNode("cluster", "AKS Cluster", VisioStencils.ContainersKubernetes, "kubernetes", "aks");
            cluster.ShapeData.Add("Environment", "Production");

            VisioGraphNodeRecord secrets = CreateNode("secrets", "Secret Store", VisioStencils.Cloud, "secret", "vault");
            secrets.ShapeData.Add("Rotation", "30 days");

            VisioGraphNodeRecord monitor = CreateNode("monitor", "Observability", VisioStencils.Cloud, "monitoring", "metrics");
            monitor.ShapeData.Add("Signal", "Logs; Metrics; Alerts");

            VisioGraphEdgeRecord commit = new("engineer", "repo") {
                Label = "commit"
            };
            VisioGraphEdgeRecord trigger = new("repo", "pipeline") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "trigger"
            };
            VisioGraphEdgeRecord schedule = new("pipeline", "agent") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "run"
            };
            VisioGraphEdgeRecord publish = new("agent", "registry") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "image"
            };
            publish.ShapeData.Add("Protocol", "OCI");

            VisioGraphEdgeRecord deploy = new("registry", "cluster") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "deploy"
            };
            deploy.ShapeData.Add("Gate", "signed image");

            VisioGraphEdgeRecord secretFlow = new("secrets", "cluster") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "secrets"
            };
            VisioGraphEdgeRecord telemetry = new("cluster", "monitor") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "telemetry"
            };
            VisioGraphEdgeRecord onCall = new("engineer", "monitor") {
                Label = "on-call",
                Directed = false
            };

            VisioGraphClusterRecord delivery = new("delivery-cluster", "Delivery Control Plane", new[] { "repo", "pipeline", "agent", "registry" });
            delivery.ShapeData.Add("Owner", "DevEx");
            delivery.HyperlinkAddress = "https://example.org/runbooks/delivery";
            delivery.HyperlinkDescription = "Delivery runbook";

            VisioGraphClusterRecord runtime = new("runtime-cluster", "Runtime", new[] { "cluster", "secrets", "monitor" });
            runtime.ShapeData.Add("Owner", "SRE");
            runtime.HyperlinkAddress = "https://example.org/runbooks/runtime";
            runtime.HyperlinkDescription = "Runtime runbook";

            return VisioDocument.Create(path)
                .GraphDiagram("CI/CD Inventory Graph", graph => graph
                    .Title("CI/CD Pipeline and Runtime Inventory")
                    .Theme(VisioStyleTheme.Technical())
                    .Layout(VisioGraphLayout.Layered)
                    .Direction(VisioGraphDirection.LeftToRight)
                    .Legend()
                    .PageSize(OfficeLength.Inches(16.5), OfficeLength.Inches(7.5))
                    .Margins(OfficeLength.Inches(0.8), OfficeLength.Inches(0.85), OfficeLength.Inches(0.8), OfficeLength.Inches(0.75))
                    .NodeSize(OfficeLength.Inches(1.35), OfficeLength.Inches(0.74))
                    .Spacing(OfficeLength.Inches(0.72), OfficeLength.Inches(0.86))
                    .Import(
                        new[] { engineer, repository, pipeline, agent, registry, cluster, secrets, monitor },
                        new[] { commit, trigger, schedule, publish, deploy, secretFlow, telemetry, onCall },
                        new[] { delivery, runtime }));
        }

        /// <summary>
        /// Creates a data-driven identity authentication graph that demonstrates trust boundaries, control/data flows, Shape Data, and stencil profiles.
        /// </summary>
        /// <param name="path">Target VSDX file path.</param>
        internal static VisioDocument CreateIdentityAuthenticationGraph(string path) {
            VisioGraphNodeRecord user = CreateNode("user", "User", VisioStencils.SecurityIdentity, "user", "person");
            user.IsRoot = true;
            user.ShapeData.Add("AuthType", "Interactive");

            VisioGraphNodeRecord device = CreateNode("device", "Managed Device", VisioStencils.Network, "workstation", "endpoint");
            device.ShapeData.Add("Compliance", "Required");

            VisioGraphNodeRecord app = CreateNode("app", "SaaS App", VisioStencils.CollaborationBusiness, "system", "application");
            app.ShapeData.Add("Audience", "Employees");

            VisioGraphNodeRecord idp = CreateNode("idp", "Identity Provider", VisioStencils.SecurityIdentity, "idp", "entra", "oidc");
            idp.ShapeData.Add("Protocol", "OIDC");
            idp.HyperlinkAddress = "https://example.org/runbooks/identity-provider";
            idp.HyperlinkDescription = "Identity provider runbook";

            VisioGraphNodeRecord policy = CreateNode("policy", "Conditional Access", VisioStencils.SecurityIdentity, "policy", "conditional-access");
            policy.ShapeData.Add("Decision", "Allow, challenge, or block");

            VisioGraphNodeRecord mfa = CreateNode("mfa", "MFA Challenge", VisioStencils.SecurityIdentity, "key", "credential");
            mfa.ShapeData.Add("Factor", "FIDO2 or app approval");

            VisioGraphNodeRecord groups = CreateNode("groups", "RBAC Groups", VisioStencils.SecurityIdentity, "group", "role");
            groups.ShapeData.Add("Source", "Directory groups");

            VisioGraphNodeRecord audit = CreateNode("audit", "Audit Log", VisioStencils.SecurityIdentity, "audit", "evidence");
            audit.ShapeData.Add("Retention", "365 days");
            audit.HyperlinkAddress = "https://example.org/security/audit";
            audit.HyperlinkDescription = "Audit workspace";

            VisioGraphEdgeRecord launch = new("user", "device") {
                Label = "sign in"
            };
            VisioGraphEdgeRecord request = new("device", "app") {
                Label = "access request"
            };
            VisioGraphEdgeRecord redirect = new("app", "idp") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "redirect"
            };
            redirect.ShapeData.Add("Protocol", "OIDC");

            VisioGraphEdgeRecord evaluate = new("idp", "policy") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "evaluate"
            };
            evaluate.ShapeData.Add("Signals", "user, device, risk");

            VisioGraphEdgeRecord challenge = new("policy", "mfa") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "challenge"
            };
            VisioGraphEdgeRecord claims = new("groups", "idp") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "claims"
            };
            VisioGraphEdgeRecord token = new("idp", "app") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "token"
            };
            token.ShapeData.Add("Lifetime", "60 minutes");

            VisioGraphEdgeRecord evidence = new("idp", "audit") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "sign-in log"
            };
            VisioGraphEdgeRecord review = new("groups", "audit") {
                Label = "access review",
                Directed = false
            };

            VisioGraphClusterRecord userContext = new("user-context", "User Context", new[] { "user", "device" });
            userContext.ShapeData.Add("Boundary", "Managed endpoint");

            VisioGraphClusterRecord trustBoundary = new("trust-boundary", "Identity Trust Boundary", new[] { "idp", "policy", "mfa", "groups", "audit" });
            trustBoundary.ShapeData.Add("Owner", "Identity Security");
            trustBoundary.HyperlinkAddress = "https://example.org/runbooks/conditional-access";
            trustBoundary.HyperlinkDescription = "Conditional access runbook";

            return VisioDocument.Create(path)
                .GraphDiagram("Identity Authentication Graph", graph => graph
                    .Title("Active Directory Identity Authentication Flow")
                    .Theme(VisioStyleTheme.Enterprise())
                    .Layout(VisioGraphLayout.Layered)
                    .Direction(VisioGraphDirection.LeftToRight)
                    .Legend()
                    .PageSize(OfficeLength.Inches(17.2), OfficeLength.Inches(7.8))
                    .Margins(OfficeLength.Inches(0.8), OfficeLength.Inches(0.85), OfficeLength.Inches(0.8), OfficeLength.Inches(0.75))
                    .NodeSize(OfficeLength.Inches(1.35), OfficeLength.Inches(0.74))
                    .Spacing(OfficeLength.Inches(0.78), OfficeLength.Inches(0.86))
                    .Import(
                        new[] { user, device, app, idp, policy, mfa, groups, audit },
                        new[] { launch, request, redirect, evaluate, challenge, claims, token, evidence, review },
                        new[] { userContext, trustBoundary }));
        }

        /// <summary>
        /// Creates a data-driven Kubernetes service-mesh graph that demonstrates clusters, service communication, security/data flows, and stencil profiles.
        /// </summary>
        /// <param name="path">Target VSDX file path.</param>
        internal static VisioDocument CreateKubernetesServiceMeshGraph(string path) {
            VisioGraphNodeRecord ingress = CreateNode("ingress", "Ingress", VisioStencils.ContainersKubernetes, "ingress", "gateway");
            ingress.IsRoot = true;
            ingress.ShapeData.Add("Protocol", "HTTPS");

            VisioGraphNodeRecord frontend = CreateNode("frontend", "Frontend Pod", VisioStencils.ContainersKubernetes, "pod", "workload");
            frontend.ShapeData.Add("Namespace", "shop");

            VisioGraphNodeRecord api = CreateNode("api", "API Service", VisioStencils.ContainersKubernetes, "service", "svc");
            api.ShapeData.Add("MeshPolicy", "mTLS strict");
            api.HyperlinkAddress = "https://example.org/runbooks/service-mesh-api";
            api.HyperlinkDescription = "API mesh runbook";

            VisioGraphNodeRecord worker = CreateNode("worker", "Worker Pod", VisioStencils.ContainersKubernetes, "pod", "container");
            worker.ShapeData.Add("Replicas", "6");

            VisioGraphNodeRecord config = CreateNode("config", "Config Map", VisioStencils.ContainersKubernetes, "config");
            config.ShapeData.Add("Reload", "Rolling");

            VisioGraphNodeRecord secrets = CreateNode("mesh-secrets", "Mesh Secrets", VisioStencils.ContainersKubernetes, "secret", "credential");
            secrets.ShapeData.Add("Rotation", "24h");

            VisioGraphNodeRecord stream = CreateNode("stream", "Event Stream", VisioStencils.DataPlatform, "stream", "event-stream");
            stream.ShapeData.Add("Topic", "orders");

            VisioGraphNodeRecord database = CreateNode("database", "Orders DB", VisioStencils.DataPlatform, "database", "sql");
            database.ShapeData.Add("Classification", "Confidential");

            VisioGraphNodeRecord monitor = CreateNode("monitor", "Mesh Telemetry", VisioStencils.Cloud, "monitoring", "observability");
            monitor.ShapeData.Add("Signal", "traces, metrics, logs");

            VisioGraphEdgeRecord route = new("ingress", "frontend") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "route"
            };
            VisioGraphEdgeRecord callApi = new("frontend", "api") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "mTLS call"
            };
            callApi.ShapeData.Add("Protocol", "HTTP/2");

            VisioGraphEdgeRecord enqueue = new("api", "stream") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "events"
            };
            enqueue.ShapeData.Add("Format", "CloudEvents");

            VisioGraphEdgeRecord consume = new("stream", "worker") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "consume"
            };
            VisioGraphEdgeRecord write = new("worker", "database") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "write"
            };
            write.ShapeData.Add("Port", "5432");

            VisioGraphEdgeRecord configFlow = new("config", "api") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "settings"
            };
            VisioGraphEdgeRecord secretFlow = new("mesh-secrets", "api") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "certs"
            };
            VisioGraphEdgeRecord tracesApi = new("api", "monitor") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "traces"
            };
            VisioGraphEdgeRecord tracesWorker = new("worker", "monitor") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "metrics"
            };

            VisioGraphClusterRecord mesh = new("mesh-cluster", "Service Mesh", new[] { "frontend", "api", "config", "mesh-secrets" });
            mesh.ShapeData.Add("Owner", "Platform Mesh");
            mesh.HyperlinkAddress = "https://example.org/runbooks/service-mesh";
            mesh.HyperlinkDescription = "Service mesh runbook";

            VisioGraphClusterRecord state = new("state-cluster", "Async State and Telemetry", new[] { "worker", "stream", "database", "monitor" });
            state.ShapeData.Add("Owner", "SRE");

            return VisioDocument.Create(path)
                .GraphDiagram("Kubernetes Service Mesh Graph", graph => graph
                    .Title("Kubernetes Service Mesh Topology")
                    .Theme(VisioStyleTheme.Cloud())
                    .Layout(VisioGraphLayout.Layered)
                    .Direction(VisioGraphDirection.LeftToRight)
                    .Legend()
                    .PageSize(OfficeLength.Inches(18.4), OfficeLength.Inches(8.1))
                    .Margins(OfficeLength.Inches(0.8), OfficeLength.Inches(0.85), OfficeLength.Inches(0.8), OfficeLength.Inches(0.75))
                    .NodeSize(OfficeLength.Inches(1.35), OfficeLength.Inches(0.74))
                    .Spacing(OfficeLength.Inches(0.74), OfficeLength.Inches(0.84))
                    .Import(
                        new[] { ingress, frontend, api, worker, config, secrets, stream, database, monitor },
                        new[] { route, callApi, enqueue, consume, write, configFlow, secretFlow, tracesApi, tracesWorker },
                        new[] { mesh, state }));
        }

        /// <summary>
        /// Creates a data-driven Azure application dependency graph that demonstrates cloud, security, data, and collaboration stencils.
        /// </summary>
        /// <param name="path">Target VSDX file path.</param>
        internal static VisioDocument CreateApplicationDependencyGraph(string path) {
            VisioGraphNodeRecord users = CreateNode("users", "Customers", VisioStencils.CollaborationBusiness, "person", "actor");
            users.IsRoot = true;
            users.ShapeData.Add("Channel", "Web and mobile");

            VisioGraphNodeRecord edge = CreateNode("edge", "Front Door", VisioStencils.Cloud, "gateway", "ingress");
            edge.ShapeData.Add("Tier", "Global edge");

            VisioGraphNodeRecord waf = CreateNode("waf", "WAF Policy", VisioStencils.SecurityIdentity, "firewall", "waf");
            waf.ShapeData.Add("Mode", "Prevention");

            VisioGraphNodeRecord portal = CreateNode("portal", "Portal App", VisioStencils.Cloud, "service", "paas");
            portal.ShapeData.Add("Owner", "Digital");
            portal.HyperlinkAddress = "https://example.org/apps/customer-portal";
            portal.HyperlinkDescription = "Portal app runbook";

            VisioGraphNodeRecord api = CreateNode("api", "Customer API", VisioStencils.DataPlatform, "api", "endpoint");
            api.ShapeData.Add("Sla", "99.95%");

            VisioGraphNodeRecord events = CreateNode("events", "Event Bus", VisioStencils.Cloud, "queue", "event");
            events.ShapeData.Add("Topic", "customer-events");

            VisioGraphNodeRecord worker = CreateNode("worker", "Processor", VisioStencils.Cloud, "function", "serverless");
            worker.ShapeData.Add("Runtime", "Functions");

            VisioGraphNodeRecord sql = CreateNode("sql", "Customer SQL", VisioStencils.DataPlatform, "database", "sql");
            sql.ShapeData.Add("Classification", "Confidential");

            VisioGraphNodeRecord lake = CreateNode("lake", "Data Lake", VisioStencils.DataPlatform, "lake", "analytics");
            lake.ShapeData.Add("Retention", "7 years");

            VisioGraphNodeRecord monitor = CreateNode("monitor", "Monitoring", VisioStencils.Cloud, "monitoring", "metrics");
            monitor.ShapeData.Add("Signal", "Availability, traces, alerts");

            VisioGraphEdgeRecord browse = new("users", "edge") {
                Label = "HTTPS"
            };
            VisioGraphEdgeRecord inspect = new("edge", "waf") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "inspect"
            };
            inspect.ShapeData.Add("Policy", "OWASP managed rules");

            VisioGraphEdgeRecord route = new("waf", "portal") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "route"
            };
            VisioGraphEdgeRecord call = new("portal", "api") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "REST"
            };
            call.ShapeData.Add("Protocol", "HTTPS");

            VisioGraphEdgeRecord query = new("api", "sql") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "query"
            };
            query.ShapeData.Add("Protocol", "SQL");

            VisioGraphEdgeRecord publish = new("api", "events") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "publish"
            };
            VisioGraphEdgeRecord trigger = new("events", "worker") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "trigger"
            };
            VisioGraphEdgeRecord export = new("worker", "lake") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "export"
            };
            export.ShapeData.Add("Format", "Parquet");

            VisioGraphEdgeRecord telemetry = new("api", "monitor") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "telemetry"
            };
            VisioGraphEdgeRecord ops = new("worker", "monitor") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "metrics"
            };

            VisioGraphClusterRecord edgeCluster = new("edge-cluster", "Edge Security", new[] { "users", "edge", "waf" });
            edgeCluster.ShapeData.Add("Owner", "Security");

            VisioGraphClusterRecord runtimeCluster = new("runtime-cluster", "Application Runtime", new[] { "portal", "api", "events", "worker" });
            runtimeCluster.ShapeData.Add("Owner", "Digital Platform");

            return VisioDocument.Create(path)
                .GraphDiagram("Application Dependency Graph", graph => graph
                    .Title("Azure Application Dependency Map")
                    .Theme(VisioStyleTheme.Cloud())
                    .Layout(VisioGraphLayout.Layered)
                    .Direction(VisioGraphDirection.LeftToRight)
                    .Legend()
                    .PageSize(OfficeLength.Inches(19.2), OfficeLength.Inches(9.4))
                    .Margins(OfficeLength.Inches(0.8), OfficeLength.Inches(0.85), OfficeLength.Inches(0.8), OfficeLength.Inches(0.75))
                    .NodeSize(OfficeLength.Inches(1.35), OfficeLength.Inches(0.74))
                    .Spacing(OfficeLength.Inches(0.76), OfficeLength.Inches(1.3))
                    .Import(
                        new[] { users, edge, waf, portal, api, events, worker, sql, lake, monitor },
                        new[] { browse, inspect, route, call, query, publish, trigger, export, telemetry, ops },
                        new[] { edgeCluster, runtimeCluster }));
        }

        /// <summary>
        /// Creates a data-driven incident and runbook sequence that demonstrates imported sequence records, activations, fragments, notes, and stencil profiles.
        /// </summary>
        /// <param name="path">Target VSDX file path.</param>
        internal static VisioDocument CreateIncidentRunbookSequence(string path) {
            VisioSequenceParticipantRecord[] participants = {
                new("support", "Support", VisioSequenceParticipantKind.Actor),
                new("monitor", "Monitor", VisioSequenceParticipantKind.Boundary),
                new("api", "Payments API", VisioSequenceParticipantKind.Control),
                new("queue", "Retry Queue", VisioSequenceParticipantKind.Participant),
                new("ledger", "Ledger", VisioSequenceParticipantKind.Database),
                new("runbook", "Runbook", VisioSequenceParticipantKind.Entity)
            };

            VisioSequenceMessageRecord[] messages = {
                new("alert", "monitor", "support", "Alert: timeout spike"),
                new("open-runbook", "support", "runbook", "Open recovery runbook"),
                new("check", "support", "api", "Check health"),
                new("latency", "api", "support", "Gateway latency", VisioSequenceMessageKind.Return),
                new("pause", "support", "queue", "Pause retries", VisioSequenceMessageKind.Async),
                new("verify", "api", "ledger", "Verify settlement"),
                new("consistent", "ledger", "api", "Consistent", VisioSequenceMessageKind.Return),
                new("resume", "queue", "api", "Resume controlled drain", VisioSequenceMessageKind.Async),
                new("record", "support", "support", "Update incident record", selfMessage: true),
                new("close-runbook", "support", "runbook", "Attach evidence", VisioSequenceMessageKind.Async)
            };

            VisioSequenceActivationRecord[] activations = {
                new("support-active", "support", 0, 9),
                new("api-active", "api", 2, 7),
                new("queue-active", "queue", 4, 7),
                new("runbook-active", "runbook", 1, 9)
            };

            VisioSequenceFragmentRecord[] fragments = {
                new("recovery-fragment", "alt recovery", 2, 8, new[] { "support", "api", "queue", "ledger" }),
                new("retry-fragment", "opt controlled retry", 4, 7, new[] { "api", "queue", "ledger" }, "recovery-fragment"),
                new("evidence-fragment", "opt evidence", 8, 9, new[] { "support", "runbook" })
            };

            VisioSequenceFragmentOperandRecord[] operands = {
                new("latency-guard", "recovery-fragment", "[timeout elevated]", 2),
                new("settlement-partition", "recovery-fragment", "[settlement confirmed]", 6, divider: true),
                new("retry-guard", "retry-fragment", "[retry window open]", 4),
                new("evidence-guard", "evidence-fragment", "[runbook required]", 8)
            };

            VisioSequenceNoteRecord[] notes = {
                new("runbook-note", "runbook", "Recovery checklist active", 2, VisioSide.Left),
                new("evidence-note", "support", "Capture timeline and owner", 8, VisioSide.Right)
            };

            return VisioDocument.Create(path)
                .SequenceDiagram("Incident Runbook Sequence", sequence => sequence
                    .Title("Payment Timeout - Incident Runbook Sequence")
                    .Theme(VisioStyleTheme.DarkSafe())
                    .PageSize(OfficeLength.Inches(16), OfficeLength.Inches(7.8))
                    .Margins(OfficeLength.Inches(0.8), OfficeLength.Inches(0.75), OfficeLength.Inches(0.8), OfficeLength.Inches(0.75))
                    .ParticipantSize(OfficeLength.Inches(1.25), OfficeLength.Inches(0.62))
                    .Spacing(OfficeLength.Inches(1.45), OfficeLength.Inches(0.7), OfficeLength.Inches(0.68))
                    .Import(participants, messages, activations, fragments, operands, notes));
        }

        /// <summary>
        /// Creates a data-driven network segmentation diagram that demonstrates imported zones, nodes, links, callouts, Shape Data, and stencil profiles.
        /// </summary>
        /// <param name="path">Target VSDX file path.</param>
        internal static VisioDocument CreateNetworkSegmentationDiagram(string path) {
            VisioNetworkZoneRecord perimeter = new("perimeter", "Perimeter", 0, 0, 3, 2);
            perimeter.ShapeData.Add("Owner", "Network Security");
            perimeter.HyperlinkAddress = "https://example.org/runbooks/perimeter";
            perimeter.HyperlinkDescription = "Perimeter runbook";

            VisioNetworkZoneRecord serverZone = new("server-zone", "Server Zone", 3, 0, 3, 2);
            serverZone.ShapeData.Add("Owner", "Infrastructure");

            VisioNetworkZoneRecord dataZone = new("data-zone", "Data Zone", 6, 0, 2, 2);
            dataZone.ShapeData.Add("Classification", "Restricted");

            VisioNetworkZoneRecord clientZone = new("client-zone", "Client LAN", 0, 3, 4, 2);
            clientZone.ShapeData.Add("VLAN", "20, 30");

            VisioNetworkZoneRecord guestZone = new("guest-zone", "Guest Access", 4, 3, 2, 2);
            guestZone.ShapeData.Add("Policy", "Internet only");

            VisioNetworkZoneRecord opsZone = new("ops-zone", "Operations", 6, 3, 2, 2);
            opsZone.ShapeData.Add("Owner", "SRE");

            VisioNetworkNodeRecord internet = CreateNetworkNode("internet", "Internet", 0, 1, VisioNetworkNodeKind.Internet, "Zone", "External");
            VisioNetworkNodeRecord edge = CreateNetworkNode("edge", "Edge Firewall", 1, 1, VisioNetworkNodeKind.Firewall, "Policy", "Deny inbound by default");
            edge.HyperlinkAddress = "https://example.org/runbooks/firewall";
            edge.HyperlinkDescription = "Firewall policy";
            VisioNetworkNodeRecord core = CreateNetworkNode("core", "Core Switch", 2, 1, VisioNetworkNodeKind.Switch, "Role", "L3 routing");
            VisioNetworkNodeRecord jump = CreateNetworkNode("jump", "Jump Host", 3, 0, VisioNetworkNodeKind.Server, "Access", "Privileged admin");
            VisioNetworkNodeRecord app = CreateNetworkNode("app", "App Server", 4, 1, VisioNetworkNodeKind.Server, "Tier", "Application");
            VisioNetworkNodeRecord db = CreateNetworkNode("db", "Customer DB", 6, 1, VisioNetworkNodeKind.Database, "Classification", "Confidential");
            VisioNetworkNodeRecord backup = CreateNetworkNode("backup", "Backup NAS", 5, 0, VisioNetworkNodeKind.Storage, "Retention", "35 days");
            VisioNetworkNodeRecord access = CreateNetworkNode("access", "Access Switch", 2, 3, VisioNetworkNodeKind.Switch, "Role", "User access");
            VisioNetworkNodeRecord finance = CreateNetworkNode("finance", "Finance PC", 0, 4, VisioNetworkNodeKind.Workstation, "VLAN", "20");
            VisioNetworkNodeRecord support = CreateNetworkNode("support", "Support PC", 3, 4, VisioNetworkNodeKind.Workstation, "VLAN", "30");
            VisioNetworkNodeRecord wifi = CreateNetworkNode("wifi", "Guest Wi-Fi", 4, 3, VisioNetworkNodeKind.Wireless, "VLAN", "90");
            VisioNetworkNodeRecord siem = CreateNetworkNode("siem", "SIEM", 6, 3, VisioNetworkNodeKind.Server, "Signal", "Firewall, switch, server logs");
            VisioNetworkNodeRecord admin = CreateNetworkNode("admin", "Admin Console", 7, 3, VisioNetworkNodeKind.Workstation, "Access", "Privileged");
            VisioNetworkNodeRecord legend = CreateNetworkNode("legend", "solid: allowed\ndashed: admin\nwave: guest", 7, 4, VisioNetworkNodeKind.Note, "Purpose", "Legend");

            VisioNetworkLinkRecord wan = CreateNetworkLink("internet-edge", "internet", "edge", VisioNetworkLinkKind.Ethernet, "WAN", "Policy", "filtered inbound");
            VisioNetworkLinkRecord uplink = CreateNetworkLink("edge-core", "edge", "core", VisioNetworkLinkKind.Trunk, "uplink", "Protocol", "802.1Q");
            VisioNetworkLinkRecord adminPath = CreateNetworkLink("core-jump", "core", "jump", VisioNetworkLinkKind.Management, "admin", "Policy", "MFA required");
            VisioNetworkLinkRecord appPath = CreateNetworkLink("core-app", "core", "app", VisioNetworkLinkKind.Trunk, "server trunk", "Protocol", "10Gb");
            VisioNetworkLinkRecord sqlPath = CreateNetworkLink("app-db", "app", "db", VisioNetworkLinkKind.Ethernet, "SQL", "Port", "1433");
            VisioNetworkLinkRecord backupPath = CreateNetworkLink("app-backup", "app", "backup", VisioNetworkLinkKind.Management, "backup", "Schedule", "nightly");
            VisioNetworkLinkRecord clientTrunk = CreateNetworkLink("core-access", "core", "access", VisioNetworkLinkKind.Trunk, "client trunk", "VLANs", "20, 30, 90");
            VisioNetworkLinkRecord financeAccess = CreateNetworkLink("access-finance", "access", "finance", VisioNetworkLinkKind.Ethernet, string.Empty, "VLAN", "20");
            VisioNetworkLinkRecord supportAccess = CreateNetworkLink("access-support", "access", "support", VisioNetworkLinkKind.Ethernet, string.Empty, "VLAN", "30");
            VisioNetworkLinkRecord guestAccess = CreateNetworkLink("access-wifi", "access", "wifi", VisioNetworkLinkKind.Wireless, "guest", "VLAN", "90");
            VisioNetworkLinkRecord telemetry = CreateNetworkLink("siem-admin", "siem", "admin", VisioNetworkLinkKind.Management, "ops", "Signal", "syslog");

            VisioNetworkCalloutRecord segmentation = new("segmentation-note", "wifi", "VLAN 20/30; guest isolated", VisioSide.Bottom, OfficeLength.Inches(0.45)) {
                Width = OfficeLength.Inches(2.7),
                Height = OfficeLength.Inches(0.72)
            };
            VisioNetworkCalloutRecord database = new("db-note", "db", "Restricted data path", VisioSide.Bottom, OfficeLength.Inches(0.35)) {
                Width = OfficeLength.Inches(2.3),
                Height = OfficeLength.Inches(0.62)
            };

            return VisioDocument.Create(path)
                .NetworkDiagram("Network Segmentation Diagram", network => network
                    .Title("Branch Network - Segmented Access")
                    .Theme(VisioStyleTheme.Enterprise())
                    .PageSize(OfficeLength.Inches(21.0), OfficeLength.Inches(10.8))
                    .Margins(OfficeLength.Inches(0.85), OfficeLength.Inches(0.85))
                    .Spacing(OfficeLength.Inches(1.18), OfficeLength.Inches(0.95))
                    .NodeSize(OfficeLength.Inches(1.35), OfficeLength.Inches(0.78))
                    .Import(
                        new[] { perimeter, serverZone, dataZone, clientZone, guestZone, opsZone },
                        new[] { internet, edge, core, jump, app, db, backup, access, finance, support, wifi, siem, admin, legend },
                        new[] { wan, uplink, adminPath, appPath, sqlPath, backupPath, clientTrunk, financeAccess, supportAccess, guestAccess, telemetry },
                        new[] { segmentation, database }));
        }

        private static VisioNetworkNodeRecord CreateNetworkNode(string id, string text, int column, int row, VisioNetworkNodeKind kind, string dataName, string dataValue) {
            VisioNetworkNodeRecord record = new(id, text, column, row, kind);
            record.ShapeData.Add(dataName, dataValue);
            return record;
        }

        private static VisioNetworkLinkRecord CreateNetworkLink(string id, string fromId, string toId, VisioNetworkLinkKind kind, string label, string dataName, string dataValue) {
            VisioNetworkLinkRecord record = new(id, fromId, toId, kind, label);
            record.ShapeData.Add(dataName, dataValue);
            return record;
        }

        private static VisioGraphNodeRecord CreateNode(string id, string text, VisioStencilCatalog catalog, params string[] queries) {
            VisioGraphNodeRecord record = new(id, text) {
                StencilCatalog = catalog
            };
            foreach (string query in queries) {
                record.StencilQueries.Add(query);
            }

            return record;
        }
    }
}
