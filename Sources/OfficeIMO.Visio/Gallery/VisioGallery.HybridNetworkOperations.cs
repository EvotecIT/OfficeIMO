using OfficeIMO.Visio.Diagrams;
using OfficeIMO.Visio.Stencils;

namespace OfficeIMO.Visio {
    internal static partial class VisioGallerySamples {
        /// <summary>
        /// Creates a data-driven hybrid network operations graph that demonstrates racks, servers, storage, edge routing, and telemetry.
        /// </summary>
        /// <param name="path">Target VSDX file path.</param>
        internal static VisioDocument CreateHybridNetworkOperationsGraph(string path) {
            VisioGraphNodeRecord users = CreateNode("users", "Remote Users", VisioStencils.CollaborationBusiness, "person", "actor");
            users.IsRoot = true;
            users.SetShapeData("Population", "Hybrid workforce");

            VisioGraphNodeRecord internet = CreateNode("internet", "Internet", VisioStencils.Network, "internet", "wan");
            internet.SetShapeData("Zone", "External");

            VisioGraphNodeRecord edgeFirewall = CreateNode("edge-firewall", "Edge Firewall", VisioStencils.Network, "firewall", "security", "edge");
            edgeFirewall.SetShapeData("Policy", "Deny inbound by default");
            edgeFirewall.HyperlinkAddress = "https://example.org/runbooks/edge-firewall";
            edgeFirewall.HyperlinkDescription = "Edge firewall runbook";

            VisioGraphNodeRecord wanRouter = CreateNode("wan-router", "WAN Router", VisioStencils.Network, "router", "gateway");
            wanRouter.SetShapeData("Carrier", "Dual ISP");

            VisioGraphNodeRecord coreSwitch = CreateNode("core-switch", "Core Switch", VisioStencils.Network, "switch", "lan");
            coreSwitch.SetShapeData("Role", "L3 aggregation");

            VisioGraphNodeRecord rackA = CreateNode("rack-a", "Rack A", VisioStencils.Infrastructure, "rack", "cabinet", "datacenter");
            rackA.SetShapeData("Power", "A feed");

            VisioGraphNodeRecord rackB = CreateNode("rack-b", "Rack B", VisioStencils.Infrastructure, "rack", "cabinet", "datacenter");
            rackB.SetShapeData("Power", "B feed");

            VisioGraphNodeRecord hypervisorA = CreateNode("hypervisor-a", "Hypervisor A", VisioStencils.Infrastructure, "server", "host", "compute");
            hypervisorA.SetShapeData("Cluster", "Compute-01");

            VisioGraphNodeRecord hypervisorB = CreateNode("hypervisor-b", "Hypervisor B", VisioStencils.Infrastructure, "server", "host", "compute");
            hypervisorB.SetShapeData("Cluster", "Compute-01");

            VisioGraphNodeRecord storageArray = CreateNode("storage-array", "Storage Array", VisioStencils.Infrastructure, "storage-array", "san", "disk");
            storageArray.SetShapeData("Tier", "Replication target");

            VisioGraphNodeRecord loadBalancer = CreateNode("load-balancer", "Load Balancer", VisioStencils.Cloud, "gateway", "ingress", "load-balancer");
            loadBalancer.SetShapeData("Mode", "Active/active");

            VisioGraphNodeRecord appTier = CreateNode("app-tier", "App Tier", VisioStencils.Infrastructure, "server", "compute", "node");
            appTier.SetShapeData("Service", "Customer portal");

            VisioGraphNodeRecord database = CreateNode("database", "Database", VisioStencils.DataPlatform, "database", "sql");
            database.SetShapeData("Classification", "Confidential");

            VisioGraphNodeRecord backup = CreateNode("backup", "Backup NAS", VisioStencils.Network, "storage", "nas", "backup");
            backup.SetShapeData("Retention", "35 days");

            VisioGraphNodeRecord monitor = CreateNode("monitor", "Operations Monitor", VisioStencils.Cloud, "monitoring", "metrics", "logs");
            monitor.SetShapeData("Signals", "SNMP, syslog, metrics");

            VisioGraphNodeRecord noc = CreateNode("noc", "NOC Review", VisioStencils.CollaborationBusiness, "person", "actor");
            noc.SetShapeData("Cadence", "24x7");

            VisioGraphEdgeRecord remoteAccess = new("users", "internet") {
                Label = "VPN"
            };
            remoteAccess.SetShapeData("Auth", "MFA");

            VisioGraphEdgeRecord ingress = new("internet", "edge-firewall") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "ingress"
            };
            ingress.SetShapeData("Policy", "filtered inbound");

            VisioGraphEdgeRecord route = new("edge-firewall", "wan-router") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "route"
            };
            route.SetShapeData("Inspection", "IPS");

            VisioGraphEdgeRecord uplink = new("wan-router", "core-switch") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "10Gb uplink"
            };
            uplink.SetShapeData("Protocol", "802.1Q");

            VisioGraphEdgeRecord rackAFeed = new("core-switch", "rack-a") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "rack A"
            };

            VisioGraphEdgeRecord rackBFeed = new("core-switch", "rack-b") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "rack B"
            };

            VisioGraphEdgeRecord hostA = new("rack-a", "hypervisor-a") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "hosts"
            };
            hostA.SetShapeData("Role", "compute");

            VisioGraphEdgeRecord hostB = new("rack-b", "hypervisor-b") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "hosts"
            };
            hostB.SetShapeData("Role", "compute");

            VisioGraphEdgeRecord balance = new("load-balancer", "app-tier") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "HTTPS"
            };
            balance.SetShapeData("Port", "443");

            VisioGraphEdgeRecord appToDb = new("app-tier", "database") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "SQL"
            };
            appToDb.SetShapeData("Port", "1433");

            VisioGraphEdgeRecord appToStorage = new("app-tier", "storage-array") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "block IO"
            };
            appToStorage.SetShapeData("Protocol", "iSCSI");

            VisioGraphEdgeRecord backupFlow = new("database", "backup") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "backup"
            };
            backupFlow.SetShapeData("Schedule", "nightly");

            VisioGraphEdgeRecord telemetryCore = new("core-switch", "monitor") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "telemetry"
            };
            telemetryCore.SetShapeData("Protocol", "SNMP");

            VisioGraphEdgeRecord telemetryHosts = new("hypervisor-a", "monitor") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "metrics"
            };

            VisioGraphEdgeRecord review = new("noc", "monitor") {
                Label = "review",
                Directed = false
            };

            VisioGraphClusterRecord edgeCluster = new("edge-cluster", "Edge and WAN", new[] { "users", "internet", "edge-firewall", "wan-router" });
            edgeCluster.SetShapeData("Owner", "Network Security");

            VisioGraphClusterRecord datacenterCluster = new("datacenter-cluster", "Datacenter Racks and Services", new[] { "core-switch", "rack-a", "rack-b", "hypervisor-a", "hypervisor-b", "storage-array", "load-balancer", "app-tier", "database", "backup" });
            datacenterCluster.SetShapeData("Owner", "Infrastructure");
            datacenterCluster.HyperlinkAddress = "https://example.org/runbooks/datacenter";
            datacenterCluster.HyperlinkDescription = "Datacenter operations runbook";

            VisioGraphClusterRecord operationsCluster = new("operations-cluster", "Operations Review", new[] { "monitor", "noc" });
            operationsCluster.SetShapeData("Owner", "SRE");

            return VisioDocument.Create(path)
                .GraphDiagram("Hybrid Network Operations Graph", graph => graph
                    .Title("Hybrid Network Operations Map")
                    .Theme(VisioStyleTheme.Technical())
                    .Layout(VisioGraphLayout.Layered)
                    .Direction(VisioGraphDirection.LeftToRight)
                    .Legend()
                    .PageSize(OfficeLength.Inches(24.0), OfficeLength.Inches(10.8))
                    .Margins(OfficeLength.Inches(0.85), OfficeLength.Inches(0.9), OfficeLength.Inches(0.85), OfficeLength.Inches(0.85))
                    .NodeSize(OfficeLength.Inches(1.34), OfficeLength.Inches(0.75))
                    .Spacing(OfficeLength.Inches(0.92), OfficeLength.Inches(0.92))
                    .Import(
                        new[] { users, internet, edgeFirewall, wanRouter, coreSwitch, rackA, rackB, hypervisorA, hypervisorB, storageArray, loadBalancer, appTier, database, backup, monitor, noc },
                        new[] { remoteAccess, ingress, route, uplink, rackAFeed, rackBFeed, hostA, hostB, balance, appToDb, appToStorage, backupFlow, telemetryCore, telemetryHosts, review },
                        new[] { edgeCluster, datacenterCluster, operationsCluster }));
        }
    }
}
