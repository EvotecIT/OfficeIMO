---
title: "Generate Visio Diagrams with Builders"
description: "Generate architecture, flowchart, network topology, and sequence diagrams as VSDX files from structured data with OfficeIMO.Visio builders."
meta.seo_title: "Generate Visio diagrams and VSDX files in .NET"
order: 53
packages:
  - OfficeIMO.Visio
search_terms:
  - generate visio diagram
  - flowchart vsdx
  - network diagram
  - architecture diagram
  - sequence diagram
verified: 2026-11-14
---

Diagram builders in `OfficeIMO.Visio.Diagrams` turn application data into laid-out VSDX pages. Each builder is an extension method on `VisioDocument` that adds one page: `ArchitectureDiagram`, `Flowchart`, `NetworkDiagram`, `NetworkTopologyDiagram`, `DependencyDiagram`, `BlockDiagram`, `SwimlaneDiagram`, `OrgChartDiagram`, `SequenceDiagram`, `TimelineDiagram`, and `GraphDiagram`. You give nodes and links by ID; the builder places shapes and routes connectors.

## Generate an architecture diagram

Region, actor, and service positions are grid cells (column, row).

### C#

<figure class="imo-docs-result"><a href="/images/docs/visio-architecture.webp" data-pf-media><img src="/images/docs/visio-architecture.webp" alt="An architecture diagram of an ordering system with sign-in, orders, events and storage inside a virtual network" width="946" height="512" loading="lazy" decoding="async" /></a><figcaption>The builder places the shapes, regions and legend.</figcaption></figure>

<!-- docs-picture: visio-architecture architecture.vsdx -->
```csharp
using OfficeIMO;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

using VisioDocument document = VisioDocument.Create("architecture.vsdx");

document.ArchitectureDiagram("Ordering platform", diagram => diagram
    .Title()
    .Legend()
    .Theme(VisioStyleTheme.Technical())
    .PageSize(OfficeLength.Inches(11), OfficeLength.Inches(6))
    .ComponentSize(OfficeLength.Inches(1.5), OfficeLength.Inches(0.9))
    .Spacing(OfficeLength.Inches(0.9), OfficeLength.Inches(0.7))
    .Region("vnet", "Virtual Network", 1, 0, 3, 2)
    .Actor("users", "Customers", 0, 1)
    .Service("gateway", "Web shop", 1, 1)
    .Service("api", "Orders API", 2, 1)
    .Service("database", "Order store", 3, 1)
    .Security("identity", "Sign-in", 1, 0)
    .Service("events", "Order events", 2, 0)
    .Service("archive", "Archive", 3, 0)
    .DataFlow("users", "gateway", "HTTPS")
    .ControlFlow("gateway", "identity", "check")
    .DataFlow("gateway", "api", "order")
    .DataFlow("api", "database", "SQL")
    .DataFlow("api", "events", "publish")
    .DataFlow("events", "archive", "store"));

document.Save();
```

## Generate a flowchart

### C#

<figure class="imo-docs-result"><a href="/images/docs/visio-flowchart.webp" data-pf-media><img src="/images/docs/visio-flowchart.webp" alt="An approval flowchart with a decision and a loop back to review" width="349" height="800" loading="lazy" decoding="async" /></a><figcaption>Steps are laid out in order and the No branch returns to the review.</figcaption></figure>

<!-- docs-picture: visio-flowchart approval.vsdx -->
```csharp
using OfficeIMO;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

using VisioDocument document = VisioDocument.Create("approval.vsdx");

document.Flowchart("Approval", flow => flow
    .Start("start", "Request received")
    .Step("review", "Review request")
    .Decision("approved", "Approved?")
    .Step("fulfil", "Fulfill request")
    .End("done", "Done")
    .Connect("approved", "review", label: "No"));

document.Pages[0].FitToContent(OfficeLength.Inches(0.7), OfficeLength.Inches(0.55));
document.Save();
```

## Generate a network topology

### C#

<figure class="imo-docs-result"><a href="/images/docs/visio-topology.webp" data-pf-media><img src="/images/docs/visio-topology.webp" alt="A network diagram with an edge subnet and a server zone" width="1269" height="577" loading="lazy" decoding="async" /></a><figcaption>Subnets are drawn around the nodes they contain.</figcaption></figure>

<!-- docs-picture: visio-topology network-topology.vsdx -->
```csharp
using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

using VisioDocument document = VisioDocument.Create("network-topology.vsdx");

document.NetworkTopologyDiagram("Branch topology", topology => topology
    .Title()
    .Theme(VisioStyleTheme.Technical())
    .Root("internet", "Internet", VisioNetworkNodeKind.Internet)
    .Firewall("firewall", "Firewall")
    .Switch("core", "Core Switch")
    .Server("app", "App Server")
    .Database("db", "Database")
    .Workstation("finance", "Finance PC")
    .Zone("edge", "Edge", "internet", "firewall", "core")
    .Zone("servers", "Server Zone", "app", "db")
    .Ethernet("internet", "firewall", "WAN")
    .Trunk("firewall", "core", "uplink")
    .Trunk("core", "app", "10Gb")
    .Ethernet("app", "db")
    .Ethernet("core", "finance"));

document.Save();
```

## Generate a sequence diagram

### C#

```csharp
using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

using VisioDocument document = VisioDocument.Create("sequence.vsdx");

document.SequenceDiagram("Checkout", sequence => sequence
    .Title()
    .Theme(VisioStyleTheme.Fluent())
    .Actor("customer", "Customer")
    .Participant("web", "Web App")
    .Control("api", "Orders API")
    .Database("db", "Orders DB")
    .Call("customer", "web", "Checkout")
    .Call("web", "api", "POST /orders")
    .Async("api", "db", "Persist order")
    .Return("api", "web", "201 Created")
    .SelfMessage("web", "Render receipt"));

document.Save();
```

## Check the generated file

`Validate` checks package and diagram rules that OfficeIMO knows about. It returns an empty list when nothing is wrong.

### C#

```csharp
using OfficeIMO.Visio;

IReadOnlyList<string> issues = VisioValidator.Validate("architecture.vsdx");

foreach (string issue in issues) {
    Console.WriteLine(issue);
}
```

More data-driven examples (identity, inventory, Kubernetes, network segmentation, incident runbooks) are in [Sources/OfficeIMO.Examples/Visio](https://github.com/EvotecIT/OfficeIMO/tree/master/Sources/OfficeIMO.Examples/Visio).
