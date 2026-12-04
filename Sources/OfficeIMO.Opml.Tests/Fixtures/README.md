# OPML fixture provenance

The small OPML documents in `OpmlDocumentTests` are repository-authored XML fixtures derived from the public [OPML 2.0 specification](https://opml.org/spec2.opml). They cover 1.0/1.1 profile selection, 2.0 outlines, RSS subscriptions, links, nesting, qualified extension attributes/elements, comments, malformed requirements, DTD rejection, and resource limits.

[`ArgoticSubscriptions.opml`](ArgoticSubscriptions.opml) was generated on 2026-12-01 with [Argotic.Core 4000.0.6](https://www.nuget.org/packages/Argotic.Core/4000.0.6) on .NET 10 using original synthetic feeds and reserved `example.test` URLs. The data consists of an Engineering folder with a Build Toolkit RSS subscription, plus a Policy Notes Atom subscription at the root. The fixture uses an invariant creation timestamp and Argotic's `OpmlDocument.Save(XmlWriter)` with UTF-8, no BOM and LF line endings. The source library uses the Apache-2.0 license. The input data and this fixture are part of the OfficeIMO test suite.

The fixture file has SHA-256 `e652c3a0be2080ea36bca35275eb29ae6dcbee2f72aa55dd71127ab5ede9d9b5`. It covers byte-exact unchanged saves and a title edit that retains the independently written folder tree and feed addresses.
