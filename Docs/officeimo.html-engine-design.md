# Independent HTML engine design

This architecture extends OfficeIMO's HTML engine into a reusable web-document platform. It describes ownership and acceptance contracts; package READMEs and the generated [HTML support matrix](officeimo.html-support-matrix.md) define current supported behavior. Remaining implementation work and its delivery order belong in the [roadmap](Roadmap/html.md).

The implemented document foundation is documented in the [HTML package README](officeimo.html-guide.md#inspect-and-edit-owned-html): owned document/node and contextual-fragment snapshots, explicit edits, public DOM migration, and parser/charset provider contracts. `HtmlConversionDocument` is the entry point and `IHtmlParserProvider` the parser contract, `OfficeIMO.Html.Core` is the dependency-free contract leaf, and `OfficeIMO.Html.AngleSharp` is the current HTML parser provider. The optional runtime adds persistent scripted sessions, bounded resources, fetch and asynchronous XMLHttpRequest, storage, modules, lifecycle events, mutation delivery, locators, DOM actions, waits and independent capture. CSS/layout and the runtime still use replaceable retained providers. Static-renderer qualification retains the established H4/representative corpus. The independently authored H4/advanced-held-out selection now has a checked-in acceptance manifest for screen, print, and screen-to-page output. It requires source-marker preservation and evaluates each selected capability against declared per-case geometry, page, text, pixel, clipping, padding, and alignment criteria on Windows, Linux, and macOS, with [retained visual evidence](../Build/Project/Evidence/2026-09-16/html-h4-visual-acceptance/README.md). Named classifications preserve accepted differences without turning Chromium into a universal oracle. The same workload has enforced cross-platform elapsed, allocation, process-tree memory, output-size, cold-to-warm determinism and cancellation ceilings with [retained calibration evidence](../Build/Project/Evidence/2026-09-15/html-h4-advanced-held-out/README.md). Wider standards coverage, further application qualification and package adoption remain open. Historical platform evidence retains its recorded source boundary; current-source H10 platform acceptance remains separate.

The objective is to parse, inspect, query, edit, style, lay out, render, and convert HTML through OfficeIMO-owned contracts. OfficeIMO converters, HtmlTinkerX, document readers, and preview hosts should consume the same implementation. Runtime dependencies supply difficult algorithms behind explicit provider boundaries. Replacement is an option justified by product needs and qualification evidence, rather than an obligation to reimplement every dependency.

Delivery prioritizes usable components with retained providers. AngleSharp and
AngleSharp.Css supply HTML/DOM and CSS capabilities; AngleSharp.Js supplies script
bindings; Jint supplies JavaScript execution. OfficeIMO owns its public document,
resource, rendering, conversion and host contracts. Reusable provider defects and
extension points belong upstream. Temporary forks carry only necessary, tested
deltas until a qualified upstream release supplies the contract. OfficeIMO
provider adapters own the integration contract and identify the effective provider.

There is no planned AngleSharp parser replacement, general CSS-engine rewrite,
JavaScript interpreter or dependency-free browser milestone. Existing owned syntax
and document models remain useful for source preservation, policy and stable APIs.
Keep HarfBuzz, CodePages and other effective providers when needed. Reconsidering a
provider requires a concrete unmet product need and a separate scope decision;
removing a dependency is not itself a user outcome.


## Product boundaries

There are four separately useful products, with different acceptance criteria:

| Product | User outcome | Completion boundary |
| --- | --- | --- |
| HTML document platform | Parse and edit documents, query content, analyze CSS, normalize HTML, extract structured data, and convert to editable document formats | Published DOM, syntax, query, serialization, semantic and resource contracts work without launching a browser |
| Static web renderer | Render HTML and CSS to continuous previews, paged PDF, SVG and raster output | Declared static-web compatibility profile passes its frozen corpus without Chromium; script-dependent content is identified as unexecuted |
| Web runtime | Load pages, execute scripts, maintain browser state and produce live document revisions without an external browser | Declared language, web API, lifecycle, navigation, storage and isolation profiles pass their independent suites |
| Programmatic automation | Inspect structured page state, find actionable elements, interact, wait, extract, trace and capture through code or optional agent tools | Provider-neutral context, page, locator, observation, action and event contracts pass deterministic workflows on every advertised runtime provider |

A static page can be complex and still require no JavaScript. A simple-looking page can require scripts to create all its content. Classify inputs by required behavior and captured state, not their appearance or URL.

Playwright is an automation layer over Chromium, Firefox and WebKit. Rendering replacement and automation replacement therefore have different owners and tests. A new engine also cannot prove how a website behaves in those other browsers; cross-browser testing remains a valid development dependency when OfficeIMO supplies its own runtime host. See [Playwright browser support](https://playwright.dev/docs/browsers).

No stage promises all websites or an identical Playwright API. The browser stage is part of the long-term design, with its own executable scope rather than an indefinite promise hidden inside HTML-to-PDF. The default managed route owns its document, rendering and web-platform contracts while continuing to use qualified upstream libraries behind provider boundaries. Third-party-free execution is outside the adopted product scope. Browser execution remains an explicit compatibility choice.

## Public adoption boundary

The HTML platform is public and MIT-licensed, with its own document and rendering APIs. `OfficeIMO.Html.Core` owns the dependency-free document contracts; `OfficeIMO.Html` uses the first-party PDF owner for page encoding and image replay. Office document packages consume the same HTML engine. Package descriptions, examples and dependency graphs must make standalone HTML use clear.

External consumers can adopt the platform at the smallest layer that owns their outcome:

| Adoption mode | Consumer outcome | Required package boundary |
| --- | --- | --- |
| Web document | Parse, query, inspect, edit and serialize HTML without graphics, PDF, networking or a browser | `OfficeIMO.Html.Core` with a qualified selected parser provider |
| CSS analysis | Tokenize and inspect stylesheets, match selectors, explain cascade results and report parsed-but-unsupported features | Owned syntax and style contracts; no layout or output encoder required |
| Static rendering | Resolve resources, compute styles, create continuous or paged layout and return a reusable display list | `OfficeIMO.Html` over Core and shared drawing primitives |
| Output encoding | Write PNG and other raster images, SVG, PDF, previews, geometry maps or hit-test data from one render result | A target adapter over the owned display list; target-specific policy stays explicit |
| Semantic conversion | Convert HTML structure into Word, Excel, PowerPoint, Markdown, RTF or another editable model with loss reporting | Thin format adapter over the owned DOM and semantic projection |
| Trusted application runtime | Execute a declared JavaScript and web-API profile, interact with the live document, then capture an owned snapshot or render result | Optional runtime package behind the same document, resource, readiness and capture contracts |
| Provider interoperability | Compare, import or temporarily execute through AngleSharp, a browser or another provider without exposing its objects to normal consumers | Optional adapter selected explicitly and identified in diagnostics |

The product has its own conversion API over effective upstream implementations. Owned types give consumers stable document and output contracts; they do not make OfficeIMO a replacement for AngleSharp. Provide migration instructions for actual OfficeIMO API changes and narrow provider interop only where consumers need it.

Public adoption requires more than publishing assemblies. Each advertised layer needs a focused README, complete API documentation, a compatibility and versioning policy, runnable small examples, packed-package consumers, supported-target checks, trimming/AOT and browser-WASM evidence where claimed, package-size and transitive-dependency evidence, and diagnostics that identify the selected provider. A feature is advertised only at the layer whose qualification gate it passes.

## Existing foundation

The package and implementation inventory is grounded in OfficeIMO source `6f5d0a685710ccb8e742cb27a71e9f75dbbcc9e0`. The [dated reassessment](../Build/Project/Evidence/2026-09-30/html-master-convergence/roadmap-reassessment-20261002.json) records current source, fresh tests/artifacts, provider pins and publication boundaries. HtmlTinkerX remains the external browser owner; no new cross-repository adoption is implied by this inventory.

| Capability | Existing owner and evidence | Design implication |
| --- | --- | --- |
| Shared conversion input | [`HtmlConversionDocument`](../Sources/OfficeIMO.Html/Engine/HtmlConversionDocument.cs) retains source and lazily builds policy, logical, semantic, style and resource projections | Evolve this facade; preserve explicit trust and conversion profiles |
| HTML parser | The internal [`HtmlDocumentEngine`](../Sources/OfficeIMO.Html/Engine/HtmlDocumentEngine.cs) validates parse options and calls the selected provider for owned documents and contextual fragments; [`AngleSharpHtmlParser`](../Sources/OfficeIMO.Html.AngleSharp/AngleSharpHtmlParser.cs) implements the replaceable provider contract, including isolated foreign and ancestor-form context reconstruction | Qualify provider upgrades and upstream fixes against owned document, fragment, recovery and resource-limit fixtures |
| CSS processing | [`HtmlComputedStyleEngine.Rules`](../Sources/OfficeIMO.Html/Styles/HtmlComputedStyleEngine.Rules.cs) combines AngleSharp.Css with raw-rule recovery and protected declaration transformations | Use owned lossless syntax for source preservation; improve retained CSS behavior upstream and keep rendering-specific recovery bounded |
| Layout | [`HtmlRenderLayoutEngine`](../Sources/OfficeIMO.Html/Rendering/HtmlRenderLayoutEngine.cs) already has block, inline, table, flex, grid, positioning, pagination and related implementations | Audit and adapt existing algorithms behind clearer intermediate representations; avoid a second permanent renderer |
| Render result | [`HtmlRenderDocument`](../Sources/OfficeIMO.Html/Rendering/HtmlRenderDocument.cs) carries shared pages, fonts, text and diagnostics | Extend its scene and semantic mapping rather than add a PDF-specific layout model |
| Shared graphics and fonts | [`OfficeIMO.Core`](../Sources/OfficeIMO.Core/OfficeIMO.Core.csproj) contains the `OfficeIMO.Drawing` namespace; [`OfficeManagedTextShapingProvider`](../Sources/OfficeIMO.Core/OfficeManagedTextShapingProvider.cs) explicitly declines some scripts and features | Keep typography and codecs shared across formats; absence of an external package does not imply full shaping coverage |
| Optional shaping | [`OfficeIMO.Drawing.HarfBuzz`](../Sources/OfficeIMO.Drawing.HarfBuzz/OfficeIMO.Drawing.HarfBuzz.csproj) supplies native shaping dependencies | Retain the existing provider contract while expanding managed shaping |
| PDF | `OfficeIMO.Html.Pdf` owns HTML-to-PDF generation, PDF-backed image export and PDF-to-HTML import; `OfficeIMO.Html` does not reference `OfficeIMO.Pdf` | HTML owns layout and output preparation; PDF owns serialization, fonts, tags, security, conformance and page image replay |
| Browser bridge | [`OfficeIMO.Html.Pdf.Browser`](../Sources/OfficeIMO.Html.Pdf.Browser/OfficeIMO.Html.Pdf.Browser.csproj) references HtmlTinkerX | Keep external browser execution in this optional direction; never make Html depend on its browser bridge |
| HtmlTinkerX | Its inspected project already references OfficeIMO.Html and OfficeIMO.Markdown.Html, alongside AngleSharp packages, Jint, Playwright and other tools | Migrate workflows incrementally through the existing consumer relationship; HTML rendering improvements do not remove unrelated HtmlTinkerX dependencies |

Current code is a substantial starting point. This inspection was not a new rendering qualification run. Existing feature names, catalog entries and passing historical tests must be classified as implementation, conformance evidence, or remaining proof gaps before setting a baseline.

## Dependency direction and packages

The target package graph is acyclic:

```mermaid
flowchart BT
    HC[OfficeIMO.Html.Core: owned DOM and syntax contracts]
    OC[OfficeIMO.Core: existing drawing and document primitives]
    H[OfficeIMO.Html: styles, resources, semantics and layout] --> HC
    H --> OC
    A[OfficeIMO.Html.AngleSharp: retained parser provider] --> HC
    H --> A
    H --> PDF[OfficeIMO.Pdf]
    P[OfficeIMO.Html.Pdf: PDF-to-HTML import] --> H
    P --> PDF
    PDF --> OC
    T[HtmlTinkerX: extraction and automation workflows] --> H
    R[Optional web runtime and programmatic automation] --> H
    G[Optional agent, CLI and tool adapters] --> R
    T --> R
    B[OfficeIMO.Html.Pdf.Browser: existing external bridge] --> T
```

The package roles and supported dependency direction are:

| Package | Current role | Target role |
| --- | --- | --- |
| `OfficeIMO.Html.Core` | Publishable MIT contract leaf with no package or project dependencies | Standalone owned DOM, source-preserving syntax, query and provider contracts |
| `OfficeIMO.Html.AngleSharp` | Parser provider over Core | Retained default AngleSharp adapter with qualified package upgrades |
| `OfficeIMO.Html` | Publishable renderer over AngleSharp, AngleSharp.Css, Core and first-party Pdf for PDF-backed page image export | Owned CSS, resources, semantics, layout and display list over Core and shared drawing primitives |
| `OfficeIMO.Html.Pdf` | PDF-to-HTML importer over Html and OfficeIMO.Pdf | Keep reverse projection separate from the canonical HTML output owner |
| `OfficeIMO.Html.Pdf.Browser` | Optional HtmlTinkerX/browser bridge | Explicit external-browser provider outside the default static profile |
| Optional runtime | Trusted scripted sessions and automation through retained providers | Owned session, capture and action contracts over AngleSharp/AngleSharp.Js/Jint providers |
| Optional agent/tool adapters | Not yet a separately productized HTML-runtime surface | Thin model, CLI or MCP adapters over structured observations and actions, with no LLM dependency in the runtime |

`OfficeIMO.Html.Core` is the existing lightweight leaf for owned source buffers, DOM, serialization and provider contracts; HTML/CSS syntax and selector ownership continue to move into it as their implementations mature. It must not depend on graphics, PDF, Office file formats, networking sessions, JavaScript or browser installers. This gives HtmlTinkerX and other parsing or extraction consumers a small dependency graph. Namespaces can distinguish `Dom`, `Css.Syntax` and `Selectors` without creating a package for every folder.

Keep computed styles, semantic projection, resource orchestration and layout in `OfficeIMO.Html` initially. Extract a separate CSS package only if a measured consumer requirement justifies it. Existing graphics primitives remain in `OfficeIMO.Core`; do not create another font or image implementation under Html. Create optional runtime/provider packages only when an executable consumer is ready to use them.

The Html composition layer references the AngleSharp provider for default parsing.
It translates into owned nodes and keeps the native projection available for existing
query/style paths. AngleSharp remains part of the static dependency graph. The
optional runtime has its own source-linked worker graph and must not load fork and
package assemblies into the same application context. Qualify upstream version
updates, remove obsolete fork deltas and validate real packed consumers before
changing that graph. The absence of a browser binary does not mean absence of
third-party libraries.

HtmlTinkerX retains website workflows, extraction recipes, sessions, authentication integration and PowerShell/CLI surfaces. Shared DOM/CSS/rendering algorithms move to OfficeIMO. Inspect each remaining HtmlTinkerX dependency by capability: replacing HTML rendering alone does not replace JavaScript minification, DOM diffing, email inlining or every legacy parser surface.

The existing HtmlTinkerX package is an aggregate with browser dependencies. Merely calling a browserless method does not make its package graph lightweight. A future parsing/extraction package can consume the new leaf while an optional browser package supplies execution; retain the existing aggregate facade during a documented packaging migration. Validate this separately from the OfficeIMO engine graph.

HtmlForgeX remains the typed HTML authoring owner. It can generate fixtures and consume previews; the HTML engine must also handle independently authored pages. Do not optimize the architecture around HTML emitted only by Evotec libraries.

## One document, several representations

```mermaid
flowchart TD
    I[Bytes, text, URI or resource bundle] --> S[Source and resource session]
    S --> D[Owned DOM and CSS syntax]
    D --> Q[Query, edit, inspect and serialize]
    D --> E[Semantic projection]
    E --> N[Word, Excel, PowerPoint, RTF, Markdown and readers]
    D --> C[Computed styles]
    C --> L[Formatting boxes and intrinsic sizing]
    L --> F[Layout fragments: continuous or paged]
    F --> V[Display list plus semantic and source mapping]
    V --> O[PDF, SVG, raster, preview and hit testing]
    R[Optional runtime: DOM mutation and event loop] --> D
    R --> C
```

The DOM, semantic model, formatting boxes, layout fragments and display list serve different purposes. A DOM node can create no box, several boxes, or fragments on several pages. CSS explicitly defines a box tree separate from the element tree; these identities must not be conflated. See [CSS Display](https://www.w3.org/TR/css-display-3/).

Extend the existing logical, semantic and render models where their contracts fit. New formatting and fragment representations address missing responsibilities; they must not become competing versions of the same semantic document.

### Public operation shape

Preserve `HtmlConversionDocument` as the familiar high-level facade while replacing provider-specific inputs and outputs with owned contracts. The following operations describe the proposed API responsibilities, not new method names available today:

| Operation | Required public contract |
| --- | --- |
| Parse/load | Explicit text/bytes/fragment/URI source, encoding/base URI, immutable options, limits and parse report; asynchronous resource I/O stays explicit |
| Query/inspect | Owned node handles, selector context, source/metadata/resource evidence and diagnostics; no layout or network work unless requested |
| Edit | Scoped mutation session, revision and source-preservation rules; commit returns a new conversion snapshot |
| Prepare/render | Explicit media, viewport/page environment, fonts, resources, renderer/provider and loss policy; returns an owned reusable render result |
| Convert/export | Target-specific semantic, visual or hybrid profile; caller-owned stream/path contract and output report |
| Execute/interact | Optional runtime/session selection, isolated execution capabilities, deadlines, readiness condition and capture-state provenance |

Results distinguish native handling, approximation, omission, unsupported behavior, policy blocking and failure. Include selected provider versions, input/environment identity and resource outcomes. Keep capability inspection available before execution, but distinguish static preflight from runtime discovery. A successful parse must not imply that rendering or a chosen target will succeed.

Separate CPU work from asynchronous I/O; expose cooperative cancellation on both. Define reusable-result disposal and thread-safety explicitly. Use interfaces at real substitution boundaries such as parser providers, resource fetchers, text shaping and output sinks; do not make every internal layout node an extensibility point.

### Source and DOM contract

Own node identity, namespaces, attributes, text, comments, doctype, document mode, template contents, fragments and parse diagnostics. A fragment parse accepts an explicit context element. HTML parsing and XML/XHTML parsing are separate modes; do not treat malformed HTML as XML with permissive flags. HTML tokenizer states and tree construction follow the [HTML parsing standard](https://html.spec.whatwg.org/multipage/parsing.html).

Separate structural preservation from conversion policy. Parsing can retain script elements without executing them. Sanitization creates a policy-governed projection; it must not silently erase the source used for inspection. Normalized HTML is a deliberate export, not a trusted substitute for original bytes.

Use stable node IDs within a document revision and explicit source spans. Mark implied nodes and generated content as such. Retain original source optionally for exact unchanged writing and diagnostics; normal DOM serialization need not preserve quote style, whitespace or malformed source byte for byte. Editing invalidates affected source ranges. Define decoded-character and original-byte offsets separately when an encoding transform occurred.

An immutable document snapshot supports concurrent conversions. An editable document/session has one mutation owner, batches changes, increments a revision and invalidates dependent projections. Start with correct full recomputation per revision; add incremental invalidation after measured need. Node handles from another document or obsolete snapshot are rejected or explicitly remapped. Returned output retains the resource/font lifetime it requires and does not reference disposed pooled buffers.

Preserve tree semantics needed for later event dispatch, ranges and shadow trees without claiming those browser APIs already exist. The [DOM Standard](https://dom.spec.whatwg.org/) is the semantic reference. Do not implement the entire browser DOM interface surface just to replace one parser dependency.

### HTML and CSS parsing

The retained HTML provider parses once and translates into owned structures. The current adapter retains its native tree alongside an owned document when owned nodes are requested so selectors and conversion can reuse the parsed representation; conversion-only parsing keeps the owned projection lazy. Measure and reduce that retained dual-graph cost before changing providers. Rendering and conversion must not repeatedly serialize and reparse provider DOMs. Keep any old API clone/export path explicit and outside the new fast path.

The retained parser's selected contract includes malformed tree repair, contextual
fragments, templates, foreign SVG/MathML content, document modes and decoding.
Use standards fixtures and independent trees to identify defects, then fix the
responsible provider or adapter. Bound source, depth, allocation and cancellation;
measure dual-graph retention without building a second parser merely to remove it.

Owned CSS syntax preserves source, trivia, unknown declarations and spans. Keep
syntax acceptance, provider cascade acceptance and actual rendered behavior
separate. AngleSharp.Css remains the effective style provider. OfficeIMO owns its
layout-specific used values and diagnostics; reusable grammar/selector corrections
should improve the provider. Replace recovery transformations only after equivalent
regressions pass through the chosen implementation. A concrete consumer may justify
a small owned grammar capability; it does not authorize wholesale CSS replacement.

### Styles and environment

Represent specified, cascaded, computed and used values separately. Preserve unresolved percentages, `auto`, intrinsic sizes and deferred calculations until their containing context is known. Support explicit user-agent styles, author/user origins, importance, specificity, layers, inheritance, custom properties, pseudo-elements and source order. Cascade precedence comes from [CSS Cascade](https://www.w3.org/TR/css-cascade-5/), with unsupported parts visible in the capability contract.

Use one selector implementation for queries and style matching, with different calling contracts where standards require them. Include document mode, namespace/context, pseudo-state and mutation revision in relevant cache keys. Preserve every declaration required for proper fallback; do not pick a value by source order before knowing whether its grammar is supported.

The render environment explicitly fixes screen/print media, viewport, device scale, page geometry, language, direction, font set and relevant preference/media values. Container queries require style/layout dependency handling and bounded convergence; they cannot be finalized entirely before layout. Freeze animation/time for static output using an explicit policy. Do not invent hover, scroll or animation state to make a page appear complete.

Paged text uses separate root, page and margin computed contexts without synthetic DOM elements. Page matching remains with the paged-rule owner; declaration cascade, CSS-wide values, custom-property registrations and used font metrics remain with their shared owners. The final element-style set supplies the root context and registration budget. Font discovery, PDF preparation and margin painting use the same matched page/margin contexts, so inherited faces and leading are prepared before authoritative layout.

Horizontal top and bottom margin boxes resolve content- or border-box numeric dimensions, min/max constraints, signed or automatic margins, padding and rectangular solid borders through their matched computed context and the shared length, height and border owners. Intrinsic contributions drive automatic widths; constraints recompute the three-box allocation while fixed-width peers retain their constrained widths and the middle outer box stays centred. Numeric border-box widths normalize to content coordinates once before strip allocation; intrinsic width keywords retain content measurements through the shared intrinsic owner. Horizontal margins participate in those outer widths. Intrinsic height keywords use wrapped text or the relaid-out running element at its final assigned width. The shared numeric height owner applies their resolved content measurements and min/max precedence without mutating cached styles. The fixed vertical equation resolves auto height and margins against each page's reserved strip, preserving the body-facing margin when over-constrained. Border/padding frames and inner content frames remain separate for text and running elements; generated empty content still paints its decoration. Generated solid, image and gradient backgrounds share the ordinary computed color, shorthand cascade, secured resource, concrete image geometry, operation budget and background clip owners. Gradient images have no intrinsic ratio during initial sizing. Rectangular tiles resolve before shared repetition and outer clipping; a single round axis can rescale an opposing auto axis using that resolved ratio. Background patterns fragment with their CSS box while replaced content retains its atomic constraints. Slice projection preserves the positioning origin of the unbroken box. Running elements retain source-based intrinsic measurement and relayout. Existing text, native control, replaced-image, table and grid owners supply the contributions. Images and native form controls retain their specialized sizing when CSS selects table display; actual table boxes contribute their complete source-column grid, including through nested flex wrappers. The operation budget and cancellation cover additional measurement, while Core retains generated text admission, hard lines, tab expansion and wrapping.

Physical side and corner boxes use the same generated styles, resources and paint path. A shared variable-axis allocator distributes horizontal widths or side heights, applying maximum and then minimum constraints without moving the middle outer frame off centre. Side text and running content contribute height only after their fixed width resolves. Corners use both fixed-axis equations; each preserves the body-facing margin when over-constrained. Physical containing rectangles supply percentage references, while container and viewport units retain their configured-paper reference. Position defaults and authored vertical alignment apply to both text and running snapshots. All positions preserve artifact semantics, zero-area clips, finite-coordinate admission and typed overflow losses. Body print-fit measurement skips generated margin-artifact subtrees, including nested running snapshots and background images, while retaining ordinary body overflow and physical-page clipping diagnostics.

The [page-margin geometry qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-geometry-20261021.json) separates shared scene/PDF/image agreement from same-font native observations. Three-box allocation under min/max pressure and percentage-padding text placement retain explicit differences from Edge. The [numeric box-sizing qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/page-margin-box-sizing-20261022.json) retains inset floors, intrinsic content widths and shared PDF/image frames, with same-input page-scoped variable differences separated from explicit-value controls.

The [gradient image geometry qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/gradient-image-geometry-20261023.json) records sixteen fixtures, 32 main Edge PDFs with 64 pages, 57 focused .NET 10 checks and 8,034 non-performance HTML tests on each of .NET 8 and .NET 10. Shared PNG/PDF replay and SVG artifact observations remain separate from native appearance. Raster, conic, asset, line-boundary and page-context `rem` differences remain explicit. The source retains its unbroken slice origin where the 2px-border, padding-box control differs from native continuation pixels. The supplemental zero-origin checker remains failed, with zero qualified observations; Edge URL paint after round-to-zero differs from the adopted sizing formula. No universal native pixel, SVG browser raster, accessibility or physical-print agreement follows.

### Rendering intent and output profiles

Rendering intent is a public input, not an output-format side effect. A caller selecting PDF must not silently select print CSS, and a caller selecting PNG must not silently choose a viewport height. Define a render request through independent axes:

1. **Document state** selects original static source, an edited snapshot, an imported captured state or a live-runtime snapshot.
2. **CSS environment** selects media type, viewport, device scale, user preferences, language, direction, time and pseudo-state.
3. **Layout surface** selects a bounded viewport, a continuous canvas or paged sheets.
4. **Pagination policy** selects reflow, fragmentation, fixed-canvas slicing or element-aware placement.
5. **Encoder** selects a retained display list, raster image set, SVG, PDF or another target without changing the prior choices.

Named profiles provide useful defaults while leaving these axes visible. The first qualified set should cover:

The public request exposes independent media, surface, and pagination overrides.
A request that differs from its named profile remains executable when the
combination is coherent, but it reports unqualified coverage and does not inherit
the profile's declared provider evidence. Viewport and continuous surfaces require
no pagination; paged surfaces require fragmented reflow or fixed-canvas slicing.

| Profile | CSS and layout behavior | Typical result | Reference and acceptance evidence |
| --- | --- | --- | --- |
| Screen viewport | `screen` media at an exact viewport, clipped to its bounds | One raster/SVG surface, preview or hit-test map | Browser viewport screenshot plus geometry, text and overflow checks |
| Screen full page | `screen` media at a fixed width and content-driven continuous height | Full-page image, SVG or continuous display list | Browser full-page screenshot plus geometry and resource checks |
| Print paged | `print` media with page size, margins and fragmentation | Searchable multipage PDF, SVG/raster page set or retained page scenes | Browser print-to-PDF, PDF structure/readback and all-page visual checks |
| Screen media paged | `screen` media recomputed in a paged layout environment | PDF or page set that preserves screen styling while allowing page reflow | Browser PDF after explicit screen-media emulation plus pagination checks |
| Screen snapshot paged | One continuous screen layout frozen before fixed-canvas slicing or element-aware placement | PDF or page set matching the screen composition | Full-page browser screenshot, slice manifest and page-boundary checks |
| Continuous vector | Declared media on an unbounded vertical canvas | SVG, drawing scene, geometry map or downstream preview | Continuous browser capture plus vector/text/source-map checks |

These profiles serve different contracts. Print paged may change navigation, hide controls and apply `@page`; screen media paged preserves screen cascade but still reflows content across pages; screen snapshot paged preserves one screen layout and then places or slices it. No API or command should call all three simply “HTML to PDF.”

Multi-surface output is explicit. A raster or SVG request declares separate pages, a stitched canvas, one selected page or a bounded range. Archive-plus-manifest packaging is a separate output operation over that resolved page set, so storage does not alter layout or selection semantics. The report records surface dimensions, order, clipping, scale, background, pagination mode, provider identity and any fallback. Output encoders consume the same qualified display list and cannot rerun layout with private defaults.

Fixed-canvas slicing selects requested page indices before materializing projected
scenes. Projection is cancellable, removes nonintersecting nodes, assigns logical
text and navigation evidence to one retained slice, and is bounded by page, visual,
and surface limits. Stitched results retain a placement record for every source
page or slice. Parsing, resources, layout, projection, and encoding consume one
operation deadline.

### Text, sizing and fragmentation

Keep one shaping contract in the existing shared graphics owner. Layout receives glyph IDs, advances, offsets, clusters, logical-text mapping, fallback fonts and break constraints. Measurement and painting consume the same font data and shaping result. Start with optional HarfBuzz where needed, while improving the managed provider by script and font feature. [HarfBuzz shaping concepts](https://harfbuzz.github.io/shaping-concepts.html) and [cluster mapping](https://harfbuzz.github.io/clusters.html) explain the relevant input/output distinction.

The implemented retained-context subset shapes eligible horizontal RTL Arabic words across inline paint boundaries with one configured provider and exact selected font instance, including collection face and variation coordinates. Eligible neutral RTL slices retain their paragraph-resolved direction too. Measurement, Drawing paint and supported PDF outline output reuse the accepted glyph result. Source partitions preserve complete clusters and additive advances; PDF writes the retained glyphs from the embedded font, with logical ActualText where the glyph order needs it. The [HTML font and shaping guide](../Sources/OfficeIMO.Html.Pdf/PDF.md#fonts-and-text-shaping) owns the conditions, output-route limits and diagnosed managed fallback contract. This uses the existing provider contract without a new public API or default runtime dependency.

Track bidirectional resolution, grapheme boundaries, line-break opportunities, shaping and final line fitting as distinct responsibilities. Re-shape at breaks where required. Include Latin, combining sequences, Arabic/Hebrew, Indic, CJK, vertical text and emoji in qualification; do not equate character count with width. Pin Unicode data and redistributable test fonts. Use [Unicode bidi](https://www.unicode.org/reports/tr9/) and [line breaking](https://www.unicode.org/reports/tr14/) tests for their respective algorithms.

Build formatting contexts around intrinsic minimum/maximum sizing, containing blocks, percentage resolution, margin behavior, anonymous boxes and logical axes. Adapt existing block, inline, table, flex and grid implementations one context at a time. Positioning, floats, replaced elements and stacking must agree on the same geometry. Unsupported combinations deserve interaction fixtures, not an ever larger collection of special cases in adapters.

Pagination is a layout constraint. Each layout operation accepts available inline/block space and a fragmentation context, then returns fragments plus an explicit continuation/break token. Page and column boundaries can change available space and child placement; cropping a tall screenshot cannot implement this. Define repeated headers, rowspans, widows/orphans, unbreakable oversized content, fixed/running elements, footnotes, page counters and named-page geometry. Iterative page-dependent content must converge within a declared limit or produce a diagnostic. See [CSS Fragmentation](https://www.w3.org/TR/css-break-3/).

### Painting and output contracts

Extend the existing render model into an ordered display list with text, paths, images, clipping, transforms, opacity groups, links and semantic/source IDs. Share stacking decisions across output backends. Retain logical reading order independently from paint order. Specify CSS pixels, device pixels and PDF-point conversion at the boundary, including the 96 CSS px to 72 PDF pt relationship at scale 1.

PDF writes searchable text, link geometry, embedded font data and supported structure tags from that scene. SVG and raster backends reuse it; SVG export must define whether text remains text or becomes paths, including portability consequences. Backend-specific unsupported effects produce a loss record or explicit rasterization policy with bounds and resolution. PDF/A, PDF/UA and PDF/X claims still require their own output validation.

Editable formats consume semantics first. A Word paragraph, Excel table or PowerPoint shape needs target-specific structure. Visual and hybrid profiles may use layout geometry, but must report approximated layout, rasterized content and reduced editability. Do not force every target through PDF or claim exact editable reconstruction from a display list.

### Use-case catalog and qualification

The engine supports several product families. Each has its own result, oracle and release gate; success in one family does not imply the others.

| Use case | Primary result | Required engine slice | Qualification basis |
| --- | --- | --- | --- |
| Parse, query and edit | Owned document snapshot, edits and serialized HTML | Source/encoding, HTML parser, DOM, selectors and serializer | Standards fixtures, source/DOM assertions, mutation invariants and round trips |
| Extraction and analysis | Structured values, matched nodes, links, metadata, style evidence and diagnostics | DOM, selectors, optional CSS and resource metadata | Independently authored corpora, deterministic results and bounded traversal |
| CSS tooling | Tokens, syntax tree, selector matches, cascade trace and computed values | CSS syntax, selectors, cascade and environment | Selected CSS suites, explainable winning declarations and lossless unsupported syntax |
| Sanitization and normalization | Policy-governed document plus exact change report | Source DOM, policy and serializer | Adversarial fixtures, explicit trust policy and structural reopen checks |
| Thumbnail and screenshot | Viewport or full-page raster/SVG output | Static resources, styles, layout and painting | Browser capture, geometry/text assertions and declared pixel tolerances |
| Browser-style print | Paged PDF or page images using print CSS | Print profile, fragmentation and output adapter | Browser print-to-PDF, independent PDF readback and all-page comparison |
| Screen-to-PDF | Paged PDF from screen-media reflow or frozen screen composition | Chosen screen-paged profile and PDF adapter | Explicit browser-media reference or screenshot/slice reference, never an implicit print comparison |
| Visual regression | Deterministic scenes, images and difference evidence | Frozen environment, rendering profiles and artifact manifest | Stable fixtures, controlled fonts/resources and explainable geometry/pixel deltas |
| Semantic document conversion | Editable Office, Markdown, RTF or other target with loss report | DOM and semantic projection, optionally layout geometry | Target-native reopen, structural assertions and declared approximation |
| Preview and editor host | Retained scene, hit-test map, source/semantic mapping and incremental revisions | Document/edit contracts, layout and display list | Interaction, lifetime, revision invalidation and accessibility/reading-order checks |
| Local or bundled site rendering | One or more outputs plus resource and navigation report | Resource session, URL policy, selected static/runtime profile | Deterministic bundles, resource limits, base-URI tests and capture provenance |
| Trusted scripted application | Live session, post-interaction snapshot and any qualified output | Optional runtime, selected web APIs, readiness and automation | Language/API suites and representative application workflows |

Email inlining, DOM diffing, JavaScript minification, web crawling policy and product-specific extraction recipes can consume the document platform, but do not automatically become HTML-engine responsibilities. Admit shared behavior only when its contract belongs at this layer and at least one real consumer exercises it.

Preview and automation hit testing can consume the same fragment geometry. Accessibility needs roles, names, language, relationships and reading order; bounding boxes alone do not provide an accessibility tree. Reuse and extend the existing accessibility owner within Html.

## Resource and execution contract

All entry points share one resource session and aggregate job budget. Pure parse/query operations perform no network access. Resource requests carry their kind, initiating node or rule, resolved URL, origin, allowed credentials, content identity and cancellation. Resolve stylesheets, imports, fonts, responsive images and nested SVG resources through that same session.

The request lifecycle is:

1. Snapshot options, source identity, policy, environment and deadlines.
2. Decode and parse under byte, node, depth and work limits.
3. Discover and resolve permitted resource dependencies under aggregate limits.
4. Resolve styles and fonts; compute semantics and/or layout as requested.
5. Validate the requested support/loss policy and construct the output.
6. Publish a completed artifact atomically where the destination supports it, then release job-owned resources.

Network access is explicit. Revalidate redirects and connected endpoints, including private-address policy and DNS changes. Define scheme, credentials, cookie, MIME, decompressed-byte, image-pixel, font and archive limits. A trusted document does not automatically authorize every network or local-file destination. Treat cancellation as cooperative inside the library; hostile hosted workloads also need externally enforced process memory/time limits.

Centralize web URL interpretation and use [WHATWG URL](https://url.spec.whatwg.org/) fixtures before claiming browser equivalence. A .NET URI object alone is not proof of identical web parsing semantics. Resource sessions partition credentialed caches and preserve caller stream ownership. No ambient authenticated browser profile is used implicitly.

Represent a captured page as a versioned resource bundle: root bytes or DOM state, URLs, response metadata, resource hashes, capture environment, fonts and resource failures. Snapshotting `outerHTML` alone misses relevant state such as canvas pixels, runtime form values and shadow content. Declare which state was retained and which was not.

Distinguish two paths: native layout of captured HTML/CSS/assets, and importing externally measured/computed browser state. The second can be useful for migration but does not prove the native CSS/layout engine. Any external-browser fallback is caller-selected and reported with provider identity; it must not silently grant network or execution permissions. HTML inspection cannot reliably detect every possible script dependency.

## Browser runtime evolution

The static engine is inert even when the input contains scripts. An optional OfficeIMO runtime owns the public session, execution, readiness and capture contracts. Its implementation supplies realms, DOM bindings, event dispatch, tasks/microtasks, timers, navigation, fetch, storage, origins and invalidation as each profile is qualified. A session has one authoritative live root document. The retained provider may keep that document in its native representation and produce independent OfficeIMO snapshots at an explicit capture boundary; do not maintain two independently mutable DOMs or expose provider nodes as public session results. Preserve this single authoritative live DOM and the explicit immutable capture boundary.

The scripted-document workflow reaches an explicitly ready document, owned interaction and independent rendered or semantic output. `WebApplicationV1` adds bounded modules, fetch, asynchronous XMLHttpRequest, storage, observers, cross-document navigation, reload, history restoration, forms, lifecycle behavior and layout-aware automation while retaining session resource limits and locator handles. Same-origin frame documents run qualified classic and module scripts in isolated globals with per-realm import/module maps, shared source and resource accounting, same-origin parent/top/frame access and bounded JSON-compatible messaging. Static and dynamic JSON imports are qualified through explicit `type: 'json'` attributes and strict JSON MIME checks; other import-attribute module types remain outside the profile. Cross-origin or opaque sandbox frames and sandbox-blocked scripts remain inert. Frame documents are captured as a separate immutable tree and projected into clipped static screen, print and screen-to-page output. The named profile accepts explicitly trusted content and declares its unsupported credential, isolation, layout and input behavior. Retain effective HTML, CSS and JavaScript providers while advancing static CSS and rendering qualification; parser and interpreter replacement are outside the adopted scope. HtmlTinkerX can reuse the engine later, but its current helper APIs, package graph and workflows do not define the runtime's boundary or acceptance criteria.

A JavaScript interpreter can execute language code but does not supply a web platform. Jint supplies the language engine; qualify the selected version and host integration through the provider boundary. Language testing uses [Test262](https://github.com/tc39/test262); page behavior needs additional DOM and web API tests. Event scheduling follows the [HTML event-loop model](https://html.spec.whatwg.org/multipage/webappapis.html#event-loops).

Admit runtime features through executable profiles:

| Profile | Required behavior and evidence |
| --- | --- |
| Scripted local document | Selected language features, DOM mutation, events, timers, microtasks and deterministic capture; no unrestricted network or CLR exposure |
| `WebApplicationV1` | Modules and chosen fetch/XMLHttpRequest/storage/history/observer APIs, bounded document navigation, origin behavior, forms, lifecycle and layout invalidation; representative framework application fixtures |
| Interactive automation | Selected input dispatch, focus, scrolling, hit testing, locator semantics, actionability, explicit waits and cancellation; representative standalone OfficeIMO workflows pass on each advertised provider |
| Broader browser compatibility | Separately qualified shadow DOM/custom elements, canvas, workers, service workers, media, WebGL and other APIs as product scope expands |

For document replacement and initially blank auxiliary windows, AngleSharp owns
native document/window identity, initial DOM construction, inherited document
metadata, listener removal and sandboxed form policy. OfficeIMO owns initiator
selection, opening quotas, supported targets, navigation restrictions and realm
retirement. Jint supplies the per-job host eligibility hook used to stop queued
work after a realm retires. These responsibilities remain in their existing
owners rather than being copied into a second DOM or script engine.

The optional runtime contract defines separate realm and document lifetimes: auxiliary realms belong to the browsing session and survive root
replacement, while AngleSharp incrementally parses script-created input streams.
OfficeIMO forwards retained opener references to the current root and checks
origin access. Reverse about-child opening now follows the HTML URL and
fallback-base rules, with an observed Chromium difference still to resolve.
Implicit opens from `write()` and `writeln()` use the script entry document through
the native input-stream owner. Same-origin document methods and child-defined
`window` functions are callable across frame realms with primitive and DOM/window
receivers, arguments and results. A focused runtime test covers the
synchronous-call WPT entry-document scenario in this bounded profile; general
cross-realm JavaScript object and property-assignment semantics remain unqualified.
Popup navigation and unfinished lexical forms beyond start tags remain separate
qualification work.

Freeze time and disable unrelated animations in reproducibility tests; separately test real scheduling and animation behavior when those become supported. Define readiness using explicit lifecycle events, application predicates, resource/font completion and layout stability under a deadline. Network-idle alone cannot establish that a page is complete.

The separately advertised untrusted-script profile executes in an isolated worker with OS-enforced bounds. Interpreter constraints supplement process isolation; they are not the isolation boundary. Host objects are explicit capabilities and never expose arbitrary CLR access. Browser origins, cross-origin resource rules, credentials and navigation require dedicated security tests.

The public-page pilot has a separate admission path and provider identity. It may
reuse the owned host/page/action/capture contracts and the application-to-document
workflow, but the host must never call the trusted worker launcher for public
scripts. The isolated controller may reuse that implementation as its child
process after the outer OS boundary is verified and before public bytes are
parsed.
Before admitting a page, the host must verify an isolation mechanism on the
current OS and return evidence containing the mechanism, worker and policy
identities, enforced memory/CPU/process limits, filesystem and network scope,
and termination outcome. An unavailable or failed check rejects the job; there
is no best-effort fallback to `WebApplicationV1`.

`NetworklessRootlessOciV1` is qualified with direct rootless Podman on Linux,
Podman through WSL2 on Windows, and a rootless AppleHV Podman machine on Apple
Silicon macOS. All three paths must satisfy the same engine and container
inspection contract; the host transport does not weaken or reinterpret it.

For the first corpus, the host acquires bounded HTTP(S) input and resources and
passes immutable bytes to a worker with no direct network access. The acquisition
broker owns DNS/IP and redirect checks, response-size and time limits, origin
policy, content hashes and retained-source provenance. The worker can request
only broker-authorized resources; until that request channel is qualified, a
the host answers only bounded, broker-authorized discovery requests. Credentials,
cookies and persistent storage are excluded from the first public profile.
Probe the isolation boundary with denied file reads and writes, denied network
calls, process spawning, memory pressure, CPU loops and cancellation before a
real public URL can enter the corpus. Each output names its exact page, inputs,
unsupported APIs and isolation report. The chosen OS mechanism is replaceable
behind the worker-launch boundary; its presence alone does not imply broad
browser compatibility.

OfficeIMO does not plan to implement JavaScript parsing, evaluation, built-ins or
a JIT. Jint owns those algorithms. OfficeIMO owns admitted web APIs, host resource
policy, session lifetime and conversion of captured state. Language conformance
and provider defects need standalone Jint evidence as well as integrated runtime
proof. Static conversion remains independently releasable.

### Programmatic browser control and agent integration

The browser-control product is an API over the runtime, not an AI agent embedded in the engine. `OfficeIMO.Html.Runtime` already supplies the first provider-neutral foundation: persistent sessions, navigation, evaluation, locators, structured actions and failures, layout-backed actionability, waits and independent captures. Extend those owners instead of creating a separate automation DOM.

The complete public control model has six layers:

| Layer | Contract |
| --- | --- |
| Runtime host | Starts the managed or explicitly selected provider, reports capabilities and versions, enforces process/resource policy and owns shutdown |
| Browser context | Partitions origins, storage, cookies where qualified, permissions, credentials, downloads, resource caches and recording policy |
| Page | Owns one live document, URL/history, viewport, lifecycle, navigation, script evaluation, capture and page-scoped events |
| Locator and action | Re-resolves semantic/CSS/text/role queries against the current revision and performs bounded click, fill, select, focus, keyboard, pointer, scroll, drag and wait operations |
| Observation | Returns a revision-bound, size-limited page state containing URL/title, visible and actionable semantic tree, accessible names/roles, values, selected text, geometry, scroll state, diagnostics and optional screenshot references |
| Trace and result | Records navigation, resources, console/script failures, observations, actions, downloads, captures, timing, policy decisions and final structured output with redaction controls |

Context and page types are future API responsibilities, not names promised by the current package. Keep one-page sessions valid while introducing multiple pages and isolated contexts. Locator queries remain durable descriptions; element references emitted in an observation are bound to its document revision and fail as stale rather than acting on a different element after navigation or mutation.

Programmatic use is the primary contract. A .NET application can navigate, observe, query, interact, extract and capture with typed requests and results without a model. Declarative workflow and replay support build on the same commands and events. CLI, PowerShell, MCP and other hosts serialize those contracts without inventing their own locator, readiness, security or error semantics.

An optional agent adapter adds a replaceable planning loop:

```text
goal + policy
    -> bounded observation
    -> planner proposes one typed action
    -> runtime validates capability, authority and current revision
    -> action executes and emits events
    -> new observation or structured result
```

The planner may be an LLM, rules engine or application callback. It receives only the selected observation and tool schemas; it does not gain direct access to interpreter objects, arbitrary CLR APIs, credentials or unrestricted network functions. The runtime package has no dependency on a model SDK. Optional model adapters map provider responses into the same action union and preserve model, prompt, token, cost and decision provenance where the caller requests it.

The structured tool surface should include navigation, page observation, locator inspection, click/fill/select/check/focus, keyboard/pointer/scroll, explicit waits, script evaluation when policy permits it, extraction, screenshot/render capture, downloads and final-result submission. Every tool declares required capabilities and returns stable status codes. Whole-page observation must support semantic-only, visual-only and combined modes so a caller can trade cost against fidelity without changing action semantics.

The automation contract admits these explicitly selected providers:

1. The OfficeIMO runtime host over qualified AngleSharp/AngleSharp.Js/Jint providers.
2. An explicitly selected external-browser adapter for websites outside the managed compatibility profile.
3. A consumer-supplied provider implementing the published host/page/action contracts.

Provider switching is never silent. Capability inspection occurs before a workflow starts, every observation and trace records the provider, and unsupported behavior returns a typed result. Cross-provider tests exercise equivalent outcomes rather than assuming identical screenshots, timing or hidden browser behavior.

A local programmatic library is the first product boundary. Hosted browser fleets, residential proxies, stealth behavior, CAPTCHA services, account/profile synchronization and recurring task infrastructure are separate deployment products. They can consume the runtime and automation contracts later but do not belong in the HTML/CSS/JavaScript engine or gate a bounded local conversion product.

## Retained-provider adoption strategy

The smallest usable product is a document or conversion workflow, not a replacement
parser. Promote separately: owned parse/query/edit/serialize contracts; static
rendering and output profiles; optional trusted execution and automation. Each
needs real packed consumers, dependency/license inspection, migration guidance and
supported-platform evidence. Existing source builds are not published-package proof.

Publish the selected DOM/selector scope, source preservation, mutation and snapshot
semantics, namespace behavior and retention policy. Browser-only APIs belong to
runtime profiles rather than empty compatibility members in a document API. Keep
provider selection visible in diagnostics; no silent fallback changes resource,
execution or trust policy.

Provider maintenance follows source defect → owner regression → upstream patch →
released package → OfficeIMO integration → packed consumer. A merged contribution
may still be absent from the selected package or expose a different API. If a patch
is declined, retain the smallest justified fork delta with its reason and tests;
that is not a reason to replace a successful provider. Source pins are development
evidence. Worker publication requires either qualified official packages or an
explicit, correctly identified fork-distribution decision.

## Compatibility profiles and specification governance

The engine does not target “twenty years of browsers” as one compatibility mode. Modern HTML parsing rules already define interoperable recovery for much old and malformed markup; remaining historical behavior is admitted by observed content classes and explicit profiles. Do not emulate a browser release, engine brand or collection of undocumented quirks unless a separately funded compatibility provider owns that exact outcome.

Every released profile pins a standards-and-evidence manifest. Living standards and test suites continue to change, so a bare link to their latest page is insufficient for reproducible support claims. The manifest records the specification URL and immutable revision or published snapshot, selected sections/features, upstream test repository commit, included and excluded test paths, OfficeIMO fixture revision, required providers, platforms and output profiles.

Use five compatibility bands:

| Band | Scope | Admission rule |
| --- | --- | --- |
| Standards-required parsing and recovery | Tokenization, tree construction, quirks/document mode, DOM basics, URL and encoding behavior required to interpret ordinary HTML | Required by the selected document profile and gated by pinned conformance fixtures |
| Stable deployed web | Interoperable HTML, CSS, DOM, JavaScript and web APIs needed by representative current documents and applications | Add only with standards references, multi-engine evidence where useful and an adopted consumer workflow |
| Legacy content | Obsolete elements/attributes, presentational hints, common historical encodings, malformed tables and document patterns still found in archived or enterprise content | Preserve or map through the current HTML processing model and a provenance-tracked, legally usable legacy corpus; diagnose unsupported behavior |
| Optional modern capability | Newer, specialized or expensive CSS and web APIs such as advanced containment, web components, canvas, media or workers | Separate opt-in profile until specifications, implementation and workload evidence are stable |
| Proprietary or platform behavior | Vendor-prefixed features, browser extensions, plugins, ActiveX, browser chrome, operating-system integration and undocumented quirks | Explicitly unsupported by the managed profile or supplied by an optional compatibility provider |

The first manifest family separates the following claims; final public identifiers should follow the existing profile naming conventions:

The `v1` suffixes below version observable public behavior after release. They are not corpus generations or preview labels. Qualification corpora use descriptive names such as `baseline-report`, `representative` and `advanced-held-out`; a profile version changes only when its compatibility contract requires it.

| Profile contract | Includes | Does not imply |
| --- | --- | --- |
| Web document v1 | Decoding, HTML parsing/recovery, owned DOM, selected selectors, mutation and serialization | CSS rendering, networking or script execution |
| Static screen v1 | Web document plus declared CSS cascade, screen layout, painting, resources and screen output profiles | Print pagination, live JavaScript or browser automation |
| Paged print v1 | Web document plus print cascade, paged layout, fragmentation and qualified paged outputs | Screen appearance or editable target reconstruction |
| Scripted document v1 | One trusted document, selected JavaScript, DOM bindings, events, tasks and deterministic capture | Navigation, credentials or general web-application compatibility |
| Web application v1 | Selected navigation, URL/origin, modules, fetch, asynchronous XMLHttpRequest, storage, history, forms, observers, lifecycle and layout invalidation | Every browser API, hostile-script safety or cross-browser equivalence |
| Programmatic automation v1 | Versioned observation, locator, action, wait, trace and capture contracts over a declared runtime profile | Autonomous planning or a bundled model provider |

Support is recorded per processing stage. Recognizing or preserving syntax is different from computing it, and computing a value is different from laying it out or making it interactive. Each capability declares the applicable outcomes from this set:

1. Source and decoding: bytes are decoded under a named encoding policy and source evidence is retained.
2. Parse and preserve: syntax is recognized, recovered and serializable without implying behavior.
3. DOM and query: owned nodes, namespaces, mutations and selectors have the declared semantics.
4. Cascade and compute: applicable CSS declarations produce declared computed values.
5. Layout: boxes, intrinsic sizes, lines, fragmentation and geometry follow the selected profile.
6. Paint and output: the display list and each named encoder preserve the declared visual or semantic result.
7. Runtime and interaction: script, events, navigation, APIs and automation produce the declared state transitions.

Evolve the existing `HtmlRenderCapabilityCatalog` into the package-wide executable source of truth instead of creating another registry. A capability record needs a stable ID, owning profile/version, specification references and pinned revisions, applicable processing stages, exact supported subset, support outcome, implementation provider, test-manifest evidence, platform/output scope, limits, fallbacks and diagnostics. Generate the package support matrix, runtime capability inspection and website documentation from that owner.

Do not overload one support label with several meanings. Track coverage (`Qualified`, `Partial`, `Unsupported`, `Unqualified`), handling (`Native`, `Preserved`, `Fallback`, `Ignored`, `Rejected`) and maturity (`Required`, `Optional`, `Experimental`) independently. Provider ownership is another field: provider-backed behavior can be qualified without scheduling its replacement.

The initial standards families are:

| Family | Versioning authority | Qualification source |
| --- | --- | --- |
| HTML parsing and elements | Pinned revision of the [WHATWG HTML Living Standard](https://html.spec.whatwg.org/) | html5lib parser fixtures, selected WPT, owned recovery/streaming/bounds cases and independent DOM comparison |
| DOM and events | Pinned [WHATWG DOM](https://dom.spec.whatwg.org/) revision plus explicitly selected HTML-defined interfaces | Selected WPT, mutation/event ordering fixtures and owned snapshot/edit invariants |
| URL, origin and encoding | Pinned WHATWG [URL](https://url.spec.whatwg.org/) and [Encoding](https://encoding.spec.whatwg.org/) revisions with declared Unicode/IDNA data | Upstream fixture data, redirect/origin/resource-policy cases and byte-level decoding evidence |
| CSS | A chosen [W3C CSS Snapshot](https://www.w3.org/TR/css/all/) as an index, with every implemented module and section pinned separately | Selected WPT/reftests, computed-value assertions, geometry fixtures and output comparisons |
| JavaScript language | One pinned ECMA-262 edition or revision; ECMA-402 is separate | Pinned [Test262](https://github.com/tc39/test262) manifest, resource limits, host-integration cases and explicit exclusions |
| Web APIs | One specification and selected interface/algorithm set per API | Selected WPT plus integrated application, lifecycle, security and cancellation cases |
| Text and fonts | Pinned Unicode algorithms/data and declared OpenType/font behavior | Unicode conformance data, redistributable font corpus, glyph/cluster/geometry checks and cross-platform output |

CSS snapshots organize many independently versioned modules and do not establish browser adoption by themselves. A profile therefore names exact modules and sections rather than claiming “CSS3” or all of a snapshot. JavaScript conformance similarly reports the pinned Test262 totals by required, passed, failed, excluded and untested feature; a passing selected subset is not advertised as the entire language.

Use this oracle order when evidence disagrees:

1. The pinned normative specification and applicable errata.
2. A pinned conformance test whose assumptions match the OfficeIMO profile.
3. A minimized independently authored fixture compared across current browser engines.
4. A documented compatibility decision for deployed content, with its scope and diagnostic.

No single browser screenshot, provider result or passing test suite defines the whole contract. Browser references remain essential evidence for deployed layout and application behavior, while standards determine whether matching one browser would preserve or reproduce a bug.

Legacy qualification starts with common content, not old engine emulation: HTML4 and XHTML-shaped markup delivered as HTML, obsolete presentational elements and attributes, standards/limited-quirks/quirks document modes, common legacy encodings, malformed tables, early CSS box/table patterns and inline event handlers required by selected runtime profiles. Actual XML/XHTML parsing, namespaces, well-formedness and MIME-type behavior require a separate qualified profile. Maintain a separate corpus with provenance, usage rights and expected preservation, semantic, layout and diagnostic outcomes. Frames, plugins, ActiveX, VBScript, browser toolbars, IE document modes and proprietary DOM/CSS behavior remain unsupported until an explicit provider/profile decision admits them.

Standards upgrades are deliberate releases. Refresh upstream revisions in a dedicated change, review changed tests and algorithms, classify new failures, update the capability manifest and preserve the preceding profile for users who require reproducibility. Additive capability may extend a profile version; changed observable behavior or removed fallback requires a new profile or documented breaking release according to the public compatibility policy.

## Incremental delivery and promotion

The complete managed browser is not the unit of delivery. A release unit is one useful vertical capability slice through the owned contracts: for example contextual fragment parsing, a selector family, one CSS module through computed values and layout, a fragmentation rule across every output, a navigation lifecycle, or one automation action. Provider-backed implementation is acceptable at any stage when the provider is isolated, reported and replaceable. This lets OfficeIMO improve current document, rendering and automation workflows without waiting for unrelated runtime features.

Use a promotion ladder for each capability and profile combination:

| State | User availability | Admission rule |
| --- | --- | --- |
| Incubating | Integration builds and internal differential runs | Owned contract and diagnostics exist; behavior may change and is not advertised as supported |
| Experimental opt-in | Explicit preview profile, option or provider selection | Bounded implementation, representative fixtures, known limitations and no effect on stable defaults |
| Qualified opt-in | Released but caller-selected profile or capability | Pinned manifest, declared platforms/outputs, regression and resource gates, package/docs evidence and typed unsupported behavior pass |
| Stable default | Selected by the normal supported profile | Existing stable-profile regressions pass, migration impact is resolved, cross-platform evidence is complete where applicable and the former provider remains explicitly selectable when a compatibility need exists |
| Retired or superseded | Versioned compatibility path where justified | Replacement and migration policy are published; removal follows the normal breaking-release contract |

Promotion changes the catalog record and generated documentation; it does not require redesigning the public document, render, runtime or automation contracts. Never use an environment-dependent silent fallback to make an experimental implementation appear stable. The caller either selects the provider/profile or receives the provider and fallback decision in the result.

Every slice must protect both the established behavior and its new claim. Run the existing stable-profile corpus first, then the slice's normative and regression fixtures, relevant provider-differential checks, supported output/platform checks, resource and cancellation budgets, packed-consumer checks and generated capability-matrix verification. Visual work compares semantic and geometry invariants alongside pixels so harmless raster differences do not block delivery and structural regressions do not hide inside a pixel threshold.

Breaking cleanup remains allowed, but batch it around durable owned contracts and record user action in the upgrade notes under `Build/ApiMap`. Once a named profile is published as stable, ordinary additions must preserve its qualified behavior. Observable standards changes, removed fallbacks and incompatible default changes use a new profile version or a documented breaking release rather than quietly changing an old manifest.

Static engine work develops on the default branch through focused, reviewable changes merged through the normal OfficeIMO path. The earlier engine branch now only holds the parked scripted runtime and its provider forks; it is not kept current and is never merged wholesale. If the retained worker and forks are chosen, their code is ported to a fresh branch from the default branch as its own change; if upstream Jint's browser host is chosen, the runtime is built on the default branch and the parked code is retired. Do not wait for parser or interpreter replacement.

## Provider ownership and maintenance

### Retained-provider decision baseline

The September 2026 provider baseline and the subsequent owned-document budget gate make three separate decisions. They establish the retained-provider direction; newer provider releases must be qualified against the same observable contracts.

| Provider area | Current decision | Evidence and next trigger |
| --- | --- | --- |
| AngleSharp HTML parser and static adapter | Retain as the default parser behind `HtmlDocumentEngine`; do not start an HTML parser rewrite without a measured product or qualification trigger | Weak provider projections reduced directly comparable Windows owned-document retention from 638.9 KiB to 204.3 KiB and conversion native-plus-owned retention from 641.9 KiB to 207.0 KiB. Parse, query, edit, serialization and conversion budgets pass at 10, 100 and 1,000 rows on Windows, Linux and macOS; separate in-flight cancellation workloads cover 10,000, 25,000 and 100,000 rows. Retain these recovery, fragment, encoding, hostile-input and performance gates during upstream upgrades. |
| AngleSharp.Css syntax provider | Retain for selectors, cascade and computed values; use the owned syntax tree for source-preserving syntax consumers and consumer-specific grammar integration | The first owned lane preserves exact source, trivia, unknown rules and declarations, nested component values, source spans and invalid-input recovery. On the 105-rule Windows workload it takes a 5.400 ms median versus 15.070 ms for AngleSharp.Css syntax, while its richer retained graph is 2,241.2 KiB versus 691.0 KiB. Add only demanded property grammar; prefer provider improvements for reusable selector/cascade behavior. |
| Retained AngleSharp DOM runtime fork | Maintain reusable changes in upstream-based forks and consume exact revisions | AngleSharp, AngleSharp.Js and Jint forks own their source, tests and patch notes. Qualify upgrades against standalone and OfficeIMO runtime tests. Prefer upstream fixes and extension points; track remaining divergence and return to official packages when qualified. Static-parser replacement alone does not retire runtime dependencies. |

Package and source evidence accompanies the baseline in `Build/Project/Evidence/2026-09-15/html-provider-decision`. The enforced current budgets and provider delta are in `Build/Project/Evidence/2026-09-15/html-owned-document-budgets`. Dependency updates remain ordinary qualified maintenance. A newer upstream release is a reason to test and update the retained provider, not by itself a reason to replace or freeze it.

### Replaceable provider contracts

Replaceability means that the engine can use another implementation without changing its public document model or rewriting consumers. The algorithm behind that boundary can still be substantial work.

| Dependency | Boundary to establish now | What remains owned by OfficeIMO |
| --- | --- | --- |
| AngleSharp | Parse source/fragment into owned nodes and parse diagnostics | Document identity, mutation, serialization policy, query contract and consumer-facing types |
| CSS parser | The owned lossless syntax boundary is established; add declaration/property grammar and isolate retained selector/cascade implementation details behind owned consumer contracts | Source retention, cascade decisions, computed-value contract and capability reporting |
| HarfBuzz | Existing shared shaping request/result contract | Fonts, glyph/cluster/logical-text mapping, lifetime, fallback policy and layout consumption |
| CodePages | Central encoding resolution/decoding boundary using owned metadata and suitable BCL types | Label policy, BOM/HTML precedence, errors, streaming behavior and limits |
| Script interpreter | Runtime provider bound to owned host/DOM contracts | Web API behavior, origins, scheduling policy, resource access and process isolation |

Do not expose provider nodes, native handles or provider exception types as normal public results. Translate errors and define cancellation, disposal and resource ownership at the boundary. Keep provider setup and configuration in composition/provider code; do not scatter encoding registrations or library-version checks through consumers. Existing .NET/BCL contracts do not need replacement wrappers merely to remove a NuGet dependency.

Use capability-specific contracts rather than mirroring every third-party method. Prove the first real implementation through contract fixtures; later run replacement providers against the same fixtures. A fake second parser does not establish replaceability. For CodePages, test actual legacy byte decoding and unavailable-encoding behavior; for shaping, test real glyph/cluster output and lifetime. Package separation follows real deployment and consumer needs, not one package per interface.

### Maintenance and distribution gates

For each provider, record the selected source/package version, required upstream
patches, license and actual consumer graph. Validate upstream changes in the owner
and in OfficeIMO before removing fork code or changing pins. Never publish fork
assemblies under official upstream identities. Do not substitute a downstream shim
for a missing released owner contract.

Keep these ownership boundaries:

| Provider or component | Durable responsibility | OfficeIMO responsibility |
| --- | --- | --- |
| AngleSharp / AngleSharp.Css / AngleSharp.Js | HTML/DOM algorithms, reusable CSS behavior and script bindings | Stable conversion API, style/layout integration and admitted host policy |
| Jint | JavaScript language execution and engine lifecycle primitives | Realm/session policy, resource access, readiness and capture |
| HarfBuzz / CodePages | Selected shaping and legacy decoding algorithms | Font/encoding selection, logical-text mapping, limits and diagnostics |
| HtmlTinkerX / browser | Browser installation, automation and capture | Explicit conversion route and output requirements |
| Core Drawing / PDF / target formats | Images, typography, scenes, serialization and native format contracts | Thin HTML mapping into the canonical owner |
| CodeGlyphX / ChartForgeX | Optional barcode/QR and chart generation | Consume their results as content; do not import their engines for generic image or drawing work |

Inspect packed transitive graphs, native assets and downloadable resources on
claimed targets. `PrivateAssets` does not remove a runtime dependency. Breaking
OfficeIMO API changes still require working replacements, migrated consumers,
upgrade notes and an appropriate version decision; owned APIs do not require a
provider rewrite. Keep the existing public target set unless a separate decision
changes it.

## Qualification and failure analysis

Expand the existing Html tests, capability gallery, real-world corpus tooling and HTML/PDF artifact gates. Do not build a competing evidence system. Every fixture must identify its input/resource hashes, source/license, environment, engine/provider versions, tested output contract and known exceptions. Pin standards/test-suite revisions for qualification; evaluate upstream changes deliberately.

| Evidence layer | What it proves | Acceptance rule |
| --- | --- | --- |
| HTML parser tests | Token/tree construction, fragments and recovery | All tests in the declared supported subset pass; exclusions are named and counted |
| CSS/DOM tests | Syntax, queries, cascade, computed values and mutation semantics | Expected structures/values match independently defined fixtures |
| Layout fixtures | Box sizes, intrinsic constraints, line breaks, fragmentation and stacking | Geometry and text assertions pass across the selected environment matrix |
| Reference rendering | Supported pages look correct | Per-fixture tolerances plus inspection at normal reading size; no hidden clipping, missing content or accepted reference regression |
| Output round trips | Artifacts contain usable content | Reopen with independent readers; check text, links, resources, tags and target editability as applicable |
| Adversarial tests | Bounds and trust behavior | Budget exhaustion/cancellation is controlled; output is not partially published; no unauthorized access |
| Consumer packages | The contract is usable beyond project references | Real packed consumers restore, build and run on every claimed target; check transitive dependencies |
| Runtime/browser tests | Language and interaction behavior | Explicit language/API subsets and representative workflows pass; unsupported features remain visible |

Use [html5lib parser fixtures](https://github.com/html5lib/html5lib-tests) and selected [Web Platform Tests](https://web-platform-tests.org/writing-tests/) as independent inputs, respecting licenses and harness requirements. Many WPT tests require JavaScript or a browser environment. Adapt static fixtures with preserved provenance where appropriate and label them as adapted; do not report adapted tests as the complete official WPT run. Rendering comparisons can follow [WPT reftest](https://web-platform-tests.org/writing-tests/reftests.html) relationships and declared fuzzy bounds.

Use pinned Chromium references for common deployed behavior and another engine where ambiguity matters. Resolve disagreements through the specification and a minimized case; Chromium output is not the definition of every print feature. Keep browser-rendered references separate from outputs produced by the native engine and from browser-state imports.

Capture real pages with their assets and fonts for deterministic CI. Sample independently authored documentation, articles, shops/catalog pages, email, invoices, tables, dashboards, forms and multilingual documents. Script-heavy samples belong in both an unexecuted-input lane and a captured-state/runtime lane, with different expectations. Track interaction coverage such as nested grid/table pagination; isolated feature counts do not establish combination coverage.

Report passed, failed, excluded and untested separately. Maintain a held-out corpus to detect overfitting. A proposed static-release threshold is 100% of the mandatory regression/conformance subset plus at least 95% of the frozen representative-page corpus accepted against predeclared semantic and visual criteria. This is a planning target, not measured coverage or a claim that 95% of the web works. Name every remaining failed case. Adjust the target only as an explicit scope decision, never by quietly removing inconvenient fixtures.

For visual qualification, fix font bytes, viewport, device scale, media, language, page size, background and capture state. Combine image comparison with geometry and content checks: high image similarity can hide missing text, and harmless antialiasing can lower a pixel score. Inspect every page for small acceptance fixtures and use declared sampling plus automated all-page checks for large documents.

The H4/advanced-held-out acceptance gate applies that model to three distinct intents. `screen-full-page-v1` compares the completed screen surface with Chromium full-page capture. `print-paged-v1` compares OfficeIMO's fragmented print sheets with Chromium print-to-PDF. `screen-snapshot-paged-v1` compares fixed-size pages with the completed OfficeIMO screen display list, because browsers do not expose that product contract directly. That gate requires sequential page numbers, uniform fixed canvas dimensions, the expected page count and exact final-page padding before comparing stitched pixels. The fixed-slicing profile may split elements, clip horizontal overflow to the canvas, and pad the last page. Screen markers require an exact normalized phrase; PDF extraction uses an explicitly reported ordered-token policy so table reading order can interleave cells without accepting words in a different order. The typography fixture also records a bounded managed-layout deviation: a vertical float currently reserves its full float-only formatting context before later block flow instead of wrapping that flow beside the float. Cross-block float wrapping remains open work.

Measure cold/warm time, per-stage elapsed time, allocation, peak/retained memory, output size, cancellation latency and scaling. Include parse-only, query-only, semantics-only, continuous layout and long paged documents. Calibrate hard budgets from the initial baseline on named machines; do not invent a throughput promise before measuring. Cache by document revision, CSS, resource/font identity, environment and provider version, with bounded retention.

Diagnostics should locate the earliest divergent stage: source/token, DOM, winning declaration, computed value, box, line, fragment or paint operation. Extend the existing report with stable node/source identity, requested feature, selected provider, outcome and affected target. No-warning output means only that no known problem was reported; it is not an independent fidelity certificate.

## Current implementation direction

The owned document boundary is the stable consumer surface. Continue widening real document and runtime workflows through it rather than exposing provider nodes or creating product-specific DOMs. Keep HtmlTinkerX and other hosts thin; migrate them only when the owning OfficeIMO component is usable and available through an explicit package or source relationship.

Strengthen style, layout, conversion and runtime components through OfficeIMO-owned contracts while effective upstream providers remain behind them. The lossless CSS syntax tree serves source-preserving consumers alongside retained provider behavior. Prioritize measured conversion gaps, upstream maintenance and releasable owner components. Advance typography in the shared graphics owner with optional shaping providers retained. Treat static rendering, editable reconstruction and selected application profiles as separately qualified outcomes.

The owned render request, six named profiles, explicit page selection and retained
result now form the common static output boundary. Default image and PDF calls
map to print-paged; explicitly continuous image calls map to screen-full-page,
and output adapters cannot privately change CSS media or pagination. Executable
surface views now provide Drawing previews, source-coordinate mapping and bounded
clip-aware hit testing. PNG/SVG page archives package those same resolved surfaces
with deterministic names, hashes, source placements, provider identity and
diagnostics. The manifest separates retained HTML diagnostics from per-page encoder
diagnostics, includes source-to-target provenance, and treats bounded scale, font,
or codec fallback as archive loss. Container adapters such as MHTML attach their
input-boundary diagnostics to the retained result before packaging.

The table formatting context now carries fixed-width visible descendant contributions into auto track sizing while leaving percentage descendants dependent on the resolved cell width. One pre-layout collapsed-border plan supplies winning half-width insets to intrinsic measurement, final cell layout and retained full-width paint. The plan preserves authored declarations for precedence, suppresses grid rules inside spans, and keeps outside perimeter halves separate from the cell grid. Repeated groups reserve those halves; fragment paint recombines their phases with the source body inside the existing stacking boundaries. It classifies header and footer repetition from computed table-group display, proves shared source cuts across ordinary and spanning cells, retains authored cell, row, group and nested keeps, and admits authored row breaks. Closed safe source intervals let the shared fragment planner use blank row tails after content; paragraph constraints are checked at the actual fragment start. Parallel layouts intersect sibling safety before forwarding those intervals. Content-free rows retain discrete boundaries. Table, row, and cell structure keys survive slicing and repetition, so retained scenes and tagged PDF represent one logical structure across page fragments. An oversized atomic or avoided row uses the shared forced-fragment diagnostic rather than stalling pagination. The shared fragment planner also supplies item-local source cursors for qualified parallel flex/grid rows. Their independent fragments occupy common destination page bands; the root paginator and retained scene slicing remain the output owners. Projection checks cumulative operation/page bounds, cancellation, stable geometry and source progress before accepting its paint.

Ordinary constrained block sources use the same fragment planner before ancestors flatten their paint. Nested sources and ordinary siblings establish their physical-page entry independently. When entry deferral or an interior sibling keep moves a child, the planner's accepted cut rebuilds the ordinary source and applies destination spacing before that child lays out its descendants. Transparent `display:contents` wrappers use their retained computed style for keep eligibility without creating a box. Iteration tracks real DOM source entries, including anonymous inline content. Each scheduled gap must be consumed, with cancellation and cumulative operation limits checked throughout; a repeated entry without source progress retains a diagnosed fallback. While the children of a box are laid out, each page is planned as soon as they complete it, and a moved child restarts layout from that child instead of from the start of the box. All remaining gaps are inserted in one pass, and page planning reads only the break records near the page, so the work grows with the length of the document.

Authored `page` boundaries retain logical sibling identity and before/after provenance through source translation and gap insertion. The shared planner consumes each projected boundary once. Coincident before/after declarations advance once; an initial empty run coalesces before first content, while distinct empty siblings after real content retain separate blank pages. When a forced cut crosses a preceding child's visible paint beyond its normal-flow allocation, ordinary child-entry replay rebuilds the following child and rebinds the realized boundary, preserving the preceding paint without slicing its text. A terminal after boundary with no following entry retains the source paint and projects its event once. Root dispatch keeps initial empty child controls on this shared path in Document and Browser modes. Projected after controls from ordinary content or nonempty allocations supply a minimum following-flow advance through constrained ancestors, including zero-height owners; interior before controls retain the independent authored allocation. Leading `left`/`right` controls already applied by the outer paginator preserve its initial-page policy. Internal side or named-page transitions, specialized formatting, forced unsplittable or repeated fragments and changing page geometry retain their existing diagnosed boundaries. Atomic clipped viewports keep their internal source unfragmented. The [forced-break evidence](../Build/Project/Evidence/2026-09-30/html-master-convergence/constrained-forced-break-fragmentation-20261019.json) separates the ordinary page-control contract from retained side-policy behavior. This extends the canonical planner and source projection without another fragmentation owner or runtime dependency.

Work proceeds in this order: provider maintenance and the baseline, independently usable shared owners, the selected static product, unfamiliar pages, editable targets, then the optional runtime. These outcomes have separate acceptance and publication decisions, and there is no parser or interpreter replacement gate. The [HTML roadmap](Roadmap/html.md) lists the open work.

H0-H10 are milestone names used in the design and evidence files. H1 and H2 are the document boundary, H3 and H4 static conversion, H7 and H8 the optional runtime and automation, and H10 unfamiliar pages and editable output. H5, H6 and H9 covered replacing the parser and the script engine and are retired; useful owned code from them stays.

Unfamiliar-page checks (H10) follow these rules:

- Choose pages independently of how the renderer handles them, save them with their resources, and define accepted, failed, excluded and untested before a run.
- A page that guided a fix becomes a regression case and no longer counts as unseen.
- Don't tune pagination to one page, and don't state a success percentage for the whole web.
- Static conversion work contains no script runtime, worker or AI automation, and runtime work stays off its path.

Preserve explicit bounds, provider identity and unsupported results throughout. Compatibility claims attach to a qualified profile and recorded environment. Broad browser compatibility remains a separately scoped, longer-term product concern.
