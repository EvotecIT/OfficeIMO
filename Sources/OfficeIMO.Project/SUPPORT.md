# Project format and operation support

This matrix describes the `OfficeIMO.Project` file API. Microsoft Project 2024 build **16.0.20326.20144**, running with `pl-PL` locale, produced the paired synthetic MPP/XML fixtures in `Sources/OfficeIMO.Project.Tests/Fixtures/Project2024`. Their manifest records provenance, redistribution basis, hashes, and format family.

## XML operations

| Operation | Contract | Independent evidence and boundary |
| --- | --- | --- |
| Read | Bounded XML parsing into typed objects; absent scalar values remain absent | Project 2024 empty, delivery, calendars, actuals, relationships, resources, and custom-field exports |
| Create | New XML using the application namespace and SaveVersion 14 | Authored hierarchy, durations, dependency, work assignment, cost, baseline, notes, and resource types reopened in Project 2024 |
| Field edit | Update modeled values in source XML | Name/Unicode notes, work/cost values, calendar references, and calendar exception dates; original unmodeled XML retained |
| Structural edit | Add/remove/reparent typed objects with stable UID references | Contract tests cover hierarchy and relationship integrity; opaque-reference risk blocks export unless loss permission is explicit |
| Unchanged save | Exact input bytes when loaded from bytes/stream/path and no edits were made | Every committed producer XML fixture |
| Edited save | Preserve unknown elements/attributes and update changed modeled fields | Producer fixture tests, extension-node tests, Microsoft Project semantic readback |
| Schema validation | New authored subset checked against the Project 2013 client schema | The SDK schema declares `/project/2007`; the verifier explicitly aliases it to the application's `/project` namespace without changing element rules |
| Calculation | Explicit date/float calculation and revision-bound application | See the scheduling profile below; ordinary load/save never recalculates |
| Format conversion | MPP/MPT 8, 9, 12, 14 and MPX 4 through the typed model with pre-write loss assessment | Extensions and values outside the target writer profile require explicit loss permission; portable report output is a separate projection |

The reader accepts `http://schemas.microsoft.com/project` and `http://schemas.microsoft.com/project/2007`. It retains the source namespace. Acceptance of a namespace does not qualify every producer or schema version. Project 2024 exports include extensions and ordering differences outside the older SDK schema; retained source XML is not automatically rewritten into that older profile.

Imported XML duration and work values retain their exact `TimeSpan` ticks through unchanged and edited saves, including seconds and durations displayed in working days. Native conversion checks the exact quantity against the target format's precision. MPX custom durations retain their time value and display format when reopened. Authored values that require fractional ticks still fail XML precision assessment.

## Typed fields and semantic boundaries

| Area | Typed contract | Preserved or unqualified behavior |
| --- | --- | --- |
| Identity and hierarchy | Task/resource/calendar/assignment UIDs and GUIDs; display IDs; task parent/children; WBS and outline fields | External identities require a caller-controlled resolver; no implicit external file access |
| Multiple critical paths | XML and MPP14 expose `Settings.MultipleCriticalPaths`. The [branching schedules](../OfficeIMO.Project.Tests/Fixtures/Project2024Interactions/README.md#multiple-critical-paths) cover forward and finish-based schedules, parallel and joined paths and terminal deadlines. | The forward pass in a finish-based plan honors explicitly early tasks. Project retained the multiple-path flag, the critical terminal task and the parallel predecessor’s 480 minutes of slack after strict MPP14 creation. |
| Critical slack | MSPDI `CriticalSlackLimit` and MPP14 thresholds of zero, one or two days are exposed as `Settings.CriticalSlackLimitDays` and honored in explicit calculation | The imported threshold uses the project's working day length. An explicit `CriticalSlackMinutes` overrides it, including zero. Project 2024 retained critical flags at 480 and 960 minutes after strict MPP14 creation and editing. Larger thresholds are outside the native calculation profile. Earlier native generations and rewritten MPX output use the equivalent default for zero and report omission of a nonzero threshold. |
| Tasks | Stored dates, early/late dates, float, duration/work/cost, progress/actual/remaining values, constraints, deadlines, notes, manual flag, and dependency links | Explicit calculation and application; leveling is a separate operation |
| Dependencies | FS, SS, FF, SF; positive/negative working or elapsed lag; working/elapsed percentage lag with estimated markers | XML and MPP/MPT 8, 9, 12, 14 retain percentage time basis and estimation flags. MPX output reports loss for these flags. Integer MSPDI lag precision; fractional values require explicit rounding permission. External links are retained without local binding |
| Calendars | Base references, weekday intervals, dated work weeks, date exceptions, legacy exception periods, working-time arithmetic | MSPDI and MPP14 support bounded weekly, monthly and yearly exceptions as described below. Unrecognized recurrence rules block calculation |
| Resources | Work, material, and cost resource types; rates, units, calendar references, and stored values | Type values differ between COM and XML; the codec handles that mapping. Cost-resource amount fidelity on Project import is not qualified |
| Assignments | Task/resource identities, units, stored dates/work/cost/actual/remaining values, custom fields, baselines, timephased intervals | Microsoft Project may recalculate incomplete stored-value combinations on import; OfficeIMO does not infer scheduling inputs |
| Baselines | Slots 0–10; work/cost/BCWS/BCWP; task/assignment dates; task duration/fixed cost; task/assignment intervals | Resource baselines reject dates/intervals; assignment/resource baselines reject task-only fields. Unmodeled source fields remain preserved |
| Custom fields | Local definitions/scalars, bounded formulas, legacy and shared lookup tables, hierarchical outline values/masks, and explicit indicator rules | Native formula/lookup records, enterprise semantics, and native indicator presentation remain opaque |
| Timephased data | Compact stored intervals plus bounded assignment work/actual/overtime/cost and baseline interpretation | Unknown types remain stored. Native input includes single-span MPP14 assignment baseline pairs and remaining-work intervals for the [MPP14 milestone update profile](#mpp14-milestone-lag-updates) |
| Presentation and extensions | Safe source nodes and attributes retained with location-aware diagnostics | Retention is not semantic support or a native presentation conversion guarantee |

### Cost-resource import limitation

The tested Project build exports a cost-resource assignment of 300 to XML with a stored cost of 300, then reopens its own untouched XML with a cost of zero. The paired native MPP retains 300. OfficeIMO preserves the XML amount and emits `PROJECT_COST_RESOURCE_IMPORT`; it does not claim application amount fidelity or substitute guessed scheduling/timephased records. Work-resource costs in the delivery and actuals fixtures have separate successful readback evidence.

## Scheduling and assignment analysis

[Summary slack and deadline fixtures](../OfficeIMO.Project.Tests/Fixtures/Project2024Interactions/README.md) compare XML and MPP14 calculations with Project 2024. The summary uses the smaller working-time difference between its early and late starts or finishes. Summary free slack cannot fall below zero. A deadline limits the free slack of its task even when the project finishes later.

XML and native task duration, actual duration, and remaining duration share one unit, elapsed flag, and estimated flag. Save assessment rejects conflicting formats. XML derives the format from the available progress durations when total duration is absent. Applying assignment calculations expresses all three durations in the calculated task format.

Assignment analysis reports total, actual, and remaining resource-cost caches independently of assignment aggregates. A known mismatch produces a diagnostic without changing either observation. Earned-value analysis accepts entered actual costs at or after the project status date when recorded actual dates do not extend beyond the requested boundary; earlier historical queries still require dated cost evidence.

MPX sources with unmodeled fields or records require a fully typed model before scheduling. Opaque assignment delays, predecessor syntax, and other omitted source semantics are not silently ignored by calculation.

In mixed schedules an unstarted, flat material assignment without stored work,
timephased values, delay or progress follows the calculated labor duration.
Fixed quantities stay constant. Variable consumption uses the selected time
unit. The material calendar must cover the calculated duration. Manual and
fixed-duration tasks keep their declared spans. Resizing stored consumption
requires an explicit edit. Calculation rejects an incompatible stored curve
before application.

The model expresses variable material units per selected scale. Project XML
stores them per hour, so three pieces per eight-hour day serialize as 0.375
with rate scale 3. The [Project 2024 material fixtures](../OfficeIMO.Project.Tests/Fixtures/Project2024Materials/README.md)
cover one- and three-day schedules, half-complete consumption, a calendar
closure and backward scheduling. When only labor changes, an unstarted flat
material assignment with its own complete dated curve retains that span and
quantity. A later material finish can extend the task finish while labor
duration stays unchanged.

Use `ProjectScheduleOptions.TaskDurationOverrides` with `CalculateAssignments`
to propose working durations by local task UID. The proposal keeps dated
actuals and replaces the remaining flat distribution. The task must be an
unfinished automatic fixed-units leaf with labor and without effort-driven
redistribution. Delays, overtime, interrupted or uneven curves, cost resources
and durations at or below recorded progress are outside this profile.
`ApplySchedule` commits the revision-bound result. The Started and Resized
desktop exports cover four hours already worked, unchanged actual quantities
and one- and three-day target durations.

Material actual and remaining consumption must agree with the quantity declared by assignment units and rate scale. Cost-resource calculations reconcile entered total, actual, and remaining amounts, including actual-cost curves; contradictory amounts and work quantities on cost resources block calculation. A finish-only completed milestone stays at its actual finish. A nonzero task actual duration requires an actual start or dated actual work. Duration components and assignment actual dates must agree with their work intervals. Fixed-duration calculation derives missing actual duration from the union of work-assignment actual intervals before planning the remainder.

Actual-work and overtime curves must reconcile with their stored totals. Every nonzero actual-overtime interval requires actual-work coverage, including across calendar breaks. A stopped work or material assignment requires explicit nonzero actual work before calculation; zero or absent actual work cannot establish its completed interval. Recorded task actual duration beyond the duration represented by assignment actuals anchors remaining work after that progress boundary. Concurrent and discontinuous assignment intervals retain their timing through calculation, application, and XML round trips. An earlier resume date cannot shorten the completed period of an unassigned task.

Working and elapsed percentage lags use their own time basis, independent of the predecessor's duration format. Estimated percentage markers remain preserved in XML and native files, but calculation requires explicit normalization to an unestimated percentage or a duration. The tested Microsoft Project build applies different arithmetic to estimated percentage formats; preserving those formats does not qualify their calculation.

Eight synthetic schedules cover delivery dependencies, task/resource calendar interactions, all link kinds, positive/negative/elapsed/percentage lag, all eight constraint types, deadlines, backward scheduling, fixed-work/fixed-units/fixed-duration tasks, baseline-rich input, and dated work weeks. Native and XML inputs are compared with Project 2024's exported start/finish, early/late dates, total/free float, and critical flags. This corpus qualifies those combinations, not arbitrary Microsoft Project schedules.

Calendar arithmetic uses local wall time, inherited exceptions, dated week overrides, split/overnight shifts, bounded searches, and cancellation. Work-week overrides require both date bounds for calculation and native output; XML preserves omitted bounds with a validation warning. Derived calendars require an existing parent. `CalculateAssignments` enables independent task/resource-calendar intersections, resource availability periods, and assignment intervals. The date-only profile still requires compatible effective calendars.

[Calendar exceptions](../OfficeIMO.Project.Tests/Fixtures/Project2024Rotation/README.md) support closures and working hours in MPP14 and MSPDI. Use a finite recurrence starting at local midnight. Weekly rules repeat every 1–52 weeks starting on any selected weekday. Project counts weeks from Sunday, including a partial first week. For an interval longer than one week, a rule combining Sunday with other days needs `FirstDayOfWeek = DayOfWeek.Sunday`. Monthly rules repeat every 1–52 months. Yearly rules use a selected month every year. Both accept day numbers or the first, second, third, fourth or last occurrence of a weekday. For day 29–31 of a monthly rule or 29 February of a yearly rule, set `UseLastDayOfShortMonths` to true. A missing date uses the last day of the month. Set hours before applying a rule. The last occurrence sets the inclusive end at 23:59.

Imported counts must agree with the date bounds. Replacing a recognized XML rule removes plain legacy date rows. Project regenerates them on export. A series with annotated legacy rows can be shortened at a row boundary if every annotation retains its original dates and hours. Partial mirror sets and extensions on the rule itself block replacement. MPX and earlier native generations reject these recurrence patterns. Changing schedule inputs on a loaded MPP may require accepting retained producer totals.

Timephased XML records require a UID. Optional source fields remain optional when saving XML, but scheduling requires an explicit record type. Earned-value analysis reports unknown totals when an untyped record could affect its inputs. Work and cost calculations validate the dates and lexical values of the curve types they consume.

Automatic tasks support fixed-work, fixed-units, and fixed-duration equations through the declared assignment profile. Manual tasks retain explicit dates and diagnose conflicting dependencies/constraints. Cost-resource assignments use the final calculated task dates. Summary dates and totals roll up children; independent assignment calculation rejects direct summary-task assignments instead of omitting their costs or work. Summaries with dependencies, inactive/placeholder dependency endpoints, and unsupported final bounds are rejected. Retained XML flags for unsupported inputs block calculation. Native results carry `PROJECT_NATIVE_SCHEDULE_PROJECTION` by default.

The backward profile accepts the undated As Late As Possible preference that Project 2024 stores on summary tasks in its XML and MPP exports. Dated summary constraints and deadlines still block calculation.

Set `RequireQualifiedNativeInput` to restrict date-only calculation to the inspected MPP14 project profile. The check rejects critical slack thresholds outside zero through two days and unrecognized multiple-path flags, subproject records, assignment delays, unsupported task delays and recurrence, tasks that ignore resource calendars, and work records outside the observed flat layout. Its findings identify the affected task, assignment, or project setting when available. This profile covers date calculation. Native assignment work, progress, and cost recalculation still require typed inputs. Reopen an MPP after a rewritten save to inspect the new bytes.

MPP14 task leveling delays use elapsed minutes, hours, days or weeks. Forward scheduling starts the delay at the first eligible working time, after dependencies and constraints. The stored early start precedes the delay and the early finish includes it. The [Project 2024 interaction fixtures](../OfficeIMO.Project.Tests/Fixtures/Project2024Interactions/README.md) cover Friday finishes, four link types with lag, and start constraints. Editing a loaded schedule can require accepting retained totals. A zero delay and an absent delay have the same scheduling effect.

Assigned resources require an explicit type before scheduling. Resource rates and per-use charges must be nonnegative. Work-week overrides and qualified date-range exceptions at the same calendar precedence cannot overlap inclusive dates; a child calendar can override its parent. Retained recurrence envelopes remain distinct from calculated occurrence dates. Manual assignment calculations start from the stored task start and must fit inside the stored task span.

Applying a date-only result initializes missing assignment start/finish values and updates remaining duration for unstarted automatic tasks. Conflicting imported assignment dates/curves produce `PROJECT_ASSIGNMENT_DATE_RECALCULATION_REQUIRED` and block date-only application. A result calculated with `CalculateAssignments` also applies its assignment dates, units, work/cost totals, and supported curves. Application is explicit, requires the originating document and unchanged local/external revisions, and validates the complete update before mutation. Loading and saving never trigger these calculations.

Assignment-enabled application refreshes resource cost, actual cost, and remaining cost together, including zero totals after the final assignment is removed. Retained actual-cost curves must fit the assignment span and recorded actual dates; explicit actual-cost recalculation can replace outdated curves. Resource remaining cost is mapped in XML, MPP8/9/12/14, and MPX4. Explicitly clearing an unresolved project, task, resource, or base-calendar reference advances the document revision and removes that retained reference on save.

`AnalyzeAssignments` keeps assignment sums separate from resource caches. The producer corpus contains native resource cost caches that differ from both assignment sums and the producer's XML totals; the comparison report retains both observations and verifies the assignment sum before classifying a cache difference. Uniform estimates require explicit inputs. Dated/non-default rate tables and native rate profiles produce diagnostics instead of a rate estimate. Cost resources use entered amounts; material estimates assume fixed consumption units. No estimates are applied to the model. Applying task dates leaves potentially stale work/cost totals flagged.

### Comparing and merging revisions

`Compare` compares the typed model in ordinal path order within one project lineage.
Entities use UIDs, baseline slots use numbers, local fields use IDs and links use
their endpoints and external reference. Ordered intervals and exceptions use
position. Opaque storage and presentation streams are outside this comparison.
A missing UID match is an addition or deletion, even when names agree.

`local.Merge(ancestor, incoming)` starts with a detached copy of local and combines
independent scalar changes. Supported incoming edits include names, project
metadata and dates, task duration, constraints, deadlines, priority, fixed cost,
resource rates, assignment units and work, dependency lag and type, baseline
dates, work and cost, field aliases and plain custom values. It validates the
result without recalculation. Inspect `ProjectMergeConflictException.Conflicts`
for both edits and their common ancestor. Conflicting identities, external
predecessors, incoming structural changes and unsupported fields require manual
reconciliation. Inputs must share a UID space. Preserve opaque content separately
when it differs between copies.

### Schedule health and variance

Pass a current assignment schedule to `AnalyzeSchedule` to report critical tasks,
missed deadlines, resource overloads and the selected baseline slot (0–10).
The report uses the supplied dates, criticality threshold and assignment intervals
without recalculation. A later model edit invalidates the input schedule. Already
returned reports retain their original results. Only tasks with a baseline in
that slot have variance rows. Date differences include nonworking time, work
uses minutes and missing amounts remain unknown. Summary rows include children.

### Advanced calculation profile

Set `ProjectScheduleOptions.ExplainDates` to capture the selected pass in
`ProjectTaskSchedule.Decisions`. A forward task reports predecessor bounds.
Backward and as-late-as-possible tasks report successor bounds. Decisions show
intermediate restrictions in order, including ones tightened by later rules.
A leveling delay ending at shift close and the calendar move to the next
working start are separate decisions. Assignment UIDs identify the resource
and working intervals in the schedule. Summary decisions identify the children
that supply each boundary. The containing result carries the calculation revision.
This trace covers date selection, excluding separate float and cost calculations.

`PreviewScenario` calculates both passes on one temporary clone. Duration overrides affect only the second pass. Other calculation options apply to both.
Its `Edits` list uses the same typed field paths as `Compare`. A rename can appear
there without changing any dates or costs in `Changes`. The impact comparison
matches tasks by UID, rejects UID reuse, and reports changes to dates, duration,
summary status, float, criticality, work and cost. Additions and deletions have one
missing side. Summary costs already include children. The source must support
strict cloning except for the reversible XML remaining-duration default for new
tasks. Unresolved local references and calculation errors stop the comparison.
The caller owns any external resolver and must supply consistent data in both passes.
Native projections have the same limits as `CalculateSchedule`.

Microsoft Project build **16.0.20326.20132** produced the synthetic XML fixtures in `Project2024Advanced`. They cover differing calendars, effort-driven changes, progress, rates/material usage, contours, splits, leveling, custom fields, outline codes, recurrence, and linked projects. The fixture manifest identifies the producer and each file. Application reopens additionally exercise authored/edited assignment schedules, lookup/outline values, and applied interruptions. These observations qualify the named combinations; native record decoding remains subject to the separate native matrix.

| Area | Supported calculation | Boundary |
| --- | --- | --- |
| Assignment equations | Fixed units/work/duration, independent effective calendars, dated availability, and explicit effort redistribution | `RedistributeEffortDrivenWork` is opt-in; incomplete or inconsistent inputs produce diagnostics |
| Progress | Actual/remaining work and duration, work completion, duration completion, physical completion, overtime, stop/resume, and optional status-date rescheduling | Recorded actuals stay anchored. Positive completion percentages require actual work or duration inputs. Timephased actual overtime requires explicit actual-work intervals. Conflicting work components and unsupported or overlapping curves block calculation rather than being discarded |
| Work curves | Flat, front/back loaded, double/early/late peak, bell, and explicit custom intervals; zero-work gaps preserve splits | Turtle requires explicit producer intervals to retain its rounding. Native curves have a separate [MPP14 remaining-work profile](#mpp14-milestone-lag-updates) |
| Cost | Work/material/cost resources, fixed and variable material use, dated rate-table selection, overtime rates, per-use costs, and start/end/prorated accrual | Recalculated actual costs are opt-in, including summary totals. An unknown calculated amount cannot replace an entered assignment, task, summary, or resource amount; incomplete coverage blocks application. Started cost assignments require actual amounts, actual-cost curves, or total and remaining amounts. Cost-resource application-import limitation still applies |
| Baselines and earned value | Capture slots 0–10, baseline work/cost curves, status-clipped PV/EV/AC, variance, CPI/SPI, and CPI-based forecast | Capture rejects totals that its prepared curves cannot represent, including independent task actual-cost adjustments, before replacing any baseline. Elapsed curves use wall-clock time; working curves use their effective calendar. Missing actual costs, inconsistent totals, and partial summary curves with mixed time bases produce diagnostics and nullable results |
| Capacity and leveling | Interval-based overload analysis; lower-priority tasks move first, with descending UID breaking ties; bounded delay, optional slack bounds and remaining-work splits | Priority 1000 prevents movement. Actual work is not moved. Unresolvable constraints and exhausted limits return errors; ordinary scheduling never levels |
| External schedules | Explicit resolver, project/task identity mapping, bounded recursive resolution, dependency dates, source revision checks | No automatic file access or source mutation; unsupported external combinations are diagnosed |
| Resource pools | Explicit local-to-pool resource bindings across current calculated documents; shared dated-capacity analysis | No implicit native pool-link resolution, cross-project leveling, or synchronization of calendars/rates |

### Local custom fields and recurrence

The bounded formula evaluator supports local field references, arithmetic/comparison/logical operations, text concatenation, explicit culture, and supported summary rollups. Functions are `IIf`, `Abs`, `Round`, `Int`, `Fix`, `CStr`, `CBool`, `UCase`, `LCase`, `Trim`, `Len`, `Left`, `Right`, `Mid`, `Year`, `Month`, `Day`, `Hour`, `Minute`, `Second`, and `DateAdd`. Unsupported functions, cycles, ambiguous identities, and exhausted expression budgets produce diagnostics. Evaluation never executes arbitrary code. This is not an implementation of every Microsoft Project/VBA expression.

`SetCustomFieldValue` uses the task or resource field definition and its lexical value. Assigning a scalar clears the previous lookup identity. Restricted fields require `SetCustomFieldLookupValue`. Formula-owned fields reject either assignment. Replacing an existing plain MPP14 task text value alone does not require accepting stale totals. In the Project 2024 custom-fields fixture, Project 16.0.20625.20206 reopened the change from UX to Engineering on task 2 with matching dates, costs, work, calendars and assignment observations.

Lookup APIs support legacy inline value lists and modern shared flat scalar tables. Outline codes support the ten local task/resource slots, hierarchical text values, separators, numeric/upper/lower/any-character masks, and leaf/complete-path restrictions. Setters and save validation check table/value GUIDs, IDs, ownership, membership, masks, and cycles. Enterprise fields and native lookup/formula persistence remain outside the profile. Graphical indicators are explicit typed rules and portable results; native indicator tables are not reconstructed.

Recurrence expands finite daily, weekly, monthly, and yearly Gregorian patterns or explicit occurrence starts into summary/child tasks. Expansion preserves local wall time, skips nonexistent month days by default, and respects occurrence/search limits. Working calendars are applied during subsequent scheduling. Producer XML retains expanded occurrences and recurring markers but does not contain an editable native recurrence rule. Authored XML imports as ordinary tasks; native recurrence-rule editing is unqualified.

## Portable reports and mapped data exchange

`CreateStoredView()` captures task dates, work and costs without invoking the scheduler.
Undated tasks retain their labels without a bar. Usage views and resource filters
require a calculated schedule. Workflows, CLI, MCP and the Windows and Linux
Studio conversion workbench export MPP, MPT and MPX to PDF, HTML, DOCX and
PPTX Gantt reports. These routes select stored dates and issue
`PROJECT_STORED_REPORT` for the omitted schedule data. Strict loss policy
rejects this projection. The desktop workbench uses the default MPP14 generation
for Project XML input.

| Operation | Contract | Evidence and boundary |
| --- | --- | --- |
| View creation | Immutable Gantt, task/resource usage, resource histogram, network, timeline, and table snapshots from a current calculation | Task/resource selection, name/critical filters, summary inclusion, parent grouping, columns, baseline dates, day/week/month buckets, and bounded page dimensions. Critical-only summary work, cost, and usage exclude noncritical descendants; hidden critical children still contribute |
| Diagrams | Core drawing pages with critical/summary/baseline styling, legends, and pagination | Gantt draws dependencies whose endpoints are visible on the same page. Network labels retain relationship type/lag and cross-page references. Native Project view/style tables are not interpreted |
| PDF/SVG/PNG/HTML | Thin `ProjectReportWorkflow` adapters over Core/Pdf/Html | Small and 75-task outputs inspected for pages, Unicode, clipping, links, and empty states. HTML contains accessible tables and horizontally scrollable diagram pages; print CSS uses configured page dimensions |
| Editable reports | Native Word/PowerPoint tables and Excel worksheets, including usage, status/groups, baseline dates, and dependencies | Reopened and exported by Microsoft Office 16.0. Large cases retain final rows through Word and PowerPoint pagination. These are editable report data, not native Project layouts |
| Table projection | Explicit mapped task/resource/assignment/calendar tables with stable identities and invariant units | Default export rejects omitted semantics; explicit lossy projection returns diagnostics. Import preserves nameless entities and validates mappings, references, duplicates, units, and limits |
| CSV/Excel transport | Canonical CSV/Excel owners preserve quoted/Unicode/literal text; Excel values remain typed | Numeric import rejects precision loss, date kinds are explicit, and formulas are not evaluated as imported project data. No complete native-project reconstruction claim |

Report dates are local wall time. Explicit `Finish` is exclusive; inferred ranges include terminal milestones. Visible usage buckets are clipped to the selected dates, while row work totals describe the whole selected task/resource. Resource-filtered task totals include selected assignments and exclude task fixed costs; task dates and progress remain task-wide. Resource histograms display work hours, not percentage utilization. Long native PowerPoint rows are measured and paginated; an unfit row fails with a diagnostic exception rather than silently dropping text. Output page/row/cell/interval limits and cancellation bound report work.

`OfficeIMO.Project` owns the semantic views. Its native MPP reader uses `OfficeIMO.Rtf` for the task-note payload embedded in Project files. Optional PDF/HTML/CSV/Excel/Word/PowerPoint composition belongs to `OfficeIMO.Workflows`. Reports and data tables are projections, not reversible project formats. Font coverage and native Office pagination depend on the chosen fonts and application; supplied rendering profiles provide explicit font input.

## Native format feasibility

The public codecs load and write separate generation profiles. Twelve paired producer files in `Project2024`, `Project2024Semantics`, and `Project2024WorkWeeks` exercise modern native and XML observations; `Project2024Protection` adds independently protected inputs. Seven paired `Project2024Mpp12` files exercise Project 2024's Project 2007 export. Opt-in historical-fixture checks and independent readback cover the older profiles without adding a runtime dependency.

| Generation | Read and unchanged save | New files, edits, templates, and conversion | Application boundary |
| --- | --- | --- | --- |
| MPP14 / MPT14 | Project 2024 fixtures and exact original bytes | Field/structural edit, authoring, template, and conversion output reopened by Project 2024 | Other producer builds and application-wide templates remain unqualified |
| MPP12 / MPT12 | Project 2024 exports and a historical Project 2007 relationship fixture | Independent reader accepts authored and converted files; Project 2024 opens, saves, and reopens authoring, edits, and upgrade/downgrade output | Qualification applies to the tested records and producers |
| MPP9 / MPT9 | Historical Project 2000/2003 fixtures, including calendars, assignments, links, and redundant trailing metadata | Eight authored and eight producer-based lifecycle cases reopened by Project 2024; independent field comparisons cover the historical fixtures | The modern application can recalculate stored totals and remap assignment UIDs on import |
| MPP8 / MPT8 | Eight historical Project 98/2003 fixtures, including dates, durations, assignments, links, and priority | Twenty-four authoring/edit/template cases accepted by the independent reader; upgrade output opened by Project 2024 | No Project 98 application readback. The installed modern application cannot directly open MPP8 |

| Public native operation | Contract | Boundary |
| --- | --- | --- |
| Read | Bounded Core compound reader, generation-specific field maps and record storage, hierarchy, resources, assignments, links, calendars, metadata | Generation qualification is listed above. Project 98 uses bounded deferred block chains; unsupported external variable-storage layouts are rejected |
| Baselines and local custom scalars | Mapped task/resource/assignment baselines and local text, number, flag, cost, date, duration, start, and finish fields | Available slots differ by generation. Modern profiles cover baseline slots 0–10, task/resource text 1–30, number/flag 1–20, cost/date/duration 1–10, and task start/finish 1–5. MPP14 also maps [task baseline fixed costs](../OfficeIMO.Project.Tests/Fixtures/Project2024BaselineCost/README.md) separately from total and current cost in all eleven slots. Project 2024 saved and reopened both a strict new calculated schedule and an imported edit with the stored-totals warning accepted. Numbered MPP14 task slots distinguish an explicit zero fixed cost from absence. Slot zero stores a zero default even without a baseline, so strict saving rejects a default baseline containing only that zero. Empty baseline records have no native representation. MPP14 reads single-span task, work resource and assignment baseline work and cost pairs with a saved slot, matching boundaries and consistent totals. A [summary with an unassigned first task](../OfficeIMO.Project.Tests/Fixtures/Project2024BaselineSummary/README.md) can contain the work span and an initial zero-cost interval. Other multi-segment baseline curves, enterprise values and unsupported formula and lookup layouts remain opaque |
| [Project 2024 resaves](../OfficeIMO.Project.Tests/Fixtures/Project2024Resave/README.md) | Read and resize padded and packed aliases. MPP14 assignment metadata can include trailing rows when both offsets repeat live data. | Alias edits retain the warning about opaque formula and lookup references. The reader does not infer extra assignments from trailing rows. |
| Unchanged save and clone | Exact whole-file bytes | No native stream rewrite occurs |
| Field edits | Source-preserving mapped scalar updates, including variable-length Unicode names and metadata | Unsupported native mutations remain errors. Native formula and rate edits retain stored totals. Arbitrary curves and lookup definitions remain unqualified |
| [Inserted schedules](../OfficeIMO.Project.Tests/Fixtures/Project2024Insertions/README.md) | XML and bounded MPP14 catalogs expose the stored reference name and read-only flag on the parent task. Project 2024 retained both insertions after a local task rename. A separate single external predecessor in MPP14 maps to the XML dependency with the remote display ID. Its native placeholder stays reserved and hidden from local tasks. | No linked files are opened. The native reader checks the complete directory and file moniker text before exposing any entries. Unknown layouts and mismatches between task flags and the catalog stay opaque and block calculation. Schedule calculation rejects unresolved insertions. An external predecessor requires a caller-supplied resolver. Structural edits with a reserved placeholder are blocked. Converting the parent to a different format reports omitted links. |
| [Task, resource and assignment notes](../OfficeIMO.Project.Tests/Fixtures/DesktopTaskNotes/README.md) | ReadRichNotes returns an independent RTF document. SetRichNotes copies visible text runs, including formatting-only changes across runs. Keep ownership of the supplied document. MPP12 and MPP14 support explicit replacement of the entire note and retain source RTF when converting between these generations. MSPDI and MPX carry plain text. | Both native profiles support adding up to 4,096 nonempty paragraphs separated by LF, replacing uniform paragraphs or text within one run of a mixed paragraph, inserting or removing a contiguous group of whole paragraphs with unchanged neighbors, and clearing a readable note with null. Other control characters, empty strings, ambiguous boundaries, tables and linked text are outside the replacement profile. Rich features are reported when the destination only stores text. |
| Structural edits | Add/delete/reparent tasks; add/delete resources, assignments, calendars, and links; update mapped UID/GUID references and ordering | Outside the qualified append and reconstruction profiles, opaque presentation and auxiliary references are retained without remapping. Strict loss policy blocks those changes until the caller explicitly accepts that risk. |
| MPP14 resource append | In Project 2024 files from builds 16.0.20326.20144 and 16.0.20625.20206, append one unassigned work resource with a new calendar derived from the project calendar. Set its name, maximum units and hourly standard rate. Native resource additions generate the display ID and non-null row state. | Strict save checks that only the new resource and calendar were added, previous rows and offsets are intact, and only table counts and sizes change in the project properties. A missing or nonempty native field directory, linked schedules, embedded content, macro streams, signatures, deleted slots and other edits exclude this profile. Project retained the original dates, costs and work on all eight assignments of Staggered and all three assignment records of Delivery. |
| New native files | MPP8/9/12/14 records and containers created without a seed file or Microsoft Project | Requires a start date and named base project calendar. Resource calendars must be individually owned derived calendars. Unsupported model fields require explicit omission permission |
| Document templates | Read/write MPT8/9/12/14; `CreateFromTemplate` retains model, generation, and source content without associating the template as the destination | No identity or schedule reset; `Global.mpt` is rejected by path, `FileStream.Name` and supplied `ProjectLoadOptions.SourceName`. For anonymous streams the caller must identify the original source. Application-wide template semantics are unqualified |
| Conversion | All 100 pairs among XML, MPX, and the eight native project/template formats exercise assessment, save, and reopen | Ninety native/MPX target files also have independent reader comparisons. Representative routes into MPP12/14 pass application save/reopen. This does not establish presentation fidelity |
| Protected files | Read-password and write-reservation inputs rejected | No password/decryption API or claim about other protection variants |
| Inert inventory | ProjectNativeInfo.Read inspects a bounded MPP/MPT stream without decoding schedules. Includes generation, producer, template status, stream paths and sizes, presentation storage family and per-stream Content flags for conventional VBA, signature and embedded-content names, including inherited storage names. StorageClassIds lists declared CLSIDs by nested storage path without resolving or activating classes | Seekable sources validate allocation chains and read the generation header, project properties, clipboard identifier, bounded MPP14 presentation indexes and rows, and bounded VBA directory streams. PresentationRecords lists family-local identifiers and stored labels (including menu accelerator markers) for views, tables, filters and groups with contiguous fixed records, up to 4,096 per family. Unsupported or inconsistent families remain visible in Streams. Global application definitions are outside this inventory. MacroProjects reports declared project names, code pages and module names from the first eight VBA/dir streams (512 KiB each encoded and expanded). Each opaque or excess directory carries a limitation. The inspector skips module bodies. Synthetic containers cover invalid module bodies, malformed and oversized directories and nested class identities. Forward-only input is buffered within the byte limit. No schedule validation, macro execution, signature verification, embedded-content activation or semantic presentation decoding |
| Local custom metadata | [MPP14 local formulas and flat text lookup](../OfficeIMO.Project.Tests/Fixtures/Project2024Formulas). Reads formula text, the shared table, descriptions, IDs and GUIDs. Edits existing local formula text and switches an existing selection. | One flat text table with a single mask. Changing a formula definition requires loss opt-in and retains its previous result until Project recalculates. After renaming a task or changing its lookup selection with stored formula results, call `project.ApplyCustomFields(project.CalculateCustomFields())` after the final edit. Strict MPP14 saves support existing task and resource text results and existing flat task text selections. Project 16.0.20625.20206 retained `INSTALL:26` after renaming Design to Install and retained Waiting after a separate selection change. Enterprise metadata and indicator editing remain outside this profile. |
| MPP14 formula creation | New local Text, Number and Flag formulas with summary calculation 2 require applied results on every ordinary owner, including inactive tasks. Direct formulas evaluate inactive rows. Summary rollups still exclude inactive descendants. Project 16.0.20625.20206 retained four task fields and three resource fields with all aliases, recalculating the labels to INSTALL, install:13 and OPERATOR after renames. | Evidence covers Text, Number and Flag on both tasks and resources, using arithmetic, comparisons, case conversion, concatenation and a reference to another calculated field. Project can normalize field names to numeric MSPJ references. Use the supported expression subset. Other formula result types and independent cache edits remain outside this profile. |
| Resource rates | MPP14 work rate tables A–E, assignment selection, hourly standard and overtime rates and per-use charges. [Project fixtures](../OfficeIMO.Project.Tests/Fixtures/Project2024Rates) cover two changes during a five-day assignment | 2–100 contiguous rows per table, with midnight changes from the initial 1984 date to the final Project sentinel. Existing tables keep their row count. The scalar native rate can differ from the current rate in XML. Changes retain stored totals and require separate calculation. |
| Timephased data | Typed flat actual and remaining work for qualified MPP14 work assignments and split intervals for the [MPP14 milestone update profile](#mpp14-milestone-lag-updates). MPP14 creation stores uniform positive baseline work and nonnegative cost pairs from CaptureBaseline at half or full capacity over up to 366 calendar days on the project calendar. Project 2024 exported all 66 intervals across slots 0–10 for a two-day half-time task, its resource and its assignment after native creation. At a zero rate the native save retained all 33 zero-cost intervals alongside work, while Project omitted those zero costs from XML | Multi-segment baseline records and nonuniform actual work curves remain opaque |

| Experiment | Result | Qualification |
| --- | --- | --- |
| MPP14 detection and bounded compound inspection | Successful on the Project 2024 corpus | Container family markers, class identity, stream inventory, and bounded Core reader |
| Representative record extraction | Qualified by the bounded public read profile above | Opaque records remain outside the typed contract |
| Unchanged native bytes | Retained exactly | Byte copy only |
| Compound rewrite with unchanged streams | Reopened in Project 2024; stream bytes retained | Core directory/stream retention proof, not arbitrary native edit support |
| Native field and structural edits | Project opens, saves again, and reopens the output with expected observed semantics | Name growth, task add/delete/reparent, resource/assignment changes, dependency links, calendar exceptions and bindings, identity changes, local custom scalars, and all eleven baseline slots |
| New MPP14 and MPT14 creation | Independently opened and saved again by Project 2024 | New hierarchy, resource assignment, dependency, dated calendar overrides, custom alias/value, and baseline; no source document payload is embedded in the writer |
| Historical native field comparison | Fourteen historical MPP8/9/12 fixtures have no unexplained mapped-field differences | Reports retain source defaults, derived critical flags, empty summary flags, and a synthesized orphan assignment separately |

Native scalar authoring includes mapped task dates/duration/work/cost/progress, resource types/rates/units, assignment identities/dates/work/cost/units, link kinds and lag, and calendar weekday intervals, date exceptions, and dated work weeks. MPP14 creation derives zero total slack from matching early, late and scheduled dates on critical tasks with zero free slack. For a noncritical automatic leaf task without a deadline on a regular project week, positive total slack is derived only when both early-to-late working spans match the stored free slack within 31 calendar days. Other total slack values follow the unsupported-field loss policy. Baseline writing covers work/cost in slots 0–10, task/assignment start and finish, and task duration. MPP14 also writes task baseline fixed costs and the uniform captured work and cost pairs described above. BCWS/BCWP remain outside the writer profile. Local custom writing covers the task/resource text, number, flag, cost, date, and duration families listed above, plus aliases of at most 51 UTF-16 code units. Native date precision is six seconds; integer or floating-point precision changes are rejected.

Mapped edits retain unmodeled source stream content. Assignment actual start/finish and percent-work-complete caches follow the unsupported-field policy except for the qualified flat assignment profiles below. Structural edits warn about unknown references; schedule edits warn about retained curves and totals; edits to signed content report signature invalidation. New documents cannot carry native opaque content from an XML source. Assessments use the current model at each save, including values omitted by a prior allow-loss save. Save/clone does not turn those omissions into a lossless operation.

Dependency edits update existing records by their endpoint identities. Removed slots are reused, and complete deleted records at the physical stream end can be reclaimed without moving live records or discarding opaque tails. Repeated lag edits and remove/add cycles have file-size and relationship regression coverage for the supported native generations.

MPP8 supports work resources, up to three working intervals per day, and its native priority bands. Priority quantization and omitted aliases are reported. MPP9 supports work/material resources; cost resources require MPP12 or later. Legacy calendar work weeks are flattened into bounded date exceptions, and multi-day exceptions split into daily records, with explicit structure/label loss. Full-day intervals use equal start/end clocks and retain 24 hours through every codec. Project 98's qualified finish profile requires stored finish and early finish to agree. Missing built-in Standard-calendar data uses the declared historical Monday–Friday default; an unknown global calendar is rejected. Native output reports when an absent calendar-kind flag is inferred from its base reference.

The native field comparison distinguishes stored values from values an independent reader or Microsoft Project derives. For example, zero or absent slack can yield a critical flag even when the stored flag is false, and omitted progress fields can export as zero. Application import can also recalculate an incomplete progress/work/cost combination. Raw-field round trips and application-calculated values are separate observations.

Project application automation disables macros and records semantic readback and re-export hashes. `-NativeRoundTrip` compares the observed model before and after an additional application save. Representative authoring and edit cases also run with `-ApplicationAlerts` enabled. The oracle checks selected semantic fields; it does not establish visual fidelity of views, printing, or every unmodeled record.

### MPP14 flat remaining work

Assignment calculation on a new plan fills absent task flags, display IDs, resource null flags and zero lags. Source documents retain absent values. The native writer can represent an unstarted work assignment at up to 100% allocation with a single flat record when each interval exactly matches the effective calendar and allocation. It checks every break and rejects nonuniform work under the strict policy. This creation profile covers spans below 366 days. Reading returns one compact interval, preserving working time and total work rather than the number of shift boundaries. Overtime is outside this profile.

MPP9 can expose flat 100% work on an assigned task with matching dates and no delay. For partial progress the actual, remaining, stop and resume records must agree with the working calendar and task progress. The [historical Project 2000 assignment fixture](../../Build/Project/historical-fixtures.json) has five independently checked intervals across three assignments. The source retains opaque trailers. Writing those records and interpreting Project 98 curves remain outside the profile.

[Project 2007 flat work](../OfficeIMO.Project.Tests/Fixtures/Project2024Contours/README.md#flat12-pair) supports reading and strict new-file writing in MPP12 for unstarted work assignments at 50% or 100% with matching task dates, no delay and a span below 366 days. The compact record must agree with the work, units and working calendar. Microsoft Project 16.0.20625.20206 reopened and saved the calculated two-task example with 20 and 40 hours, costs of 2,500 and 5,000, and zero slack. This evidence covers a modern application exporting the Project 2007 format. MPP12 progress, non-flat curves and baseline intervals remain outside this profile.

[Named work contours](../OfficeIMO.Project.Tests/Fixtures/Project2024Contours/README.md) support back-loaded, front-loaded, double peak, early peak, late peak and bell allocations on unstarted MPP14 work assignments at 50% or 100% for spans below 366 days. The assignment and task must share boundaries. Reading checks the cumulative work, units and working-time offsets of every segment. New-file writing checks each interval against the same weights and calendar. Project 16.0.20625.20206 exported the same 66 dated work values from the original schedule, a newly calculated file and its recalculated copy at 100%. At 50%, all 66 dated values matched between the reference and the newly calculated file. Turtle, custom curves outside the split profile and inconsistent records retain opaque source data. The strict date-only profile still rejects non-flat records.

Unstarted work assignments with [one to three interruptions](../OfficeIMO.Project.Tests/Fixtures/Project2024Contours/README.md#split-pair) can also be read and written in MPP14 at 50% or 100% allocation. Work must alternate with pauses and resume at the same allocation. This profile requires matching task and assignment boundaries and a span below 366 days. The native reader returns two to four work intervals per assignment. Calendar breaks consume no work. All 35 dated work values in the Project XML export matched after Microsoft Project reopened the newly written schedule. The weekly milestone update retains its separate single-interruption limit.

The MPP14 task flag `IgnoreResourceCalendar` is read and written on the task. When enabled, assignment calculation and native work records use the task calendar, falling back to the project calendar. The [site calendar fixture](../OfficeIMO.Project.Tests/Fixtures/Project2024Contours/README.md#site-pair) compares a Tuesday absence with an explicit override. Project reopened the new MPP14 with the expected Wednesday and Thursday finishes and 480 minutes of slack on the earlier task. Imported date projection reports the override and skips independent assignment calculation. Strict native date-only calculation rejects it.

[Staggered work assignments](../OfficeIMO.Project.Tests/Fixtures/Project2024Contours/README.md#staggered-pair) use assignment delay in working minutes. MPP14 stores tenths of a minute. A working delay that ends at shift close moves the assignment start to the next shift. Recalculate with assignment calculation enabled after changing a delay. A strict new flat work record requires the assignment start to agree with the effective calendar, task start and delay. Project re-exported all 16 dated work intervals across four paired assignments with delays from zero to 600 minutes. Assignment leveling delays remain separate opaque inputs.

MPP14 reading and new-file writing also support a single flat actual work interval followed by a flat remainder or completion at 50% or 100% allocation. Task and assignment dates, work, progress, stop and resume must agree with the effective calendar over fewer than 366 days. Reading checks the actual-work indicator and both binary records. [Six Project-authored assignments](../OfficeIMO.Project.Tests/Fixtures/Project2024Progress) cover lunch, overnight and completion boundaries. Project 16.0.20625.20206 opened, saved and reopened the native conversion with all six progress percentages, durations and work totals intact. Converting the full XML fixture still requires loss opt-in for other fields. This evidence does not cover replacing curves in an imported file or recalculating started native work.

After a lossless MPP12, MPT12, MPP14 or MPT14 save of a newly authored plan, the same in-memory document can add tasks, recalculate assignments and rebuild the file from the model. For editable projects and document templates in those generations up to 4 MiB with a generated summary, the reader checks that rebuilding reproduces every byte. Plans can be unassigned or have supported unstarted flat work. MPP14 also supports named and interrupted contours and saved baseline pairs. Project opened an MPT12 template and the MPP12 created from it. Adding a one-day dependent task retained all ten daily work values and 480 minutes of slack on the parallel task. Project exported its own unassigned row for the new task. Only an exact match enables strict structural editing and assignment recalculation on reopen. Files changed by another producer and read-only loads retain the conservative source checks. Project reopened an unassigned template and a project created from it, including a new dependent task following a 90-minute elapsed delay. Project 16.0.20625.20206 reopened the edited delivery plan, after adding, reparenting and then deleting a dependent task. The hierarchy, dates and 20 hours of assigned work survived each application save and reopen. A separate two-day plan retained all 66 baseline intervals after reopening, adding a parallel one-day task and recalculating. Project exported 480 minutes of free and total slack for the new task.

The executable quick start produces a five-day assignment at 50% allocation. Microsoft Project build 16.0.20625.20206 opened the MPP14 file with alerts enabled, saved it and reopened it. The assignment retained 1,200 minutes of work from 8 October 2026 at 08:00 to 14 October at 17:00. The 72-byte flat record agreed with the application save. The MSPDI flag `ProjectExternallyEdited` exports as false for a new native plan. An explicit true flag still requires loss assessment.

### MPP14 milestone lag updates

`PreviewDependencyLag` calculates the original and proposed task dates, float, and assignment work intervals. The profile covers one local finish-to-start link from a top-level automatic fixed-units task to a top-level automatic unassigned milestone. The predecessor has an unstarted, 100% work assignment with a flat curve or a single interruption, and its resource calendar can include a dated exception. The preview reports the predecessor finish, working lag, and resulting milestone bound. It leaves native cost and rate data in the source. The proposal keeps the original lag unit and increases by whole project workdays. `ApplyDependencyLag` requires the original document revision, and default strict save carries the work curves, actuals, cost, and baselines into the new MPP.

The synthetic flat and split files produced in Microsoft Project build 16.0.20625.20142 exercise a zero-to-one-working-day edit. Both plans retain 1,920 minutes of assignment work and zero actual work, with free and total float remaining at zero. The [fixture manifest](../OfficeIMO.Project.Tests/Fixtures/Project2024WeeklyUpdate/manifest.json) records the inputs and producer, and the [verification commands](../../Build/Project/README.md) cover unchanged source bytes, immediate native readback, and application reopen.

## MPX exchange

| Area | Qualified contract | Boundary |
| --- | --- | --- |
| Dialect | MPX 4.0/4.1 input, MPX 4.0 output, numeric field tables, English fields and enumerations, [five localized numeric-table profiles](../OfficeIMO.Project.Tests/Fixtures/MpxLocalized/README.md) | Other versions and vocabularies are unqualified. Localized task durations cover working and elapsed minutes, hours, days, weeks and months. Rewrites use English tokens (mon and emon for months) and numeric dates. Date style 9 becomes 0 with a reported loss |
| Encoding | Windows-1252 ANSI, DOS 437/850, Macintosh Roman | Four independent encoding readbacks; unrepresentable output characters fail before writing |
| Framing and values | Declared delimiter, doubled quotes, numeric separators, MDY/DMY/YMD dates, English date names, 12/24-hour clocks, working/elapsed durations, rate units, currency formatting | New output uses explicit minute-resolution dates. Rewrites reject `+`, `-`, `.`, `%`, and `?` delimiters because they conflict with dependency syntax; ambiguous input links remain opaque. Source currency symbols do not establish a currency code |
| Lifecycle | Exact unchanged bytes; canonical edited output; task/resource/assignment creation, deletion, hierarchy edits, notes, calendars, and links | Seven authored and seven independently produced lifecycle cases have independent reader comparisons. UID-zero project summaries are emitted first; a different source position requires explicit loss permission |
| Mapped fields | Core task/resource dates, work/cost/progress, constraints, priority, links, default baseline, and supported scalar custom fields | Task Text1–10, resource Text1–5, Number1–5, Flag1–10, Cost1–3, Duration1–3, and task Start/Finish1–5; other fields require explicit omission permission. An empty default baseline record has no MPX representation |
| Calendars | Base/resource calendars, weekly intervals, date exceptions, and bounded work-week projection | At most 250 base calendars, 250 exceptions per calendar, and three intervals per day. Assessment reports calendar identity changes, absent-kind defaults, missing base-weekday materialization, legacy dated weekdays becoming exceptions, adjacent-exception merging, and omitted labels/structure |
| Limits | 9,999 tasks/resources, 100 assignments per task, configurable input/output and entity budgets | Fractional progress rounds to the integer model with a loss diagnostic; source bytes retain the original value |
| Unknown content | Original bytes retain unmapped fields, recurrence metadata, DDE/OLE records, and other unknown records | Rewriting requires explicit loss permission; retained external records never execute or resolve files |
| Independent corpus | Eighteen English historical MPX fixtures and four encoding fixtures | Comparison retains derived remaining duration, WBS, and integer-progress differences as observations. No legacy Microsoft Project application readback |

## Inspection and host discovery

`Inspect().NativeEditProfile` distinguishes source preservation, recognized weekly
assignments, a rebuildable model and detected signature storage. Generation and
producer version are independent. The producer string comes from the file and
cannot prove that an edit is safe. Read-only inspection skips reconstruction.
Check the specific change with `AssessSave`. The Reader summary, CLI inspection
and MCP `officeimo_inspect` expose format, recorded producer and profile when
available. MPX has no native profile.

The XML to MPP route uses `OfficeWorkflowRouteOptions.ProjectFormat` with MPP14
as the default. CLI and MCP can select MPP8, MPP9, MPP12 or MPP14. The workflow
checks the target generation when reopening staged output and rejects lossy
creation. Microsoft Project 16.0.20625.20206 opened the MPP9, MPP12 and MPP14
MCP exports with alerts enabled. The two-day task retained its name and finish
after a native save and second open. MPP8 has managed readback only in this check.

## Runtime and scale

The package targets `netstandard2.0`, `net10.0`, and Windows `net472`. Contract tests run on Windows for .NET 8/10/.NET Framework 4.7.2 and on Ubuntu WSL for .NET 8/10. Local packed-package consumption and Linux x64 .NET 8 NativeAOT executables exercise the fluent/XML/stream lifecycle and native creation, repeated edits, baselines, templates, and XML conversion. The AOT checks are bounded smoke tests, not coverage of every field or input. Windows x64 trimmed and NativeAOT consumers also exercise strict calculated MPP14 creation, inspection and task edits. macOS and full application integration on other producer builds remain unqualified.

The Project workbench in Studio for Windows and Linux opens MPP, MPT, MPX and Project XML with untrusted input limits. Filter by task name or UID and inspect stored dates and diagnostics. Renaming a task requires a strict save to a new local file with the detected format and matching extension. Direct provider writes cannot guarantee exclusive creation and are rejected. Studio reopens the bytes and verifies task identities, names, dates, summary flags and relationship counts before publication. It leaves the source untouched and does not recalculate. Headless Avalonia checks on Windows and Ubuntu under WSL exercise the shell, selection, filtering, blocked destinations and save-copy behavior with injected dialogs. Native OS pickers remain unqualified.

On Mac, iPad and iPhone, choose **Project schedules** in Studio. The Swift workbench reads a file of up to 16 MiB, displays the stored schedule and diagnostics, and filters by name or UID. **Save a copy** passes the verified bytes to the system exporter. Choose a new destination. The exporter controls replacement and provider behavior. The Swift file and engine paths on Apple silicon macOS and iOS 27 simulators for iPhone and iPad produced identical MPP14 copies after a Unicode task rename. Microsoft Project reopened the copy and retained the 20-hour assignment. This check used a bundled input and local output. Interactive file selection, provider writes, physical mobile devices and other input formats still need independent Apple host checks.

The browser [Project inspector](../../Website/content/browser/inspect-project.md) uses the trimmed .NET worker and the 16 MiB untrusted input limit. It displays stored dates, exports a text task list or Gantt chart (SVG, ZIP for multiple pages), and converts MPP, MPT and MPX to Project XML with omission warnings. Project XML to MPP14 requires a lossless mapping. Output schedules are reopened before download. Charts are bounded to 1,000 rows, 260 weeks, 30 pages and 16 MiB of SVG. Only MPP14 supports renaming an existing task by UID in a separate copy. The worker applies strict save policy and reopens the bytes before offering the download. Chromium checks the Project 2024 delivery sample, a renamed copy, SVG labels, XML task names, strict MPP14 creation and invalid input. Microsoft Project 2024 opened, saved and reopened the downloaded copy with the new name and unchanged assignment work.

The shared PowerForge benchmark runner measures process startup, load, validation, scalar edit, save, and independent streaming XML readback. Cases contain 1,000/10,000/100,000 tasks; a 10,000-level hierarchy; up to four predecessors per task; 100,000 timephased intervals; a 10,000-calendar inheritance chain; and 10,000 mirrored calendar exceptions. Calendar binding, cycle detection, and mirror matching use linear traversals with cancellation checkpoints. Explicit larger outline/element budgets are used where needed. Inputs are synthetic, so these measurements are not guarantees for arbitrary files with large opaque XML payloads.

The qualification budgets are 2 GiB process peak working set, 4 GiB allocated during load/edit/save, and 30 seconds median lifecycle time on the recorded reference machine. Cancellation is cooperative and checked during parsing and record traversal; it cannot interrupt an individual platform XML allocation. See [verification tooling](../../Build/Project/README.md) for reproduction and evidence handling.
