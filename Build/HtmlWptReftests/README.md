# Measure the HTML renderer with WPT reftests

Run from the OfficeIMO root with Bash, Git, Python 3 and the repository's .NET SDK.

```sh
Build/HtmlWptReftests/run.sh
```

The runner fetches a sparse, blob-filtered checkout below
`~/Developer/Scratch/officeimo-wpt/wpt`. Set `OFFICEIMO_WPT_SCRATCH` to use
another scratch directory. The script checks the revision and uses WPT's
manifest compiler at that revision to generate the selected portion of
`MANIFEST.json`. Setup needs network access to fetch the checkout and restore
tools. The render step uses only static files within the checkout and inline
resources. The project is opt-in and builds separately from the solution.

Each run writes `summary.json` with directory totals and `cases.jsonl` with
one record per test URL, including reference relationships, pixel differences
and reasons for errors or exclusions. Pass rate is `pass / (pass + fail)`.
The selected count includes all four outcomes. To inspect one test and save
its test and reference PNGs in scratch, pass the exact manifest URL.

```sh
Build/HtmlWptReftests/run.sh /css/css-page/basic-pagination-002-print.html
```

Copy `summary.json` from a full run to
[`Build/html-wpt-reftests.json`](../html-wpt-reftests.json) when updating
the measured baseline, then regenerate the support matrix with
`Build/Export-HtmlSupportMatrix.ps1`. The WPT checkout, generated input
manifest, per-case logs and images stay in scratch.

## Selected reftest subset

The selection includes the `reftest` and `print-reftest` entries under
`css/CSS2`, `css/css-page`, `css/css-break`, `css/css-tables`,
`css/css-text`, `css/css-fonts`, `css/css-backgrounds`, `css/css-multicol`
and `css/selectors`.

Screen tests use an 800 × 600 CSS-pixel viewport at 96 DPI. Both screen and
print tests use the renderer's browser user-agent styles and accept embedded
data URLs within its resource limits. Print tests use print media, a default
5 × 3 inch page with half-inch margins and any authored page rules. Wide print
content keeps its original scale. Print references compare selected pages in order.
A match requires at least one matching reference if the test declares any,
and every mismatch reference must differ. The comparison uses the maximum
absolute RGB channel difference and the number of differing pixels per
page, with reference-specific fuzzy bounds taking precedence over the
default. Identical images qualify when either lower fuzzy bound is zero,
as in WPT's executor.

This is an adapted static rendering measurement. XHTML files enter the
public HTML parser. For XHTML tests and references the runner unwraps a single
CDATA section enclosing a stylesheet. Ahem is available from the checkout. The PNG
path uses the engine's own layout and PDF-backed paint. Font fallback can
depend on the host. A pass records a relationship between two OfficeIMO
images, so an omission shared by both can pass. Browser chrome, HTTP
headers, scripting, testdriver, input state and WPT server behavior are
outside this measurement. Files or references needing those facilities,
CSS keyframes, another document parser or unavailable resources are
reported as unsupported with a reason when detected. Errors report cases
the runner attempted but could not compare. An incomplete render for any
reference leaves the test result incomplete and preserves the reference reason.

The inputs are from [web-platform-tests at `d63987ce`](https://github.com/web-platform-tests/wpt/tree/d63987ce254c38880525061eb87949f3f56716a8).
The checkout carries the [WPT contributors' BSD 3-Clause license](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/LICENSE.md)
and any file-specific notices, including [font notices](https://github.com/web-platform-tests/wpt/tree/d63987ce254c38880525061eb87949f3f56716a8/fonts).
See [WPT's reftest documentation](https://web-platform-tests.org/writing-tests/reftests.html)
and [print reftest documentation](https://web-platform-tests.org/writing-tests/print-reftests.html)
for the browser test contracts. The [reduced cases](REPRODUCTIONS.md) link
to the original tests.
