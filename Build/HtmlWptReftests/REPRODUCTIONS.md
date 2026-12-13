# Reduced cases from the first measurement

Render each test and reference as a separate document starting with
`<!doctype html><meta charset=utf-8>`. The differences below are from
the screen viewport run unless marked print. The snippets reduce the
reported behavior to the relevant styles and markup.

## OfficeIMO.Html

### Float clearance after adjoining margins

The cleared block should start immediately below the float and form a
60 × 60 green square. The reduced pair differed at 13,800 pixels.

```html
<div style="width:60px;background:red">
  <div><div style="float:left;width:60px;height:30px;background:green"></div></div>
  <div style="margin-top:200px;clear:left;height:30px;background:green"></div>
</div>
```

Reference with the same body defaults.

```html
<div style="width:60px;height:60px;background:green"></div>
```

[WPT float clearance case](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/CSS2/floats-clear/adjoining-float-before-clearance.html)

### Absolute positioning on the root box

The green border should paint at the absolute offset from the initial
containing block. The reduced pair differed at 1,344 pixels.

```html
<html style="position:absolute;top:30px;left:50px;width:50px;height:50px;border:6px solid green"><body></body></html>
```

Reference with the same geometry on an ordinary element. For the test
above, put the `meta` tag inside `head` so the opening `html` tag comes first.

```html
<div style="position:absolute;top:30px;left:50px;width:50px;height:50px;border:6px solid green"></div>
```

[WPT initial containing block case](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/CSS2/abspos/abspos-containing-block-initial-004a.xht)

### Column balancing before a spanner

Unconstrained columns should balance before the spanner. The result
should match a single 60 × 60 green block. The reduced pair differed at
5,400 pixels.

```html
<div style="columns:2;column-fill:auto;column-gap:0;width:60px;background:red">
  <div style="height:120px;background:green"></div>
  <div style="column-span:all"></div>
</div>
```

[WPT column balancing case](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/css-multicol/always-balancing-before-column-span.html)

### Collapsed table border next to a short empty row

The two-pixel empty row should produce the same horizontal rule as a
12-pixel bottom border on the row above. The reduced pair differed at
20 pixels.

```html
<style>
  table { display:inline-table; border-collapse:collapse }
  td { border:10px solid black; padding:0; line-height:0 }
  i { display:inline-block; width:10px; height:10px; background:gray }
</style>
<table>
  <tr><td><i></i><td><i></i>
  <tr style="height:2px">
  <tr><td><i></i><td><i></i>
</table>
```

For the reference, remove the empty row and set `border-bottom-width:12px`
on both cells in the first row.

[WPT empty row case](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/CSS2/tables/border-collapse-empty-row.html)

### Empty inline element in bidirectional text

The empty span should leave the visual order unchanged. Render once
with the empty span and again with it removed. The reduced pair
differed at 575 pixels.

```html
<span dir=auto>1;234<span></span>;56א;</span>
```

[WPT empty inline case](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/css-text/bidi/empty-span-001.html)

### Background clipped to the border area

The blue gradient should fill the transparent border and leave the
inside white. Compare with the same box using a solid blue border and
no background. The reduced pair differed at 1,800 pixels.

```html
<div style="width:60px;height:30px;border:10px solid transparent;
            background:linear-gradient(blue,blue);background-clip:border-area"></div>
```

[WPT border-area case](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/css-backgrounds/background-clip/clip-border-area-solid.html)

### Trailing page after body and child breaks

Render these with the print profile. The two examples differ. The first
has two boxes and prints two pages. A break after the final box has no
following content. The second explicitly starts an empty third box on a
new page. Its first two pages match the first example, followed by a
blank third page.

The linked WPT test and its original reference both print two pages.
The reference uses two full-height boxes. The additional empty box
below tests a separate boundary that the original pair does not cover.

```html
<style>
  @page { size:200px; margin:10px }
  body { margin:0; break-before:page; break-after:page }
  div { break-before:page; break-after:page }
</style>
<div>A</div><div>B</div>
```

```html
<style>
  @page { size:200px; margin:10px }
  body { margin:0 }
  div + div { break-before:page }
</style>
<div>A</div><div>B</div><div> </div>
```

[WPT basic pagination case](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/css-page/basic-pagination-002-print.html)

## Candidates for AngleSharp and AngleSharp.Css

These can be reproduced without OfficeIMO. Use AngleSharp 1.8.3 with
AngleSharp.Css 1.1.3 and a browsing context configured with `WithCss()`.
Query the document with the selector in the second rule and inspect the
computed color of the paragraph. `:lang(fr)` with `lang=fr` finds the
paragraph and computes green.

```html
<style>
  p { color:red }
  :lang("FR") { color:green }
</style>
<p lang=fr>Text</p>
```

| Candidate | Second selector and paragraph language | Direct provider result | Expected |
| --- | --- | --- | --- |
| Accept quoted language ranges | `:lang("FR")` with `lang=fr` | `QuerySelectorAll` throws `DomException`. Color stays red. | Match and compute green. |
| Accept comma-separated language ranges | `:lang(de, nl, fr)` with `lang=fr` | `QuerySelectorAll` throws `DomException`. Color stays red. | Match the third range and compute green. |
| Accept extended language ranges | `:lang("*-CH")` with `lang=fr-CH`, or `:lang("fr-FR")` with `lang=fr-Latn-FR` | `QuerySelectorAll` throws `DomException`. Color stays red. | Match and compute green. Recheck range matching after quoted arguments parse. |

[AngleSharp #1379](https://github.com/AngleSharp/AngleSharp/pull/1379) changes
language lookup and subtag matching for arguments that already parse. The
pinned AngleSharp 1.8.3 predates that change. All three cases also throw
and leave the paragraph red on AngleSharp 1.8.5, which includes the fix.

[WPT quoted range](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/selectors/selectors-4/lang-002.html) ·
[WPT range list](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/selectors/selectors-4/lang-012.html) ·
[WPT wildcard range](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/selectors/selectors-4/lang-007.html) ·
[WPT skipped-subtag range](https://github.com/web-platform-tests/wpt/blob/d63987ce254c38880525061eb87949f3f56716a8/css/selectors/selectors-4/lang-009.html)
