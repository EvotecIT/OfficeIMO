# Fraction number formats in chart labels

`generate.py` writes `fractions.pptx` with one column chart per slide, using the package writer of the
`AutomaticColors` fixtures. Every column has a data label with a fraction format, and its value as the category name.
The title names the format and the first value.

Microsoft PowerPoint 16.118 on macOS 27.2 exported the PDF reference. It shows that:

- A label shows the last convergent of the continued fraction of its value whose denominator has at most as many digits
  as the format. This is often not the nearest fraction: with `# ?/?`, 0.3 is `2/7` and 0.1 is `0`.
- Fixed denominators, such as `# ?/8`, are rounded to the nearest fraction, halves away from zero, and not reduced.
- Without a digit for whole numbers, zero is `0/1` and five is `5/1`. Otherwise a fraction of zero is left out.
- A negative value that is rounded to zero keeps its sign in `# ?/?` (`-0`), but not without a digit for whole numbers
  (`0/1`).
- Unused digits leave blanks before the fraction, and none after it.

Charts follow these rules. Cells and the `TEXT` function show the nearest fraction, because no Excel reference covers
them.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/Charts/Fractions/generate.py` from the repository root to
recreate the presentation. To refresh the reference, open it in PowerPoint and export it as PDF.

The generator, presentation and reference use the repository's [MIT license](../../../../../LICENSE).
