# How slides look in PowerPoint

`generate.py` writes `slide-appearance.pptx` with 33 slides:

| Slides | Content |
| --- | --- |
| 1-7 | Autofit stored in the slide, layout and master, and text boxes that grow |
| 8-12 | Transparent, pattern, picture and gradient fills, and lines |
| 13-20 | Shadows, inner shadows, glows, soft edges, reflections, theme styles, bevels and text effects |
| 21-24 | Pictures with frames, shapes and effects, and groups |
| 25-26 | Placeholders that take their look from the layout, and text in mirrored shapes and groups |
| 27-33 | Text areas, stored adjustments, connectors with line ends, and all preset shapes |

It was opened in Microsoft PowerPoint 16.118 for Mac and exported as PDF. The export is not
stored here because of its size; the colours in `PowerPointSlideAppearanceTests` were read from it.

The export shows that:

- Text shrinks only by a scale that is stored in the slide or its layout. Autofit without a
  stored scale leaves the text at its full size.
- Text in a stretched group keeps its size, and text in a mirrored shape or group stays readable.
  Two mirrorings turn a shape back, not its text upside down.
- A shadow blurs with a third of its radius as the deviation. A glow is half as strong at half
  of its radius, and a soft edge at 0.85 of its radius inside the outline.
- A transparent fill weakens the shadow and shows it. Text casts a shadow as well when the fill
  of its shape is missing or transparent. A shadow turns with its shape unless told otherwise.
- The effects of a group follow everything in it, and its content is not cut at its frame.
- The line of a picture lies around the picture, the line of a shape half over its edge.
- Patterns have one pixel for each point and are aligned to the slide.
- A gradient between two colours starts and ends slowly and mixes their light. One with more colours
  changes evenly. A linear gradient runs from corner to corner, and a circular one from its focus to
  the circle through all corners.
- A bevel is lit the same wherever its surface leans the same way, whatever its size and shape.
- Round and square line ends are part of the length of a dash.

The exports of this library differ in one point: a repeated picture without a stored resolution
counts 96 pixels for an inch, as elsewhere in the library, where PowerPoint for Mac counts 72.
Reflections, compound lines, curved text and the gradients of letters are not drawn and are
reported, and so are bevels with another profile, light or material than those on slide 19. The colours of recoloured pictures follow the
descriptions in ECMA-376, and the outlines, shadows and glows of letters follow the rules for
shapes. Neither was measured in the export.

Run `python3 Sources/OfficeIMO.TestAssets/Documents/SlideAppearance/generate.py` from the
repository root to recreate the presentation. It uses only the Python standard library and
fixed timestamps, so the bytes are reproducible.

| File | SHA-256 |
| --- | --- |
| `slide-appearance.pptx` | `cf902f81e5dcd2099dcdb1bbc95575cc8eabb145d5fdfdc4f9a40c2d72091eb6` |

The generator and presentation use the repository's [MIT license](../../../../LICENSE).
