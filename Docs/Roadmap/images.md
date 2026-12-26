# Images

Reading, editing, drawing and saving raster and SVG images in `OfficeIMO.Core`. The [image export capability matrix](../officeimo.image-export-capability-matrix.md) and the [raster workflows guide](../officeimo.core-raster-workflows.md) describe current support.

## Image formats

- **Sixteen-bit images**: Keep sixteen-bit samples through decoding, editing and saving. `OfficeRasterImage` holds eight bits per channel today, so deeper sources lose precision; change the image model and document image preparation together.
- **AVIF output**: Extend [AVIF output](../officeimo.image-export-capability-matrix.md#avif-still-image-output) with palette coding for text and flat graphics, exact lossless 4:4:4 images, ten-bit samples and ICC profiles. The decoder has to accept each addition too.
- **AVIF input**: Open 4:4:4 and twelve-bit files in the [managed AVIF decoder](../officeimo.core-guide.md), which most HDR sample files need.
- **HDR photos in HEIC**: Apply HDR gain maps in the [optional HEIC path](../officeimo.image-export-capability-matrix.md#heicheif-still-images-with-an-opt-in-codec). Keep pixel decoding in licensed system codecs.
- **HEIC on Windows and Linux**: Establish a licensed way to read HEIC photos on hosts without a system codec. Keep OfficeIMO free of COM and of any bundled or owned HEVC decoder.
- **Clear HEIC codec errors**: Report the `image-codec-unavailable` diagnostic and its `NoPlatformCodec` reason through the shared document conversion API, as direct image decoding does.
- **EMF and WMF as raster images**: Draw old Windows metafiles to pixels within fixed resource limits, where real Office documents show a visible gain. Leave PCX and other uncommon formats to a codec supplied by the caller.

## Size and memory

- **Smaller lossless WebP for large images**: Compress images above four million pixels, or with little working memory available, instead of storing exact literals. Keep cancellation and output size limits.
- **Less memory for layered pages**: Size blend and soft-mask layers to their content instead of the whole page, so pages with many layers fit the default pixel budget. Check for unchanged pixels and lower peak memory on real multi-layer files.

## SVG text

- **Smaller fonts in SVG**: Reduce embedded SVG fonts to the glyphs the text needs, including those used by shaping, fallback and color fonts.
- **More SVG text as outlines**: Extend `SvgTextAsPaths` to wrapped, decorated, vertical and complex-script text. It handles single-line horizontal ASCII text today and keeps fonts for the rest.
- **Matching text placement in SVG and raster images**: Compare text position and logical text in SVG and raster output drawn with the same registered fonts, and fix the differences.
