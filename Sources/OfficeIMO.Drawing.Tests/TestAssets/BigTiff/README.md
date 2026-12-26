# BigTIFF fixtures

Three 56×40 pictures written by independent producers, with 64-bit offsets and 20-byte directory entries.

- `big-endian-tiled-pages.tif` (tifffile): big-endian, two pages of 16×16 Deflate tiles with a horizontal
  predictor. Tile offsets are LONG8 arrays; the second page is the inverted first page.
- `jpeg-ycbcr-strips.tif` (tifffile and imagecodecs): little-endian JPEG strips of 16 rows, YCbCr with 2×2 chroma.
- `profiles.tif` (Pillow): little-endian and uncompressed, with an sRGB ICC profile, 300 DPI, a camera make,
  an Exif directory holding `DateTimeOriginal`, and orientation 6.

The pixel at column `x` and row `y` is `(4x, 6y, 2x + 2y)`, and `(220, 30, 40)` for columns 16–39 of rows 10–19.
