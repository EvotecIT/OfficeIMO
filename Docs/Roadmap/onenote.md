# OneNote

Open work for OneNote sections and notebooks. The [OneNote guide](../officeimo.onenote-guide.md) and the [current state](../officeimo.onenote.current-state.md) describe what is supported.

## Reading and editing

- **Text in non-Latin scripts**: Decode single-byte paragraph text (`TextExtendedAscii`) with the right code page. This needs a section saved by OneNote in a Polish, Cyrillic, Greek or East Asian locale; until then the reader keeps Latin-1 and doesn't guess.
- **Layout and page details**: Extend reading, editing and export of rich positioning, page metadata and independently produced `.one` files. Unsupported records are kept or reported.
- **Videos, add-in pictures and ink in text**: Add typed support once samples made by OneNote show how these are stored.
- **`.onex` files**: Detect `.onex` once its container is publicly documented and is one the readers already handle.
