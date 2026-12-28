# OfficeIMO Studio

The desktop app for Windows and Linux and the native apps for Mac, iPad and iPhone. The [Studio guide](../officeimo.studio-guide.md) and the [Apple apps design](../officeimo.studio-apple-native-design.md) describe how they work, and the [Studio page](https://officeimo.com/studio/#features) lists what each platform supports.

## Files, saving and recovery

- **Full disks and missing drives**: Check saving to full or disconnected drives on Windows and to physical removable drives on Linux, keeping the original file and a usable recovery copy. An [isolated Linux check](../../Sources/OfficeIMO.Studio.Tests/README.md) covers this today.
- **Protection against overwriting a source**: Complete input and output checks across open tabs, text recognition, conversion, assembly, saved jobs and Save As. Cover case rules, links, files replaced by another app, read-only files and cloud storage.
- **Sandboxed Linux storage**: Open and save files that a sandboxed Linux package reaches only through the system's file portal, keeping access and detecting outside changes.
- **Provider files in long sessions**: Release replaced cloud-storage file references while Studio runs. Today they stay open until the window closes.

## Editing, forms and pages

- **Editing text and images**: Complete direct editing of supported text, images, markup, crops and form fields, with visible bounds, keyboard and numeric controls and clear undo steps. Explain unsupported content before changing anything.
- **Form validation on the page**: Show validation messages next to the field being filled. Today they appear in a tooltip and the inspector.
- **Forms from other apps**: Check exported values and field appearances with forms from more producers, and fill radio buttons with ambiguous appearances on the page. Add missing form behavior to `OfficeIMO.Pdf`.
- **Comments in other PDF readers**: Check replies and review states made in Studio in independent PDF readers, and extend comment exchange where a review handed to another app needs it.

## Signing

- **Picture signatures on restricted PDFs**: Place picture signatures on forms and other PDFs that accept only annotations. Today only drawn and typed signatures work there.
- **Certificate signing on Linux**: Sign with a certificate file and its password, and explain when Linux has no certificate store. Evaluate PKCS#11 and NSS tokens, and never store the private key in Studio.
- **Long-term validation**: Add revocation and timestamp evidence when signing, so that a signature stays verifiable for years. Ask before using the network and report the evidence actually embedded.
- **Visible certificate signatures on Apple devices**: Add a visible appearance to certificate signatures on Mac, iPad and iPhone. Today they are invisible.
- **Keychain and smart-card signing**: Sign with identities from the keychain or a smart card in the Apple apps. Today they need a certificate file.

## Review and comparison

- **Text changes in desktop comparison**: List inserted, deleted and moved text and pages on Windows and Linux, and flag uncertain scanned pages. Keep page ranges and the visual report. The Apple apps already compare text, images and pages.
- **Comparison reports on Apple devices**: Save a comparison as a report on Mac, iPad and iPhone.
- **Redaction with saved rules**: Use the shared rule files, saved decisions and progress of `OfficeIMO.Workflows` in Studio's redaction, including several files and recognized text on scanned pages. Cancel earlier approvals when an input changes.
- **Distance ruler**: Add a temporary ruler for distances on the page in points, inches or millimeters. Respect cropping, rotation, page units and zoom, support the keyboard and never change the document.
- **Accessibility repair**: Show accessibility problems in an imported PDF by page and object, with review of reading order and tags, previews of supported repairs and a list of manual checks. Test results with assistive technology.
- **Print production checks**: List font, color, image resolution, transparency, output intent and page box problems with links to pages. Separate proposed fixes from accepted changes and check the output again.

## Automation

- **Multi-step recipes**: Combine several steps in [saved conversion jobs](../officeimo.workflows-guide.md#saved-conversion-jobs), with limits per step, a history of attempts and defined resume points. Share them with the command line and PowerShell, and never let a recipe approve new inputs or destructive changes.
- **Cloud inputs in saved jobs**: Read files from cloud storage in saved jobs, with explicit, lasting permission and checks that the source is still the same.

## Scanning and printing

- **Paper scanners on the desktop**: Scan from TWAIN, WIA and SANE devices with page settings and cancellation, and pass pages to cleanup, text recognition and assembly. Keep scanner dependencies optional and separate from the engines.
- **More scan cleanup**: Add a histogram, flips, rotation by any angle and processing of selected pages together. Preview page order and quality, keep the original, and warn when text, forms or signatures would be lost.
- **Printing on physical printers**: Make paper and duplex choices easier to browse. Check mixed orientations, color and grayscale, margins, cancellation and collated duplex copies on real Windows and Linux printers.
- **Printing through MCP**: Define queue authorization and cancellation, then add printing to the MCP server. Its current sheet planner never contacts a printer.

## Accessibility and languages

- **Screen readers on Windows and Linux**: Test tabs, pages, comments, forms, dialogs and progress with Narrator, NVDA and Orca. Fix unclear names, duplicate announcements, lost focus and ambiguous selection.
- **Markup in VoiceOver**: Describe markup such as highlights and shapes. Today VoiceOver reads page text, form fields and comments.
- **Windows high contrast**: Follow the Windows high-contrast setting automatically. Today the user chooses it in Studio.
- **Translated engine messages**: Show errors, check results, conversion descriptions and progress from the engine in the app's language on every platform, with English as the fallback.
- **More languages**: Add more interface languages to the desktop and Apple apps together, and check the remaining dialogs and long labels on Windows and Linux.

## Window and display

- **Native window behavior**: Check title bars, full screen, focus, Windows keyboard shortcuts, and GNOME and KDE dialogs and fonts on X11 or Wayland.
- **Screens at every size**: Automate rendered checks of every main screen across window sizes, display scaling, monitor changes, light, dark and high contrast, long translations and keyboard use. Fix the defects they find.
- **Movable panes**: Evaluate docking the sidebar and more layout choices when users ask for them.
- **Dark pages and Text Mode on Windows and Linux**: Show pages light on dark for reading, and the text alone in a chosen size, as the Mac, iPad and iPhone apps do.
- **Pictures on dark pages**: Keep photos in their own colors when the page around them is shown dark.

## Speed and large documents

- **Speed and memory targets**: Measure startup, first page, search, scrolling, zoom, editing, cancellation and memory with small, scanned and long PDFs, then set limits. Check that repeated opening and closing releases memory.
- **Protected and heavily annotated PDFs**: Measure first-page display and scrolling on long annotated and protected files. Reuse editing information where that helps, without weakening permissions.
- **Sharp pages at high zoom**: Render only the visible part of image-drawn desktop pages at full resolution. Today these pages blur at high zoom, for example above 200 percent on a 2x display.

## Installing and updating

- **Opening files from Explorer**: Register Studio for PDF and its supported conversion formats in the Windows installer, including Open With and default apps. Check that double-clicking a file opens it in the running window.
- **Linux app icons**: Install icons in several sizes or as SVG with the Debian package, which has a single 512-pixel image today.
- **Installation checks**: Extend the release checks, which install, start, upgrade and remove every package, with opening and editing a document. Offer a clear way to remove local history and recovery data.
- **Flatpak and RPM**: Publish Studio on Flathub and as an RPM for x64 and Arm64, with file access through the desktop's file chooser and the Debian package's file types. Check both on Fedora and another Flatpak system.
- **Scoop**: Publish the manifest that every release prepares once the [Scoop Extras request](https://github.com/ScoopInstaller/Extras/issues/19317) is accepted, and update it with each release.
- **Updates for direct downloads**: Define the update source, signatures, version checks, rollback and failed-update recovery before adding automatic updates. Keep manual and store updates supported.
- **Open in Studio from a browser**: Add an optional browser extension that sends a chosen document to Studio over a small, authenticated local connection. Accept only known extensions and handle pages that need sign-in explicitly.

## Mac, iPad and iPhone apps

- **Remaining desktop features**: Bring text and image editing and the other partial or missing features in the [feature table](https://officeimo.com/studio/#features) to Apple devices, using the shared engine and each platform's own conventions.
- **Document assistant on Apple devices**: Answer questions about a PDF with page citations on Mac, iPad and iPhone, as Studio on Windows and Linux does.
- **XFA forms**: Offer a choice to keep or remove the XFA part of a hybrid form, and explain that removing it can end Adobe Reader usage rights.
- **Faster scans**: Decode scanned images only as large as needed and stop re-encoding them, for faster opening and zoom with less memory. Open 600 dpi pages too. [Current measurements](../officeimo.studio-apple-native-design.md#measurements) are the baseline.
- **Measurements on a physical iPad**: [Measure](../../Apple/OfficeIMOStudio/Measurements/Measure-EngineProof.ps1) launch, first page, rendering and peak memory on a real iPad with long and scanned PDFs. Repeat the Mac and simulator timings on an idle computer.
- **Engine check on Windows**: Run the [engine check](../../Sources/OfficeIMO.Studio.Native/Test-NativeEngine.ps1) that passes on the Mac against the Windows build of the native library.
- **Mac app behavior**: Check Finder opening, drag and drop, recent files, save conflicts, autosave, full screen, VoiceOver and keyboard use. Try Continuity Camera and printing with a real device and printer.
- **iPad and iPhone app behavior**: Check opening and saving in place, Pencil and Scribble, keyboards, several windows, low memory, suspend and restore, VoiceOver, the document camera and printing on devices.
- **Share extension**: Add a share extension for sending files to Studio from other iPad and iPhone apps.
- **iPhone Duo**: Keep the open document, position, selection and unfinished edit when the phone folds or unfolds, and redraw the page at the new width.

## Apple app distribution

- **Mac App Store and App Store**: Publish the Mac, iPad and iPhone apps under one App Store listing, with a TestFlight beta requested by every OfficeIMO release. Check signing, privacy details and third-party notices in the exact released files.
- **Direct Mac download**: Add a notarized DMG to the GitHub release and check it with Gatekeeper. Use the same sandbox and permissions as the App Store version.
