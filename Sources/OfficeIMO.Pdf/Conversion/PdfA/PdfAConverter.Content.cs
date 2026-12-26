using System.Globalization;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    private const int MaximumGraphicsStateNesting = 28;
    private const int MaximumFormDepth = 64;
    private int MaximumStringBytes => _part == 1 ? 65535 : 32767;
    private const int MaximumNameBytes = 127;

    private static readonly HashSet<string> ContentOperators = new(StringComparer.Ordinal) {
        "b", "B", "b*", "B*", "BDC", "BI", "BMC", "BT", "BX", "c", "cm", "CS", "cs", "d", "d0", "d1", "Do", "DP",
        "EI", "EMC", "ET", "EX", "f", "F", "f*", "G", "g", "gs", "h", "i", "ID", "j", "J", "K", "k", "l", "m", "M",
        "MP", "n", "q", "Q", "re", "RG", "rg", "ri", "s", "S", "SC", "sc", "SCN", "scn", "sh", "T*", "Tc", "Td",
        "TD", "Tf", "Tj", "TJ", "TL", "Tm", "Tr", "Ts", "Tw", "Tz", "v", "w", "W", "W*", "y", "'", "\""
    };

    private static readonly HashSet<string> RenderingIntents = new(StringComparer.Ordinal) {
        "RelativeColorimetric", "AbsoluteColorimetric", "Perceptual", "Saturation"
    };

    private static readonly HashSet<string> BlendModes = new(StringComparer.Ordinal) {
        "Normal", "Compatible", "Multiply", "Screen", "Overlay", "Darken", "Lighten", "ColorDodge", "ColorBurn",
        "HardLight", "SoftLight", "Difference", "Exclusion", "Hue", "Saturation", "Color", "Luminosity"
    };

    /// <summary>One font as the pages use it: which codes are drawn and whether any are visible.</summary>
    private sealed class FontUse {
        internal FontUse(PdfDictionary font, string resourceName, string location) {
            Font = font;
            ResourceName = resourceName;
            Location = location;
        }

        internal PdfDictionary Font { get; }
        internal string ResourceName { get; }
        internal string Location { get; }
        internal SortedSet<int> Codes { get; } = new();
        internal SortedSet<int> VisibleCodes { get; } = new();
        internal List<(byte[] Text, bool Visible)> CompositeStrings { get; } = new();
        /// <summary>A text-showing operator drew with this font in a visible mode, even if its string was empty.</summary>
        internal bool Visible { get; set; }
    }

    /// <summary>A place that paints with a device colour space, with the resources whose Default spaces apply.</summary>
    private sealed class DeviceColorUse {
        internal DeviceColorUse(string family, string location, PdfObject? owner, PdfDictionary? resources, int pageIndex) {
            Family = family;
            Location = location;
            Owner = owner;
            Resources = resources;
            PageIndex = pageIndex;
        }

        /// <summary>The page whose content painted first with this colour; PDF/A-4 lets a page carry its own output intent.</summary>
        internal int PageIndex { get; }

        internal string Family { get; }
        internal string Location { get; }
        internal PdfObject? Owner { get; }
        internal PdfDictionary? Resources { get; }
    }

    private readonly Dictionary<PdfObject, FontUse> _fontUses = new(ReferenceComparer.Instance);
    private readonly List<DeviceColorUse> _deviceColors = new();
    // The graphics states content was walked in; UnpaintedVisit stands for resources that no content paints with.
    private readonly Dictionary<(PdfObject Content, PdfObject? Resources), HashSet<int>> _visitedContent = new(new ContentKeyComparer());
    private const int UnpaintedVisit = -1;
    private readonly HashSet<PdfObject> _checkedResources = new(ReferenceComparer.Instance);
    private readonly HashSet<PdfObject> _checkedColorSpaces = new(ReferenceComparer.Instance);

    private int _currentPageIndex = -1;

    // True for PDF/A-4 files where a page carries its own output intent, so device colour is checked per page.
    private bool _pageOutputIntents;
    private readonly List<DeviceColorCapture> _deviceColorCaptures = new();
    private readonly Dictionary<(PdfObject Content, PdfObject? Resources), DeviceColorCapture> _contentDeviceColors = new(new ContentKeyComparer());

    private void AnalyzeContent() {
        IReadOnlyList<PdfReadPage> pages = _document.Pages;
        _pageOutputIntents = _part == 4 && pages.Any(page => page.PageDictionary.Items.ContainsKey("OutputIntents"));
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            _cancellationToken.ThrowIfCancellationRequested();
            _currentPageIndex = pageIndex;
            PdfReadPage page = pages[pageIndex];
            PdfDictionary pageDictionary = page.PageDictionary;
            string location = "page " + (pageIndex + 1).ToString(CultureInfo.InvariantCulture);
            PdfDictionary? resources = page.GetFontInspectionResources();
            CheckTransparencyGroup(pageDictionary, location, pageDictionary, resources);
            var streams = new List<PdfStream>();
            PdfObject? contents = pageDictionary.Items.TryGetValue("Contents", out PdfObject? value) ? Resolve(value) : null;
            if (contents is PdfStream single) {
                streams.Add(single);
            } else if (contents is PdfArray array) {
                foreach (PdfObject item in array.Items) {
                    if (Resolve(item) is PdfStream part) streams.Add(part);
                }
            }
            _overprint = default;
            if (streams.Count > 0 && WalkContent(streams, resources, location, pageDictionary, depth: 0) is ContentNames pageNames) {
                AdoptPageResources(pageDictionary, resources, pageNames, location);
            }

            if (Resolve(pageDictionary.Items.TryGetValue("Annots", out PdfObject? annots) ? annots : null) is PdfArray annotations) {
                for (int index = 0; index < annotations.Items.Count; index++) {
                    if (ResolveDictionary(annotations.Items[index]) is not PdfDictionary annotation) continue;
                    string annotationLocation = location + ", annotation " + (index + 1).ToString(CultureInfo.InvariantCulture);
                    if (ResolveDictionary(annotation.Items.TryGetValue("AP", out PdfObject? ap) ? ap : null) is not PdfDictionary appearances) continue;
                    _resourceContexts.Add(resources);
                    foreach (KeyValuePair<string, PdfObject> state in appearances.Items) {
                        PdfObject? resolved = Resolve(state.Value);
                        if (resolved is PdfStream stream) {
                            WalkForm(stream, resources, annotationLocation + " appearance", depth: 0);
                        } else if (resolved is PdfDictionary states) {
                            foreach (PdfObject stateValue in states.Items.Values) {
                                if (Resolve(stateValue) is PdfStream stateStream) WalkForm(stateStream, resources, annotationLocation + " appearance", depth: 0);
                            }
                        }
                    }
                    _resourceContexts.RemoveAt(_resourceContexts.Count - 1);
                }
            }
        }
    }

    private void WalkForm(PdfStream form, PdfDictionary? inheritedResources, string location, int depth, bool isPattern = false) {
        if (depth > MaximumFormDepth) return;
        PdfDictionary? own = OwnResources(form.Dictionary);
        PdfDictionary? resources = own ?? inheritedResources;
        CheckTransparencyGroup(form.Dictionary, location, form, resources);
        ContentNames? names = WalkContent(new[] { form }, resources, location, form, depth);
        if (own is not null || names is null) return;
        if (!isPattern) {
            AdoptResources(form.Dictionary, inheritedResources, names.Used, location, form);
        } else if (_painted && names.Used.Any(entry => ResolveResourceObject(inheritedResources, entry.Category, entry.Name) is not null)) {
            AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                "The tiling pattern has no resources of its own and uses names only the page defines. PDF/A forbids that, and viewers do not agree on what it draws.", form);
        }
    }

    private ContentNames? WalkContent(IReadOnlyList<PdfStream> streams, PdfDictionary? resources, string location, PdfObject owner, int depth) {
        if (depth > MaximumFormDepth) return null;
        (PdfObject Content, PdfObject? Resources) key = (streams.Count == 1 ? streams[0] : owner, resources);
        if (!_contentNames.TryGetValue(key, out ContentNames? names)) {
            names = new ContentNames();
            _contentNames.Add(key, names);
        }
        if (!FirstVisit(key)) {
            // Content shared by pages is checked once, but under PDF/A-4 page output intents each page that paints it needs its
            // own device colour record, including the colour of forms nested in it.
            if (_pageOutputIntents && _contentDeviceColors.TryGetValue(key, out DeviceColorCapture? painted)) {
                string page = "page " + (_currentPageIndex + 1).ToString(CultureInfo.InvariantCulture);
                foreach (DeviceColorUse use in painted.Uses) RecordDeviceColor(use.Family, page + ", shared with " + use.Location, use.Owner, use.Resources);
            }
            // The names it leaves undefined can be defined by what draws it here.
            if (_painted) RecheckUndefinedNames(names);
            return names;
        }
        var captured = new DeviceColorCapture();
        OverprintState inheritedState = _overprint;
        _deviceColorCaptures.Add(captured);
        _openContent.Add(names);
        _resourceContexts.Add(resources);
        try {
            WalkContentOnce(streams, resources, location, owner, depth, names);
        } finally {
            _overprint = inheritedState;
            _resourceContexts.RemoveAt(_resourceContexts.Count - 1);
            _openContent.RemoveAt(_openContent.Count - 1);
            _deviceColorCaptures.RemoveAt(_deviceColorCaptures.Count - 1);
        }
        if (_pageOutputIntents) _contentDeviceColors[key] = captured;
        return names;
    }

    private void RecheckUndefinedNames(ContentNames names) {
        for (int index = 0; index < names.Undefined.Count; index++) {
            var undefined = names.Undefined[index];
            foreach (ContentNames open in _openContent) {
                if (!ReferenceEquals(open, names)) open.AddUndefined(undefined.Category, undefined.Name, undefined.Resources, undefined.Location, undefined.Owner);
            }
            CheckUndefinedName(undefined.Category, undefined.Name, undefined.Resources, undefined.Location, undefined.Owner);
        }
    }

    private bool FirstVisit((PdfObject Content, PdfObject? Resources) key) {
        if (!_visitedContent.TryGetValue(key, out HashSet<int>? visits)) {
            visits = new HashSet<int>();
            _visitedContent.Add(key, visits);
        }
        return _painted ? visits.Add(_overprint.Key) : visits.Count == 0 && visits.Add(UnpaintedVisit);
    }

    private void WalkContentOnce(IReadOnlyList<PdfStream> streams, PdfDictionary? resources, string location, PdfObject owner, int depth, ContentNames names) {
        _cancellationToken.ThrowIfCancellationRequested();

        PdfReadLimits limits = _document.ReadOptions.Limits;
        if (!PdfContentStreamSequenceDecoder.TryDecode(streams, _objects, limits, enforcePageContentLimit: false, out string content)) {
            AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location, "The content stream cannot be decoded, so its fonts and colours cannot be checked.", owner);
            return;
        }

        var stack = new Stack<(PdfDictionary? Font, string? FontName, int RenderMode, OverprintState Overprint)>();
        var inlineImages = new List<(int Start, int End)>();
        PdfDictionary? font = null;
        string? fontName = null;
        int renderMode = 0;
        int nesting = 0;
        bool reportedNesting = false;
        bool reportedLimit = false;
        PdfAConverter self = this;
        try {
            PdfContentStreamInterpreter.Interpret(
                content,
                limits.MaxContentOperations,
                operation => {
                    IReadOnlyList<object> operands = operation.Operands;
                    if (_part != 4 && !reportedLimit && (!CheckOperandLimits(operands) || _part == 1 && operands.Any(ExceedsOperandLimitsOfPart1))) {
                        reportedLimit = true;
                        AddViolation(PdfAConversionRefusalReason.ImplementationLimitExceeded, location,
                            "The content stream has a number, string, name or array beyond the PDF/A implementation limits.", owner);
                    }
                    switch (operation.Name) {
                        case "q":
                            stack.Push((font, fontName, renderMode, _overprint));
                            nesting++;
                            if (_part != 4 && nesting > MaximumGraphicsStateNesting && !reportedNesting) {
                                reportedNesting = true;
                                AddViolation(PdfAConversionRefusalReason.ImplementationLimitExceeded, location,
                                    "Graphics states are nested deeper than the PDF/A limit of 28.", owner);
                            }
                            break;
                        case "Q":
                            if (stack.Count > 0) (font, fontName, renderMode, _overprint) = stack.Pop();
                            if (nesting > 0) nesting--;
                            break;
                        case "Tf":
                            if (operands.Count >= 1 && operands[0] is string selected) {
                                fontName = selected;
                                NoteResourceName(names, "Font", selected, resources, location, owner);
                                font = ResolveResource(resources, "Font", selected);
                                if (font is null) ReportUndefinedResource(location, owner, "font", selected);
                                if (font is not null && GetName(font, "Subtype") == "Type3") WalkType3(font, resources, location, depth);
                            }
                            break;
                        case "Tr":
                            if (operands.Count >= 1 && operands[0] is double mode) renderMode = (int)mode;
                            break;
                        case "Tj":
                        case "'":
                            if (operands.Count >= 1 && operands[operands.Count - 1] is byte[] shown) RecordText(font, fontName, shown, renderMode, location, owner);
                            break;
                        case "\"":
                            if (operands.Count >= 3 && operands[2] is byte[] spaced) RecordText(font, fontName, spaced, renderMode, location, owner);
                            break;
                        case "TJ":
                            if (operands.Count >= 1 && operands[0] is List<object> items) {
                                foreach (object item in items) {
                                    if (item is byte[] part) RecordText(font, fontName, part, renderMode, location, owner);
                                }
                            }
                            break;
                        case "rg":
                        case "RG":
                            _overprint.SelectColor(stroke: operation.Name == "RG", iccCmyk: false);
                            RecordDeviceColor("DeviceRGB", location, owner, resources);
                            break;
                        case "k":
                        case "K":
                            _overprint.SelectColor(stroke: operation.Name == "K", iccCmyk: false);
                            RecordDeviceColor("DeviceCMYK", location, owner, resources);
                            break;
                        case "g":
                        case "G":
                            _overprint.SelectColor(stroke: operation.Name == "G", iccCmyk: false);
                            RecordDeviceColor("DeviceGray", location, owner, resources);
                            break;
                        case "cs":
                        case "CS":
                            if (operands.Count >= 1 && operands[0] is string space) {
                                if (!IsBuiltInColorSpaceName(space)) NoteResourceName(names, "ColorSpace", space, resources, location, owner);
                                _overprint.SelectColor(operation.Name == "CS", IsIccCmyk(ResolveColorSpaceName(space, resources)));
                                CheckColorSpaceName(space, resources, location, owner);
                                if (!IsBuiltInColorSpaceName(space) && ResolveResourceObject(resources, "ColorSpace", space) is null) {
                                    ReportUndefinedResource(location, owner, "colour space", space);
                                }
                            }
                            break;
                        case "scn":
                        case "SCN":
                            if (operands.Count >= 1 && operands[operands.Count - 1] is string patternName) {
                                NoteResourceName(names, "Pattern", patternName, resources, location, owner);
                                if (ResolveResourceObject(resources, "Pattern", patternName) is PdfObject pattern) {
                                    CheckPattern(pattern, resources, location + ", pattern " + patternName, depth);
                                }
                            }
                            break;
                        case "f":
                        case "F":
                        case "f*":
                            CheckOverprint(fill: true, stroke: false, location, owner);
                            break;
                        case "s":
                        case "S":
                            CheckOverprint(fill: false, stroke: true, location, owner);
                            break;
                        case "b":
                        case "B":
                        case "b*":
                        case "B*":
                            CheckOverprint(fill: true, stroke: true, location, owner);
                            break;
                        case "sh":
                            if (operands.Count >= 1 && operands[0] is string shadingName) {
                                NoteResourceName(names, "Shading", shadingName, resources, location, owner);
                                PdfObject? shading = ResolveResourceObject(resources, "Shading", shadingName);
                                if (shading is not null) CheckShading(shading, resources, location);
                                else ReportUndefinedResource(location, owner, "shading", shadingName);
                            }
                            break;
                        case "gs":
                            if (operands.Count >= 1 && operands[0] is string stateName) {
                                NoteResourceName(names, "ExtGState", stateName, resources, location, owner);
                                if (ResolveResourceObject(resources, "ExtGState", stateName) is not PdfDictionary state) {
                                    ReportUndefinedResource(location, owner, "graphics state", stateName);
                                    break;
                                }
                                ApplyOverprint(state);
                                if (_painted && _selectedStates.Add((state, resources))) CheckExtGState(state, resources, location + ", graphics state " + stateName, depth);
                                if (Resolve(state.Items.TryGetValue("Font", out PdfObject? stateFont) ? stateFont : null) is PdfArray { Items.Count: > 0 } fontAndSize &&
                                    ResolveDictionary(fontAndSize.Items[0]) is PdfDictionary selectedFont) {
                                    fontName = stateName;
                                    font = selectedFont;
                                    if (GetName(font, "Subtype") == "Type3") WalkType3(font, resources, location, depth);
                                }
                            }
                            break;
                        case "Do":
                            if (operands.Count >= 1 && operands[0] is string xobjectName) {
                                NoteResourceName(names, "XObject", xobjectName, resources, location, owner);
                                if (ResolveResourceObject(resources, "XObject", xobjectName) is PdfStream xobject) {
                                    self.CheckXObject(xobject, resources, location + ", XObject " + xobjectName, depth);
                                } else {
                                    ReportUndefinedResource(location, owner, "XObject", xobjectName);
                                }
                            }
                            break;
                        case "BDC":
                        case "DP":
                            if (operands.Count >= 2 && operands[1] is PdfContentDictionary marked && marked.Items.TryGetValue("Type", out object? markedType)) {
                                CheckLayerMembership(markedType as string, location, owner);
                            }
                            if (operands.Count >= 2 && operands[1] is string listName) NoteResourceName(names, "Properties", listName, resources, location, owner);
                            if (operands.Count >= 2 && operands[1] is string propertiesName && ResolveResourceObject(resources, "Properties", propertiesName) is null) {
                                ReportUndefinedResource(location, owner, "property list", propertiesName);
                            } else if (_part == 4 && operands.Count >= 2 && operands[1] is PdfContentDictionary inline &&
                                inline.Items.TryGetValue("ActualText", out object? replacement) && replacement is byte[] replacementBytes &&
                                ContainsPrivateUse(DecodeTextString(replacementBytes))) {
                                AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                                    "Marked content carries replacement text (ActualText) made of private-use characters, which PDF/A-4 forbids; removing it would require rewriting the page content.", owner);
                            }
                            break;
                        case "BI":
                            if (operation.InlineImage is not null) {
                                inlineImages.Add((operation.OperatorOffset, operation.InlineImage.EndOffset));
                                if (InlineColorSpaceName(operation.InlineImage.Dictionary) is string inlineSpace) names.Used.Add(("ColorSpace", inlineSpace));
                                CheckInlineImage(operation.InlineImage.Dictionary, resources, location, owner);
                            }
                            break;
                        case "ri":
                            if (_part != 4 && operands.Count >= 1 && operands[0] is string intent && !RenderingIntents.Contains(intent)) {
                                AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                                    "The rendering intent /" + intent + " is not one PDF/A allows.", owner);
                            }
                            break;
                        default:
                            if (!ContentOperators.Contains(operation.Name) && operation.Name.Length > 0) {
                                AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                                    "The content stream uses the operator '" + operation.Name + "', which PDF/A forbids even inside BX/EX.", owner);
                            }
                            break;
                    }
                },
                inlineImageComponentCount: name => GetComponentCount(ResolveColorSpaceName(name, resources)),
                inlineImageArrayComponentCount: array => GetComponentCount(array),
                maxGraphicsStateDepth: limits.MaxGraphicsStateDepth);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
            AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location, "The content stream exceeds a reading limit: " + exception.Message, owner);
            return;
        }
        RepairContentTokens(streams, content, inlineImages, location, owner);
        // What the content selects has been checked as painted by now; the rest of its resources is checked as unused.
        if (resources is not null) CheckUnusedResources(resources, location, depth);
    }

    private static bool IsBuiltInColorSpaceName(string name) =>
        name is "DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "Pattern" or "G" or "RGB" or "CMYK" or "I" or "Indexed";

    /// <summary>PDF/A-4 (6.2.2) requires every resource a content stream names to be defined in its resources.</summary>
    private void ReportUndefinedResource(string location, PdfObject owner, string kind, string name) {
        if (_part != 4) return;
        AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
            "The content stream uses the " + kind + " /" + name + ", which its resources do not define; PDF/A-4 requires every named resource to be defined.", owner);
    }

    private static string DecodeTextString(byte[] bytes) {
        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF) return Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
        return string.Empty;
    }

    private void WalkType3(PdfDictionary font, PdfDictionary? resources, string location, int depth) {
        PdfDictionary? own = OwnResources(font);
        PdfDictionary? fontResources = own ?? resources;
        (PdfObject Content, PdfObject? Resources) key = (font, fontResources);
        if (!FirstVisit(key)) {
            if (_painted && _contentNames.TryGetValue(key, out ContentNames? known)) RecheckUndefinedNames(known);
            return;
        }
        if (ResolveDictionary(font.Items.TryGetValue("CharProcs", out PdfObject? procs) ? procs : null) is not PdfDictionary charProcs) return;
        var names = new ContentNames();
        _contentNames[key] = names;
        foreach (KeyValuePair<string, PdfObject> glyph in charProcs.Items.ToList()) {
            if (Resolve(glyph.Value) is PdfStream glyphStream &&
                WalkContent(new[] { glyphStream }, fontResources, location + ", Type 3 glyph " + glyph.Key, glyphStream, depth + 1) is ContentNames glyphNames) {
                names.Used.UnionWith(glyphNames.Used);
                foreach (var undefined in glyphNames.Undefined) names.AddUndefined(undefined.Category, undefined.Name, undefined.Resources, undefined.Location, undefined.Owner);
            }
        }
        if (own is null) AdoptResources(font, resources, names.Used, location + ", Type 3 font", font);
    }

    private void RecordText(PdfDictionary? font, string? fontName, byte[] text, int renderMode, string location, PdfObject owner) {
        CheckOverprint(fill: renderMode is 0 or 2 or 4 or 6, stroke: renderMode is 1 or 2 or 5 or 6, location, owner);
        if (font is null) return;
        if (!_fontUses.TryGetValue(font, out FontUse? use)) {
            use = new FontUse(font, fontName ?? string.Empty, location);
            _fontUses.Add(font, use);
        }
        // Only mode 3 draws nothing; clipping modes still use the glyph outlines.
        bool visible = renderMode != 3;
        use.Visible |= visible;
        if (GetName(font, "Subtype") == "Type0") {
            string? encoding = GetName(font, "Encoding");
            if (encoding is "Identity-H" or "Identity-V") {
                for (int index = 0; index + 1 < text.Length; index += 2) {
                    int code = (text[index] << 8) | text[index + 1];
                    use.Codes.Add(code);
                    if (visible) use.VisibleCodes.Add(code);
                }
            } else if (use.CompositeStrings.Count < 4096) {
                use.CompositeStrings.Add((text, visible));
            }
            return;
        }
        foreach (byte code in text) {
            use.Codes.Add(code);
            if (visible) use.VisibleCodes.Add(code);
        }
    }

    private void RecordDeviceColor(string family, string location, PdfObject? owner, PdfDictionary? resources) {
        var use = new DeviceColorUse(family, location, owner, resources, _currentPageIndex);
        foreach (DeviceColorCapture capture in _deviceColorCaptures) capture.Add(use);
        foreach (DeviceColorUse existing in _deviceColors) {
            if (existing.Family == family && ReferenceEquals(existing.Owner, owner) && ReferenceEquals(existing.Resources, resources) &&
                (!_pageOutputIntents || existing.PageIndex == _currentPageIndex)) return;
        }
        _deviceColors.Add(use);
    }

    private PdfDictionary? ResolveResource(PdfDictionary? resources, string category, string name) =>
        ResolveDictionary(ResolveResourceObject(resources, category, name));

    private PdfObject? ResolveResourceObject(PdfDictionary? resources, string category, string name) {
        if (resources is null) return null;
        if (ResolveDictionary(resources.Items.TryGetValue(category, out PdfObject? group) ? group : null) is not PdfDictionary entries) return null;
        return entries.Items.TryGetValue(name, out PdfObject? value) ? Resolve(value) : null;
    }

    private PdfObject? ResolveColorSpaceName(string name, PdfDictionary? resources) {
        string normalized = name switch {
            "G" => "DeviceGray",
            "RGB" => "DeviceRGB",
            "CMYK" => "DeviceCMYK",
            "I" => "Indexed",
            _ => name
        };
        if (normalized is "DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "Pattern") return new PdfName(normalized);
        return ResolveResourceObject(resources, "ColorSpace", name) ?? new PdfName(normalized);
    }

    private int GetComponentCount(PdfObject? space) {
        space = Resolve(space);
        if (space is PdfName name) {
            return name.Name switch {
                "DeviceGray" or "G" or "CalGray" => 1,
                "DeviceCMYK" or "CMYK" => 4,
                _ => 3
            };
        }
        if (space is PdfArray array && array.Items.Count > 0 && Resolve(array.Items[0]) is PdfName family) {
            switch (family.Name) {
                case "Indexed":
                case "I":
                case "Separation":
                    return 1;
                case "ICCBased":
                    return array.Items.Count > 1 && ResolveDictionary(array.Items[1]) is PdfDictionary icc &&
                        Resolve(icc.Items.TryGetValue("N", out PdfObject? n) ? n : null) is PdfNumber count ? (int)count.Value : 3;
                case "DeviceN":
                    return array.Items.Count > 1 && Resolve(array.Items[1]) is PdfArray names ? names.Items.Count : 1;
                case "CalGray":
                    return 1;
                case "Lab":
                case "CalRGB":
                    return 3;
            }
        }
        return 3;
    }

    private bool CheckOperandLimits(IReadOnlyList<object> operands) {
        foreach (object operand in operands) {
            if (!CheckOperandLimit(operand)) return false;
        }
        return true;
    }

    private bool CheckOperandLimit(object operand) {
        switch (operand) {
            case double number:
                return !IsBeyondNumberLimit(number);
            case byte[] bytes:
                return bytes.Length <= MaximumStringBytes;
            case string name:
                return Encoding.UTF8.GetByteCount(name) <= MaximumNameBytes;
            case List<object> items:
                foreach (object item in items) {
                    if (!CheckOperandLimit(item)) return false;
                }
                return true;
            case double[] numbers:
                foreach (double item in numbers) {
                    if (IsBeyondNumberLimit(item)) return false;
                }
                return true;
            default:
                return true;
        }
    }

    private static bool IsBeyondNumberLimit(double number) {
        if (double.IsNaN(number) || double.IsInfinity(number)) return true;
        if (Math.Abs(number) > 3.403e38) return true;
        return number == Math.Floor(number) && (number > int.MaxValue || number < int.MinValue);
    }

    /// <summary>
    /// The distinct device colour uses one content stream paints, including those of nested forms. Keeping each use once
    /// bounds the record when forms draw the same nested form many times.
    /// </summary>
    private sealed class DeviceColorCapture {
        private readonly HashSet<(string Family, PdfObject? Owner, PdfDictionary? Resources)> _seen = new(new UseKeyComparer());

        internal List<DeviceColorUse> Uses { get; } = new();

        internal void Add(DeviceColorUse use) {
            if (_seen.Add((use.Family, use.Owner, use.Resources))) Uses.Add(use);
        }

        private sealed class UseKeyComparer : IEqualityComparer<(string Family, PdfObject? Owner, PdfDictionary? Resources)> {
            public bool Equals((string Family, PdfObject? Owner, PdfDictionary? Resources) x, (string Family, PdfObject? Owner, PdfDictionary? Resources) y) =>
                x.Family == y.Family && ReferenceEquals(x.Owner, y.Owner) && ReferenceEquals(x.Resources, y.Resources);

            public int GetHashCode((string Family, PdfObject? Owner, PdfDictionary? Resources) obj) =>
                (obj.Family.GetHashCode() * 31 + (obj.Owner is null ? 0 : System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj.Owner))) * 31 +
                (obj.Resources is null ? 0 : System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj.Resources));
        }
    }

    private sealed class ContentKeyComparer : IEqualityComparer<(PdfObject Content, PdfObject? Resources)> {
        public bool Equals((PdfObject Content, PdfObject? Resources) x, (PdfObject Content, PdfObject? Resources) y) =>
            ReferenceEquals(x.Content, y.Content) && ReferenceEquals(x.Resources, y.Resources);

        public int GetHashCode((PdfObject Content, PdfObject? Resources) obj) =>
            System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj.Content) * 31 +
            (obj.Resources is null ? 0 : System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj.Resources));
    }
}
