using System.Globalization;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    private const int InvisibleFlag = 1;
    private const int HiddenFlag = 2;
    private const int PrintFlag = 4;
    private const int NoViewFlag = 32;
    private const int ToggleNoViewFlag = 256;

    private static readonly HashSet<string> KnownAnnotationTypes = new(StringComparer.Ordinal) {
        "Text", "Link", "FreeText", "Line", "Square", "Circle", "Polygon", "PolyLine", "Highlight", "Underline", "Squiggly",
        "StrikeOut", "Stamp", "Caret", "Ink", "Popup", "FileAttachment", "Widget", "PrinterMark", "TrapNet", "Watermark", "Redact"
    };

    private static readonly HashSet<string> ForbiddenAnnotationTypes = new(StringComparer.Ordinal) {
        "3D", "Sound", "Screen", "Movie", "RichMedia"
    };

    /// <summary>
    /// PDF/A-1 allows the types PDF 1.4 defines except attachments, sound and movies. PDF/A-4 adds the PDF 2.0 Projection type and, outside PDF/A-4f, forbids FileAttachment annotations (ISO 19005-4, 6.3.1).
    /// </summary>
    private bool IsForbiddenAnnotationType(string subtype) {
        if (_part == 1) return !AnnotationTypesPart1.Contains(subtype);
        if (ForbiddenAnnotationTypes.Contains(subtype)) return true;
        if (_part == 4) {
            if (subtype == "Projection") return false;
            if (subtype == "FileAttachment") return !_attachmentsProfile;
        }
        return !KnownAnnotationTypes.Contains(subtype);
    }

    private void ProcessPages() {
        IReadOnlyList<PdfReadPage> pages = _document.Pages;
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            _cancellationToken.ThrowIfCancellationRequested();
            PdfDictionary page = pages[pageIndex].PageDictionary;
            string location = "page " + (pageIndex + 1).ToString(CultureInfo.InvariantCulture);
            RepairPageBoxes(page, location);
            ProcessAdditionalActions(page, location, "page", restrictTriggers: true);
            if (page.Items.ContainsKey("PresSteps") &&
                ChangeUnknownToPart1(PdfAConversionChangeKind.StructureUpdated, location, "Removed presentation steps (PresSteps), which PDF/A forbids.", page, OfficeConversionLossKind.Omission)) {
                page.Items.Remove("PresSteps");
            }
            if (Resolve(page.Items.TryGetValue("Annots", out PdfObject? annots) ? annots : null) is not PdfArray annotations) continue;
            var kept = new List<PdfObject>(annotations.Items.Count);
            bool removed = false;
            for (int index = 0; index < annotations.Items.Count; index++) {
                PdfObject item = annotations.Items[index];
                string annotationLocation = location + ", annotation " + (index + 1).ToString(CultureInfo.InvariantCulture);
                if (ResolveDictionary(item) is not PdfDictionary annotation) {
                    kept.Add(item);
                    continue;
                }
                if (ProcessAnnotation(annotation, annotationLocation)) {
                    kept.Add(item);
                } else {
                    removed = true;
                }
            }
            if (removed && !_verifyOnly) {
                annotations.Items.Clear();
                annotations.Items.AddRange(kept);
            }
        }
    }

    /// <summary>Fixes one annotation; returns <see langword="false"/> when it is removed.</summary>
    private bool ProcessAnnotation(PdfDictionary annotation, string location) {
        string subtype = GetName(annotation, "Subtype") ?? string.Empty;
        string described = location + " (" + (subtype.Length == 0 ? "untyped" : subtype) + ")";
        int flags = Resolve(annotation.Items.TryGetValue("F", out PdfObject? flagValue) ? flagValue : null) is PdfNumber number ? (int)number.Value : 0;
        bool hidden = (flags & (HiddenFlag | NoViewFlag)) != 0;

        if (IsForbiddenAnnotationType(subtype)) {
            if (hidden || !HasVisibleAppearance(annotation)) {
                return !Change(PdfAConversionChangeKind.AnnotationRemoved, described,
                    "Removed a " + (subtype.Length == 0 ? "untyped" : subtype) + " annotation, which PDF/A forbids; it draws nothing on the page.",
                    annotation, OfficeConversionLossKind.Omission);
            }
            AddViolation(PdfAConversionRefusalReason.ForbiddenAnnotation, described,
                "A " + (subtype.Length == 0 ? "untyped" : subtype) + " annotation draws on the page, and " + _options.Profile.DisplayName() +
                " forbids this annotation type" + (subtype == "FileAttachment" ? "; choose PDF/A-4f or PDF/A-3 to keep attachments." : "."), annotation);
            return true;
        }

        if (subtype == "Popup" && _part != 1) {
            if (annotation.Items.ContainsKey("F") && ((flags & PrintFlag) == 0 || (flags & (InvisibleFlag | HiddenFlag | NoViewFlag | ToggleNoViewFlag)) != 0) &&
                Change(PdfAConversionChangeKind.AnnotationFlagsUpdated, described, "Removed pop-up window flags that PDF/A does not allow; the pop-up still opens from its parent.", annotation)) {
                annotation.Items.Remove("F");
            }
        } else if (hidden && subtype != "Popup") {
            return !Change(PdfAConversionChangeKind.AnnotationRemoved, described,
                "Removed a hidden annotation. PDF/A forbids hidden annotations, and showing it would change the page.", annotation, OfficeConversionLossKind.Omission);
        } else {
            int fixedFlags = (flags | PrintFlag) & ~(InvisibleFlag | ToggleNoViewFlag | HiddenFlag | NoViewFlag);
            if ((!annotation.Items.ContainsKey("F") || fixedFlags != flags) &&
                Change(PdfAConversionChangeKind.AnnotationFlagsUpdated, described,
                    (flags & PrintFlag) == 0 ? "Set the Print flag, as PDF/A requires; the annotation now prints as it displays." : "Cleared annotation flags PDF/A forbids.",
                    annotation)) {
                annotation.Items["F"] = new PdfNumber(fixedFlags);
            }
        }

        if (_part == 1) CheckAnnotationOpacity(annotation, described);
        ProcessAdditionalActions(annotation, described, subtype == "Widget" ? "widget" : "annotation", restrictTriggers: subtype != "Widget");
        if (subtype == "Widget" && annotation.Items.ContainsKey("A")) {
            if (Change(PdfAConversionChangeKind.ActionRemoved, described,
                    "Removed the widget's activation action (A), which PDF/A forbids on form fields.", annotation, OfficeConversionLossKind.Omission)) {
                annotation.Items.Remove("A");
            }
        } else if (annotation.Items.TryGetValue("A", out PdfObject? action)) {
            PdfObject? keptAction = SanitizeAction(action, described, 0);
            if (keptAction is null) annotation.Items.Remove("A");
            else annotation.Items["A"] = keptAction;
        }

        ProcessAppearance(annotation, subtype, described);
        return true;
    }

    private void ProcessAppearance(PdfDictionary annotation, string subtype, string location) {
        PdfDictionary? appearances = ResolveDictionary(annotation.Items.TryGetValue("AP", out PdfObject? ap) ? ap : null);
        bool exempt = subtype is "Popup" or "Link" || (_part == 4 && subtype == "Projection") || HasZeroAreaRect(annotation, bothSides: true);
        bool regenerate = subtype == "Widget" && _needAppearances && PdfFormFiller.IsVariableTextWidget(_objects, annotation, _document.ReadOptions.Limits.MaxFormFieldDepth);
        if (appearances is null && !exempt && HasZeroAreaRect(annotation)) {
            // Viewers draw a line or an icon even in a rectangle without area, which no appearance stream can do.
            if (subtype is not ("Widget" or "Square" or "Circle" or "Highlight")) {
                AddViolation(PdfAConversionRefusalReason.AnnotationAppearanceMissing, location,
                    "The annotation has no appearance stream, and its rectangle has no area to draw one in. PDF/A requires one.", annotation);
                return;
            }
            if (Change(PdfAConversionChangeKind.AnnotationAppearanceUpdated, location,
                    "Stored an empty appearance for an annotation without area, which draws nothing; PDF/A requires an appearance stream.", annotation)) {
                var form = new PdfDictionary();
                form.Items["Type"] = new PdfName("XObject");
                form.Items["Subtype"] = new PdfName("Form");
                form.Items["BBox"] = NumberArray(0D, 0D, 1D, 1D);
                appearances = new PdfDictionary();
                appearances.Items["N"] = AddObject(new PdfStream(form, Array.Empty<byte>()));
                annotation.Items["AP"] = appearances;
            }
        } else if ((appearances is null && !exempt) || regenerate) {
            if (TrySynthesizeAppearance(annotation, subtype, out PdfObject? synthesized, out string undrawnText)) {
                if (Change(PdfAConversionChangeKind.AnnotationAppearanceUpdated, location,
                        regenerate
                            ? "Stored the field appearance viewers generate from its value, because NeedAppearances asked them to regenerate it."
                            : "Stored the appearance viewers draw for this annotation, which had none; PDF/A requires an appearance stream." + undrawnText,
                        annotation, undrawnText.Length == 0 ? OfficeConversionLossKind.None : OfficeConversionLossKind.Omission)) {
                    var dictionary = new PdfDictionary();
                    dictionary.Items["N"] = synthesized!;
                    annotation.Items["AP"] = dictionary;
                    appearances = dictionary;
                }
            } else if (appearances is null) {
                AddViolation(PdfAConversionRefusalReason.AnnotationAppearanceMissing, location,
                    "The annotation has no appearance stream, and none can be built from its properties. PDF/A requires one.", annotation);
                return;
            }
        }
        if (appearances is null) return;
        if ((appearances.Items.ContainsKey("D") || appearances.Items.ContainsKey("R")) &&
            Change(PdfAConversionChangeKind.AnnotationAppearanceUpdated, location,
                "Removed the rollover and down appearances, which PDF/A forbids; the normal appearance is kept.", annotation)) {
            appearances.Items.Remove("D");
            appearances.Items.Remove("R");
        }
        PdfObject? normal = Resolve(appearances.Items.TryGetValue("N", out PdfObject? n) ? n : null);
        if (normal is null) {
            if (!exempt) {
                AddViolation(PdfAConversionRefusalReason.AnnotationAppearanceMissing, location, "The annotation appearance has no normal (N) appearance.", annotation);
            } else if (Change(PdfAConversionChangeKind.AnnotationAppearanceUpdated, location, "Removed an appearance dictionary without the normal appearance PDF/A requires in it.", annotation)) {
                annotation.Items.Remove("AP");
            }
            return;
        }
        string? selected = GetName(annotation, "AS");
        if (subtype == "Widget" && GetInheritedFieldType(annotation) == "Btn") {
            if (normal is PdfStream) {
                if (Change(PdfAConversionChangeKind.AnnotationAppearanceUpdated, location,
                        "Stored the button's appearance as the appearance of its current state, because PDF/A requires buttons to have a state dictionary.", annotation)) {
                    selected ??= "Off";
                    var buttonStates = new PdfDictionary();
                    buttonStates.Items[selected] = n!;
                    SetNormalAppearance(annotation, appearances, buttonStates);
                    annotation.Items["AS"] = new PdfName(selected);
                }
            } else if (normal is not PdfDictionary buttonAppearances || !buttonAppearances.Items.Values.Any(state => Resolve(state) is PdfStream)) {
                AddViolation(PdfAConversionRefusalReason.AnnotationAppearanceMissing, location,
                    "The button's normal appearance has no appearance stream for any state; PDF/A requires one.", annotation);
            }
            return;
        }
        if (normal is not PdfDictionary states) return;
        if (selected is not null && states.Items.TryGetValue(selected, out PdfObject? selectedAppearance) && Resolve(selectedAppearance) is PdfStream) {
            if (Change(PdfAConversionChangeKind.AnnotationAppearanceUpdated, location,
                    "Replaced the appearance state dictionary with the selected state's appearance, as PDF/A requires for this annotation type.", annotation)) {
                SetNormalAppearance(annotation, appearances, selectedAppearance);
                annotation.Items.Remove("AS");
            }
            return;
        }
        AddViolation(PdfAConversionRefusalReason.AnnotationAppearanceMissing, location,
            "The annotation's normal appearance is a state dictionary with no selected state; PDF/A requires a single appearance stream.", annotation);
    }

    /// <summary>Annotations may share one appearance dictionary, so the state of this one goes into its own copy.</summary>
    private static void SetNormalAppearance(PdfDictionary annotation, PdfDictionary appearances, PdfObject normal) {
        var copy = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> entry in appearances.Items) copy.Items[entry.Key] = entry.Value;
        copy.Items["N"] = normal;
        annotation.Items["AP"] = copy;
    }

    /// <summary>Builds the appearance the renderer and viewers draw for an annotation without one.</summary>
    private bool TrySynthesizeAppearance(PdfDictionary annotation, string subtype, out PdfObject? normal, out string undrawnText) {
        normal = null;
        undrawnText = string.Empty;
        var undrawn = new List<PdfTextEncodingDiagnostic>();
        PdfStream stream;
        if (subtype == "Widget") {
            PdfReadLimits limits = _document.ReadOptions.Limits;
            if (!PdfFormFiller.TryCreateTransientWidgetAppearance(_objects, annotation, _acroForm, out stream,
                    limits.MaxDecodedStreamBytes, limits.MaxDecodedTextCharacters, limits.MaxFormFieldDepth, _cancellationToken)) return false;
            if (GetInheritedFieldType(annotation) == "Btn") {
                string state = GetName(annotation, "AS") ?? GetInheritedValueName(annotation) ?? "Off";
                if (!_verifyOnly && GetName(annotation, "AS") is null) annotation.Items["AS"] = new PdfName(state);
                var states = new PdfDictionary();
                states.Items[state] = _verifyOnly ? stream : AddObject(stream);
                normal = states;
                return true;
            }
        } else if (!PdfAnnotationFlattener.TryCreateSyntheticAppearanceStream(_objects, annotation, out stream, undrawn, _verifyOnly ? null : AddObject)) {
            return false;
        }
        if (undrawn.Count > 0) {
            undrawnText = " No installed font can show " + string.Join(", ", undrawn.Select(static diagnostic => diagnostic.CodePoint)) + ", so the appearance leaves them out.";
        }
        normal = _verifyOnly ? stream : AddObject(stream);
        return true;
    }

    private string? GetInheritedValueName(PdfDictionary field) {
        PdfDictionary? current = field;
        for (int depth = 0; current is not null && depth < 64; depth++) {
            if (current.Items.TryGetValue("V", out PdfObject? value)) return NameOf(Resolve(value));
            current = ResolveDictionary(current.Items.TryGetValue("Parent", out PdfObject? parent) ? parent : null);
        }
        return null;
    }

    private string? GetInheritedFieldType(PdfDictionary field) {
        PdfDictionary? current = field;
        for (int depth = 0; current is not null && depth < 64; depth++) {
            string? type = GetName(current, "FT");
            if (type is not null) return type;
            current = ResolveDictionary(current.Items.TryGetValue("Parent", out PdfObject? parent) ? parent : null);
        }
        return null;
    }

    private bool HasZeroAreaRect(PdfDictionary annotation, bool bothSides = false) {
        if (Resolve(annotation.Items.TryGetValue("Rect", out PdfObject? rect) ? rect : null) is not PdfArray array || array.Items.Count < 4) return false;
        double[] values = array.Items.Take(4).Select(item => Resolve(item) is PdfNumber value ? value.Value : 0D).ToArray();
        bool noWidth = Math.Abs(values[2] - values[0]) < 1e-9;
        bool noHeight = Math.Abs(values[3] - values[1]) < 1e-9;
        return bothSides ? noWidth && noHeight : noWidth || noHeight;
    }

    private bool HasVisibleAppearance(PdfDictionary annotation) {
        if (HasZeroAreaRect(annotation)) return false;
        if (ResolveDictionary(annotation.Items.TryGetValue("AP", out PdfObject? ap) ? ap : null) is not PdfDictionary appearances) return false;
        PdfObject? normal = Resolve(appearances.Items.TryGetValue("N", out PdfObject? n) ? n : null);
        if (normal is PdfStream stream) return HasPaintingContent(stream);
        if (normal is PdfDictionary states) {
            foreach (PdfObject state in states.Items.Values) {
                if (Resolve(state) is PdfStream stateStream && HasPaintingContent(stateStream)) return true;
            }
        }
        return false;
    }

    private bool HasPaintingContent(PdfStream stream) {
        if (!StreamDecoder.TryDecode(stream, _document.ReadOptions.Limits.MaxDecodedStreamBytes, out byte[] data, _objects)) return true;
        foreach (byte value in data) {
            if (value is not ((byte)' ' or (byte)'\n' or (byte)'\r' or (byte)'\t' or (byte)'\f' or 0)) return true;
        }
        return false;
    }
}
