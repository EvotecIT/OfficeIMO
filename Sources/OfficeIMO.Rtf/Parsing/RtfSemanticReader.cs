using OfficeIMO.Rtf.Diagnostics;
using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    public static RtfDocument Read(RtfSyntaxTree tree, RtfLoadOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(tree);
        options ??= new RtfLoadOptions();
        if (options.DeferBinaryPayloads && tree.Root.Children.OfType<RtfControlWord>().Any(control => control.Name == "fromhtml")
            && HasBinaryDestinations(tree.Root, cancellationToken))
            throw new NotSupportedException("Deferred RTF binary payloads do not support fromhtml sources with pict or objdata destinations; the ordinary profile preserves their HTML baseline eagerly.");

        var diagnostics = new List<RtfDiagnostic>(tree.Diagnostics);
        var binder = new Binder(options, diagnostics, cancellationToken);
        RtfDocument document = binder.Bind(tree.Root);
        document.RecordReadNormalizationDiagnostics(diagnostics);
        return document.AttachSource(tree, diagnostics.AsReadOnly());
    }

    private static bool HasBinaryDestinations(RtfGroup root, CancellationToken token) {
        var pending = new Stack<RtfGroup>(); pending.Push(root);
        while (pending.Count > 0) {
            token.ThrowIfCancellationRequested();
            RtfGroup group = pending.Pop();
            if (group.Destination == "pict" || group.Destination == "objdata") return true;
            foreach (RtfGroup child in group.Children.OfType<RtfGroup>()) pending.Push(child);
        }
        return false;
    }

    private sealed partial class Binder {
        private readonly RtfLoadOptions _options;
        private readonly List<RtfDiagnostic> _diagnostics;
        private readonly RtfReadLimitGuard _limits;
        private RtfDocument _document = null!;
        private RtfParagraph _currentParagraph = null!;
        private RtfTable? _currentTable;
        private RtfTableRow? _currentRow;
        private RtfHeaderFooter? _currentHeaderFooter;
        private RtfNote? _currentNote;
        private RtfShape? _currentShape;
        private string? _annotationId;
        private string? _annotationAuthor;
        private bool _readShapePicture;
        private RtfSection? _currentSection;
        private int _currentCellIndex;
        private int _currentCellDefinitionIndex;
        private bool _currentParagraphIsInTable;
        private PendingTableCellProperties _pendingCellProperties = new PendingTableCellProperties();
        private RtfTableRowBorderSide? _currentRowBorderSide;
        private RowBoxMeasurements _currentRowPadding = new RowBoxMeasurements();
        private RowBoxMeasurements _currentRowSpacing = new RowBoxMeasurements();
        private int _inlineCaptureDepth;
        private bool _hasSemanticSections;
        private CharacterState? _finalParagraphState;
        private bool _hasStandaloneBlockParagraph;
        private int? _currentSectionColumnNumber;
        private Dictionary<int, RtfFont> _fontsById = null!;
        private readonly List<NestedTableContext> _nestedTableContexts = new List<NestedTableContext>();
        private readonly HashSet<int> _nestedTableBoundaryLevels = new HashSet<int>();

        public Binder(RtfLoadOptions options, List<RtfDiagnostic> diagnostics, CancellationToken cancellationToken) {
            _options = options;
            _diagnostics = diagnostics;
            _limits = new RtfReadLimitGuard(options, cancellationToken);
        }

        public RtfDocument Bind(RtfGroup root) {
            root = NormalizeExplicitFirstColor(root);
            _document = RtfDocument.Create();
            RtfControlWord? ansiCodePageControl = FindAnsiCodePageControl(root);
            RtfDocumentCharacterSet? characterSet = FindDocumentCharacterSet(root);
            int ansiCodePage = ansiCodePageControl?.Parameter ?? RtfAnsiCodePage.GetDefaultCodePage(characterSet);
            RtfControlWord? unicodeSkipCountControl = FindUnicodeSkipCountControl(root);
            int unicodeSkipCount = unicodeSkipCountControl?.Parameter ?? 1;
            if (_options.WarnOnUnsupportedCodePages && !RtfAnsiCodePage.IsSupported(ansiCodePage)) {
                _diagnostics.Add(new RtfDiagnostic(OfficeDiagnosticSeverity.Warning, "RTF103", $"ANSI code page '{ansiCodePage}' is not supported yet; Windows-1252 fallback decoding was used for semantic text.", ansiCodePageControl?.Position ?? root.Position));
            }

            _document.ReplaceFonts(ReadFontTable(root, ansiCodePage, unicodeSkipCount));
            _fontsById = new Dictionary<int, RtfFont>();
            foreach (RtfFont font in _document.Fonts) {
                if (!_fontsById.ContainsKey(font.Id)) _fontsById.Add(font.Id, font);
            }
            _document.ReplaceColors(ReadColorTable(root));
            _document.ReplaceStyles(ReadStylesheet(root, ansiCodePage, unicodeSkipCount));
            _document.ReplaceListDefinitions(ReadListDefinitions(root, ansiCodePage, unicodeSkipCount));
            _document.ReplaceListOverrides(ReadListOverrides(root, ansiCodePage, unicodeSkipCount));
            ReadListPictures(root, ansiCodePage);
            _document.ReplaceRevisionAuthors(ReadRevisionAuthors(root, ansiCodePage, unicodeSkipCount));
            _document.RevisionRootSaveId = ReadRevisionRootSaveId(root);
            _document.ReplaceRevisionSaveIds(ReadRevisionSaveIds(root));
            if (_options.ReadFileReferences) {
                _document.ReplaceFileReferences(ReadFileReferences(root, ansiCodePage, unicodeSkipCount));
            } else if (root.Children.OfType<RtfGroup>().Any(group => group.Destination == "filetbl")) {
                _diagnostics.Add(new RtfDiagnostic(OfficeDiagnosticSeverity.Warning, "RTF106", "File-table references were blocked by the configured read policy.", root.Position));
            }
            _document.ReplaceXmlNamespaces(ReadXmlNamespaces(root, ansiCodePage, unicodeSkipCount));
            ReadPageSetup(root, _document.PageSetup);
            ReadNoteSettings(root, _document.NoteSettings);
            ReadDocumentSettings(root, _document.Settings);
            ReadInfo(root, _document.Properties, ansiCodePage, unicodeSkipCount);
            _document.ReplaceUserProperties(ReadUserProperties(root, ansiCodePage, unicodeSkipCount));
            _document.ReplaceDocumentVariables(ReadDocumentVariables(root, ansiCodePage, unicodeSkipCount));
            RtfHtmlEncapsulation? htmlEncapsulation = ReadHtmlEncapsulation(root, ansiCodePage, unicodeSkipCount: 1);
            _currentParagraph = new RtfParagraph();
            _currentSection = new RtfSection();

            bool hasExplicitAnsiCodePage = ansiCodePageControl != null;
            WalkGroup(root, CreateInitialState(ansiCodePage, hasExplicitAnsiCodePage, unicodeSkipCount: 1), depth: 0, allowDestinationSkip: true);
            FlushParagraphIfNeeded(force: _document.Blocks.Count == 0,
                _finalParagraphState ?? CreateInitialState(ansiCodePage, hasExplicitAnsiCodePage, unicodeSkipCount));
            CompleteOpenSection();
            RecordUnboundSource(root);
            _document.HtmlEncapsulation = htmlEncapsulation;
            return _document;
        }

        private CharacterState CreateInitialState(int ansiCodePage, bool hasExplicitAnsiCodePage, int unicodeSkipCount) {
            int effectiveCodePage = ResolveFontCodePage(_document.Settings.DefaultFontId, ansiCodePage);
            return new CharacterState {
                AnsiCodePage = effectiveCodePage,
                DocumentAnsiCodePage = ansiCodePage,
                HasExplicitAnsiCodePage = hasExplicitAnsiCodePage,
                UnicodeSkipCount = unicodeSkipCount,
                DefaultLanguageId = _document.Settings.DefaultLanguageId,
                LanguageId = _document.Settings.DefaultLanguageId
            };
        }

        private int ResolveFontCodePage(int? fontId, int fallbackCodePage) {
            if (!fontId.HasValue) return fallbackCodePage;
            if (!_fontsById.TryGetValue(fontId.Value, out RtfFont? font)) return fallbackCodePage;
            if (font.CodePage.HasValue) return font.CodePage.Value;
            return RtfAnsiCodePage.GetCodePageForCharset(font.Charset) ?? fallbackCodePage;
        }

        private void WalkGroup(RtfGroup group, CharacterState state, int depth, bool allowDestinationSkip) {
            _limits.CheckCancellation();
            if (depth > _options.Limits.MaxDepth) {
                _diagnostics.Add(new RtfDiagnostic(OfficeDiagnosticSeverity.Error, "RTF100", "Maximum RTF group depth was exceeded.", group.Position));
                return;
            }

            string? destination = group.Destination;
            RtfBookmarkMarkerKind? bookmarkMarkerKind = TryGetBookmarkMarkerKind(destination);
            if (bookmarkMarkerKind.HasValue) {
                ReadBookmarkMarker(group, bookmarkMarkerKind.Value, state);
                return;
            }

            RtfNoteKind? noteKind = TryGetNoteKind(destination);
            if (noteKind.HasValue) {
                ReadNote(group, noteKind.Value, state, depth);
                return;
            }

            RtfHeaderFooterKind? headerFooterKind = TryGetHeaderFooterKind(destination);
            if (headerFooterKind.HasValue) {
                ReadHeaderFooter(group, headerFooterKind.Value, state, depth);
                return;
            }

            if (destination == "pict") {
                RtfImage? image = ReadPicture(group, state);
                if (image != null) {
                    AddImage(image);
                }

                return;
            }

            if (destination == "object") {
                if (!_options.ReadEmbeddedObjects) {
                    _diagnostics.Add(new RtfDiagnostic(OfficeDiagnosticSeverity.Warning, "RTF105", "Embedded object was blocked by the configured read policy.", group.Position));
                    // What the document shows in place of the object is ordinary content.
                    foreach (RtfGroup shown in group.Children.OfType<RtfGroup>().Where(static child => child.Destination == "result"))
                        WalkGroup(shown, state.Clone(), depth + 1, allowDestinationSkip: false);
                    return;
                }

                RtfObject? rtfObject = ReadObject(group, state, depth);
                if (rtfObject != null) {
                    _currentParagraph.AddObject(rtfObject);
                }

                return;
            }

            if (destination == "shp") {
                RtfShape? shape = ReadShape(group, state, depth);
                if (shape != null) {
                    AddShape(shape);
                }

                return;
            }

            if (destination == "shpinst") {
                ReadDetachedShape(group, state, depth);
                return;
            }

            if (destination == "shpgrp") {
                ReadShapeGroup(group, state, depth);
                return;
            }

            if (destination == "do" && TryReadDrawingObject(group, state, depth)) return;

            if (destination is "mmath" or "moMathPara" or "moMath" && TryAppendMath(group, state)) return;

            if (destination == "shppict") {
                RtfImage? image = group.Children.OfType<RtfGroup>().FirstOrDefault(static child => child.Destination == "pict") is { } picture ? ReadPicture(picture, state) : null;
                if (image != null) AddImage(image);
                _readShapePicture = image != null;
                return;
            }

            // The same picture again, for programs that cannot read the one before it.
            if (destination == "nonshppict" && _readShapePicture) {
                _readShapePicture = false;
                return;
            }

            // The author of a comment stands before the comment itself.
            if (destination == "atnid") _annotationId = CollectPlainText(group, state.AnsiCodePage, state.UnicodeSkipCount);
            else if (destination == "atnauthor") _annotationAuthor = CollectPlainText(group, state.AnsiCodePage, state.UnicodeSkipCount);

            if (destination == "field") {
                if (TryAppendField(group, state, depth)) {
                    return;
                }
            }

            if (destination == "nesttableprops") {
                ReadNestedTableProperties(group, state);
                return;
            }

            if (destination == "officeimonestedtableboundary") {
                ReadNestedTableBoundary(group);
                return;
            }

            if (allowDestinationSkip && destination == "listtext") {
                ReadListText(group, state, depth);
                return;
            }

            if (destination == "upr") {
                RtfGroup? unicodeAlternative = FindUnicodeAlternative(group);
                if (unicodeAlternative != null) {
                    WalkGroup(unicodeAlternative, state.Clone(), depth + 1, allowDestinationSkip: false);
                    return;
                }
            }

            // A character style marked as ignorable formats the text of its group and holds no data of its own.
            bool isIgnorableDestination = destination != "cs" && RtfDestinationRegistry.IsIgnorableDestinationGroup(group);
            if (allowDestinationSkip && (RtfDestinationRegistry.ShouldSkipSemanticBinding(destination) || isIgnorableDestination)) {
                if (RtfDestinationRegistry.IsUnsupportedSemanticDestination(destination) ||
                    (isIgnorableDestination && !RtfDestinationRegistry.IsKnown(destination))) {
                    RecordUnboundDestination(group);
                }

                return;
            }

            var childState = state.Clone();
            foreach (RtfNode node in group.Children) {
                _limits.CheckCancellation();
                switch (node) {
                    case RtfGroup childGroup:
                        childState.SkipCharacters = 0;
                        if (childGroup.Destination == "pn") {
                            ReadLegacyNumbering(childGroup, childState);
                        } else if (childGroup.Destination == "listtext") {
                            ReadListText(childGroup, childState, depth + 1);
                        } else {
                            WalkGroup(childGroup, childState.Clone(), depth + 1, allowDestinationSkip: true);
                        }
                        break;
                    case RtfText text:
                        AppendAnsiText(text.Text, childState);
                        break;
                    case RtfControlWord control:
                        ApplyControlWord(control, childState);
                        break;
                    case RtfControlSymbol symbol:
                        ApplyControlSymbol(symbol, childState);
                        break;
                    case RtfBinary:
                        RtfTextDecoder.ConsumeFallback(childState);
                        break;
                }
            }
            childState.SkipCharacters = 0;
            AppendText(RtfTextDecoder.Flush(childState), childState);
            if (depth == 0) _finalParagraphState = childState;
        }

        private void RecordUnboundDestination(RtfGroup group) {
            _unboundDestinations.Add(group);
            if (_options.WarnOnUnsupportedDestinations)
                _diagnostics.Add(new RtfDiagnostic(OfficeDiagnosticSeverity.Warning, "RTF101", $"Destination '{group.Destination}' is preserved in syntax but not bound semantically yet.", group.Position));
        }

        private static RtfGroup? FindUnicodeAlternative(RtfGroup group) => group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == "ud");

        private void ApplyControlSymbol(RtfControlSymbol symbol, CharacterState state) {
            if (symbol.Symbol != '\'' && RtfTextDecoder.ConsumeFallback(state)) return;
            if (symbol.IsParagraphBreak) {
                FlushParagraphIfNeeded(force: true, state);
                return;
            }
            switch (symbol.Symbol) {
                case '\\':
                case '{':
                case '}':
                    // The fallback was consumed above, so DecodeEscapedSymbol sees no characters left to skip.
                    AppendText(RtfTextDecoder.DecodeEscapedSymbol(symbol.Symbol, state), state);
                    return;
                case '~':
                    AppendText(RtfTextDecoder.Flush(state) + "\u00A0", state);
                    return;
                case '_':
                    AppendText(RtfTextDecoder.Flush(state) + "\u2011", state);
                    return;
                case '-':
                    AppendText(RtfTextDecoder.Flush(state) + "\u00AD", state);
                    return;
                case '\'':
                    if (symbol.Parameter.HasValue) {
                        AppendAnsiByte(symbol.Parameter.Value, state);
                    }
                    return;
            }
        }

        private static string GetSpecialCharacterText(string controlName) {
            switch (controlName) {
                case "emdash":
                    return "\u2014";
                case "endash":
                    return "\u2013";
                case "emspace":
                    return "\u2003";
                case "enspace":
                    return "\u2002";
                case "qmspace":
                    return "\u2005";
                case "bullet":
                    return "\u2022";
                case "lquote":
                    return "\u2018";
                case "rquote":
                    return "\u2019";
                case "ldblquote":
                    return "\u201C";
                case "rdblquote":
                    return "\u201D";
                case "ltrmark":
                    return "\u200E";
                case "rtlmark":
                    return "\u200F";
                case "zwj":
                    return "\u200D";
                case "zwnj":
                    return "\u200C";
                default:
                    return string.Empty;
            }
        }

        private void AppendText(string text, CharacterState state) {
            string kept = WithoutControlCharacters(text);
            if (kept.Length != text.Length) _document.RecordRemovedControlCharacters();
            text = kept;
            if (string.IsNullOrEmpty(text)) return;

            _readShapePicture = false;
            InspectScripts(text, state);
            ApplyParagraphState(_currentParagraph, state);
            var run = new RtfRun(text) {
                UseDefaultCharacterFormatting = state.UseDefaultCharacterFormatting,
                DirectBold = state.DirectBold,
                DirectItalic = state.DirectItalic,
                DirectUnderlineStyle = state.DirectUnderlineStyle,
                Strikethrough = state.Strikethrough,
                DoubleStrikethrough = state.DoubleStrikethrough,
                DirectHidden = state.DirectHidden,
                Outline = state.Outline,
                Shadow = state.Shadow,
                Emboss = state.Emboss,
                Imprint = state.Imprint,
                CapsStyle = state.CapsStyle,
                VerticalPosition = state.VerticalPosition,
                FontSizePoints = state.FontSize,
                FontId = state.FontId,
                ForegroundColorIndex = state.ForegroundColorIndex,
                HighlightColorIndex = state.HighlightColorIndex,
                CharacterBackgroundColorIndex = state.CharacterBackgroundColorIndex,
                CharacterShadingForegroundColorIndex = state.CharacterShadingForegroundColorIndex,
                CharacterShadingPatternPercent = state.CharacterShadingPatternPercent,
                CharacterShadingPattern = state.CharacterShadingPattern,
                UnderlineColorIndex = state.UnderlineColorIndex,
                CharacterSpacingTwips = state.CharacterSpacingTwips,
                CharacterScalePercent = state.CharacterScalePercent,
                KerningHalfPoints = state.KerningHalfPoints,
                CharacterOffsetHalfPoints = state.CharacterOffsetHalfPoints,
                StyleId = state.CharacterStyleId,
                Direction = state.Direction,
                RevisionKind = state.RevisionKind,
                RevisionAuthorIndex = state.RevisionAuthorIndex,
                RevisionTimestampValue = state.RevisionTimestampValue,
                CharacterRevisionSaveId = state.CharacterRevisionSaveId,
                InsertionRevisionSaveId = state.InsertionRevisionSaveId,
                DeletionRevisionSaveId = state.DeletionRevisionSaveId,
                LanguageId = state.LanguageId
            };
            run.CharacterBorder.CopyFrom(state.CharacterBorder);
            _currentParagraph.AddRun(run);
        }

        private void AppendAnsiText(string text, CharacterState state) {
            AppendText(RtfTextDecoder.DecodeAnsiText(text, state), state);
        }

        private void AppendAnsiByte(int value, CharacterState state) {
            AppendText(RtfTextDecoder.DecodeAnsiByte(value, state), state);
        }

        private void AppendGeneratedText(RtfGeneratedTextKind kind, CharacterState state) {
            ApplyParagraphState(_currentParagraph, state);
            _currentParagraph.AddGeneratedText(kind);
        }

        private static void ApplyParagraphState(RtfParagraph paragraph, CharacterState state) {
            paragraph.UseParsedParagraphDefaults = true;
            paragraph.DirectAlignment = state.DirectAlignment;
            paragraph.Direction = state.ParagraphDirection;
            paragraph.StyleId = state.ParagraphStyleId;
            paragraph.ListId = state.ListId;
            paragraph.ListDefinitionId = state.ListDefinitionId;
            paragraph.ListLevel = state.ListLevel;
            paragraph.ListKind = state.ListKind;
            paragraph.LegacyNumbering.CopyFrom(state.LegacyNumbering);
            paragraph.SetParsedListText(state.ListText);
            paragraph.LeftIndentTwips = state.LeftIndentTwips;
            paragraph.RightIndentTwips = state.RightIndentTwips;
            paragraph.FirstLineIndentTwips = state.FirstLineIndentTwips;
            paragraph.SpaceBeforeTwips = state.SpaceBeforeTwips;
            paragraph.SpaceAfterTwips = state.SpaceAfterTwips;
            paragraph.SpacingBeforeAuto = state.SpacingBeforeAuto;
            paragraph.SpacingAfterAuto = state.SpacingAfterAuto;
            paragraph.LineSpacingTwips = state.LineSpacingTwips;
            paragraph.LineSpacingMultiple = state.LineSpacingMultiple;
            paragraph.BackgroundColorIndex = state.BackgroundColorIndex;
            paragraph.ShadingForegroundColorIndex = state.ShadingForegroundColorIndex;
            paragraph.ShadingPatternPercent = state.ShadingPatternPercent;
            paragraph.ShadingPattern = state.ShadingPattern;
            CopyParagraphBorder(state.TopBorder, paragraph.TopBorder);
            CopyParagraphBorder(state.LeftBorder, paragraph.LeftBorder);
            CopyParagraphBorder(state.BottomBorder, paragraph.BottomBorder);
            CopyParagraphBorder(state.RightBorder, paragraph.RightBorder);
            CopyParagraphBorder(state.BetweenBorder, paragraph.BetweenBorder);
            paragraph.DirectPageBreakBefore = state.DirectPageBreakBefore;
            paragraph.DirectKeepWithNext = state.DirectKeepWithNext;
            paragraph.DirectKeepLinesTogether = state.DirectKeepLinesTogether;
            paragraph.DirectSuppressLineNumbers = state.DirectSuppressLineNumbers;
            paragraph.AutoHyphenation = state.AutoHyphenation;
            paragraph.ContextualSpacing = state.ContextualSpacing;
            paragraph.AdjustRightIndent = state.AdjustRightIndent;
            paragraph.SnapToLineGrid = state.SnapToLineGrid;
            paragraph.WidowControl = state.WidowControl;
            paragraph.OutlineLevel = state.OutlineLevel;
            paragraph.RevisionSaveId = state.ParagraphRevisionSaveId;
            paragraph.Frame.CopyFrom(state.Frame);
            paragraph.ReplaceTabStops(state.TabStops);
        }

        private static void CopyParagraphBorder(RtfParagraphBorder source, RtfParagraphBorder destination) {
            destination.DirectStyle = source.DirectStyle;
            destination.Width = source.Width;
            destination.Space = source.Space;
            destination.ColorIndex = source.ColorIndex;
        }

        private void FlushParagraphIfNeeded(bool force, CharacterState state) {
            if (_inlineCaptureDepth > 0) return;
            if (_currentNote == null && _currentHeaderFooter == null && _currentShape == null &&
                _currentRow == null && _nestedTableContexts.Count == 0 && _hasStandaloneBlockParagraph) {
                _hasStandaloneBlockParagraph = false;
                // A standalone picture or shape already represents the paragraph's content.
                if (_currentParagraph.Inlines.Count == 0) return;
            }
            if (!force && _currentParagraph.Inlines.Count == 0) return;
            ApplyParagraphState(_currentParagraph, state);
            state.PendingLegacyNumberingAfterReset.Clear();
            state.HasPendingLegacyNumberingAfterReset = false;
            state.ListText = null;
            state.PendingListTextAfterReset = null;
            if (_currentNote != null) {
                if (force || _currentParagraph.Inlines.Count > 0) {
                    CountSemanticBlock();
                    _currentNote.AddParsedParagraph(_currentParagraph);
                }

                _currentParagraph = new RtfParagraph();
                _currentParagraphIsInTable = false;
                return;
            }

            if (_currentHeaderFooter != null) {
                if (force || _currentParagraph.Inlines.Count > 0) {
                    CountSemanticBlock();
                    _currentHeaderFooter.AddParsedParagraph(_currentParagraph);
                }

                _currentParagraph = new RtfParagraph();
                _currentParagraphIsInTable = false;
                return;
            }

            if (_currentShape != null) {
                if (force || _currentParagraph.Inlines.Count > 0) {
                    CountSemanticBlock();
                    _currentShape.AddParsedTextBoxParagraph(_currentParagraph);
                }

                _currentParagraph = new RtfParagraph();
                _currentParagraphIsInTable = false;
                return;
            }

            if (_nestedTableContexts.Count > 0) {
                if (force || _currentParagraph.Inlines.Count > 0) {
                    CountSemanticBlock();
                    _nestedTableContexts[_nestedTableContexts.Count - 1].CurrentCellBlocks.Add(_currentParagraph);
                }

                _currentParagraph = new RtfParagraph();
                _currentParagraphIsInTable = true;
                return;
            }

            if (_currentParagraphIsInTable || _currentRow != null) {
                AddParagraphToCurrentCell(_currentParagraph);
                _currentParagraph = new RtfParagraph();
                _currentParagraphIsInTable = false;
                return;
            }

            if (force || _currentParagraph.Inlines.Count > 0) {
                AddDocumentBlock(_currentParagraph);
            }

            _currentParagraph = new RtfParagraph();
        }

        private void AppendUnicodeValue(int value, CharacterState state) {
            AppendText(RtfTextDecoder.DecodeUnicode(value, state), state);
        }

        private RtfImage? ReadPicture(RtfGroup group, CharacterState characters) {
            _limits.BeginImage(group.Position);
            OfficeImageFormat format = OfficeImageFormat.Unknown;
            int? sourceWidth = null;
            int? sourceHeight = null;
            int? desiredWidth = null;
            int? desiredHeight = null;
            int? scaleX = null, scaleY = null, cropLeft = null, cropTop = null, cropRight = null, cropBottom = null;
            string? description = null;
            List<byte>? data = _options.DeferBinaryPayloads ? null : new List<byte>();
            long imageBytes = 0;

            foreach (RtfNode node in group.Children) {
                _limits.CheckCancellation();
                if (node is RtfControlWord control) {
                    switch (control.Name) {
                        case "pngblip":
                            format = OfficeImageFormat.Png;
                            break;
                        case "jpegblip":
                            format = OfficeImageFormat.Jpeg;
                            break;
                        case "dibitmap":
                            format = OfficeImageFormat.Dib;
                            break;
                        case "wmetafile":
                            format = OfficeImageFormat.Wmf;
                            break;
                        case "emfblip":
                            format = OfficeImageFormat.Emf;
                            break;
                        case "picw":
                            sourceWidth = control.Parameter;
                            break;
                        case "pich":
                            sourceHeight = control.Parameter;
                            break;
                        case "picwgoal":
                            desiredWidth = control.Parameter;
                            break;
                        case "pichgoal":
                            desiredHeight = control.Parameter;
                            break;
                        case "picscalex": scaleX = control.Parameter; break;
                        case "picscaley": scaleY = control.Parameter; break;
                        case "piccropl": cropLeft = control.Parameter; break;
                        case "piccropt": cropTop = control.Parameter; break;
                        case "piccropr": cropRight = control.Parameter; break;
                        case "piccropb": cropBottom = control.Parameter; break;
                    }
                } else if (node is RtfBinary binary) {
                    if (data != null) {
                        _limits.AddImageBytes(ref imageBytes, binary.Length, binary.Position);
                        data.AddRange(binary.Bytes);
                    }
                } else if (node is RtfGroup { Destination: "picprop" } properties) {
                    var picture = new RtfShape();
                    foreach (RtfGroup property in properties.Children.OfType<RtfGroup>()) ReadShapeProperty(property, picture, characters);
                    description = EmptyToNull(picture.Properties.LastOrDefault(static property => property.Name == "wzDescription")?.Value ?? string.Empty);
                } else if (node is RtfText text) {
                    if (data != null) AppendHexBytes(text.Text, data, count => _limits.AddImageBytes(ref imageBytes, count, text.Position));
                }
            }

            RtfPayloadSource? deferred = null;
            if (data == null) {
                deferred = RtfPayloadSource.FromGroup(group, recursive: false, _limits.CheckCancellation);
                deferred.VisitLengths((count, position) => _limits.AddImageBytes(ref imageBytes, count, position));
            }

            if (imageBytes == 0) {
                return null;
            }

            if (format == OfficeImageFormat.Unknown && _options.WarnOnUnsupportedDestinations) {
                _diagnostics.Add(new RtfDiagnostic(OfficeDiagnosticSeverity.Warning, "RTF102", "Picture payload was read, but the picture format is unknown.", group.Position));
            }

            RtfImage image = deferred == null ? new RtfImage(format, data!.ToArray()) : new RtfImage(format, deferred);
            image.AltText = description;
            image.IsDeleted = characters.RevisionKind == RtfRevisionKind.Deleted;
            image.SourceWidth = sourceWidth; image.SourceHeight = sourceHeight;
            image.DesiredWidthTwips = desiredWidth; image.DesiredHeightTwips = desiredHeight;
            image.ScaleXPercent = scaleX; image.ScaleYPercent = scaleY;
            image.CropLeftTwips = cropLeft; image.CropTopTwips = cropTop;
            image.CropRightTwips = cropRight; image.CropBottomTwips = cropBottom;
            return image;
        }

        private static void AppendHexBytes(string text, List<byte> data, Action<int>? beforeAppend = null) {
            int? highNibble = null;
            foreach (char ch in text) {
                int value = HexValue(ch);
                if (value < 0) continue;
                if (highNibble.HasValue) {
                    beforeAppend?.Invoke(1);
                    data.Add((byte)((highNibble.Value << 4) | value));
                    highNibble = null;
                } else {
                    highNibble = value;
                }
            }
        }

        private static int HexValue(char ch) {
            if (ch >= '0' && ch <= '9') return ch - '0';
            if (ch >= 'a' && ch <= 'f') return ch - 'a' + 10;
            if (ch >= 'A' && ch <= 'F') return ch - 'A' + 10;
            return -1;
        }

    }
}
