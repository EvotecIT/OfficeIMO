namespace OfficeIMO.Rtf.Writing;

internal static partial class RtfDocumentWriter {
    public static string Write(RtfDocument document, RtfSaveOptions options, RtfConversionReport? report = null,
        bool semanticBaseline = false, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new RtfSaveOptions();
        int maximumCharacters = options.MaxCharacters ?? int.MaxValue;
        try {
            return Write(document, options, report, semanticBaseline, maximumCharacters, cancellationToken);
        } catch (ArgumentOutOfRangeException ex) when (maximumCharacters != int.MaxValue
            && ex.ParamName is "requiredLength" or "capacity" or "valueCount" or "repeatCount") {
            // The bounded builder refuses to grow past the limit before CheckOutput sees the length.
            throw RtfLimit.WriteExceeded(maximumCharacters, ex);
        }
    }

    private static string Write(RtfDocument document, RtfSaveOptions options, RtfConversionReport? report,
        bool semanticBaseline, int maximumCharacters, CancellationToken cancellationToken) {
        RtfTableTraversalGuard.ValidateDocument(document);
        document.BindColors();
        // The comparison string keeps the authored \uc setting in the header, but
        // does not need fallback bytes to detect semantic edits.
        int unicodeSkipCount = semanticBaseline ? 0 : GetUnicodeSkipCount(document.Settings);
        var context = new RtfWriteContext(document.Settings.DefaultLanguageId, unicodeSkipCount,
            document.Styles.Any(style => style.Id == 0 && style.Kind == RtfStyleKind.Paragraph) ? 0 : (int?)null,
            formattingDocument: options.MaterializeStyleFormatting ? document : null) {
            MaxCharacters = maximumCharacters, CancellationToken = cancellationToken, DirectionSource = document
        };
        context.TrackMaterialization(report);

        var builder = new StringBuilder(Math.Min(16, maximumCharacters), maximumCharacters);
        builder.Append(@"{\rtf1");
        WriteDocumentCharacterSet(builder, document.Settings);
        builder.Append(@"\deff");
        builder.Append((document.Settings.DefaultFontId ?? 0).ToString(CultureInfo.InvariantCulture));
        HashSet<RtfNote> referencedNotes = RtfNoteReferenceCollector.Collect(document);
        if (!document.Settings.HasParsedNoteDefaults ||
            document.Settings.NoteMode.HasValue ||
            referencedNotes.Concat(document.Notes).Any(note => note.Kind != RtfNoteKind.Annotation)) {
            builder.Append(@"\fet");
            builder.Append(((int)document.Settings.EffectiveNoteMode).ToString(CultureInfo.InvariantCulture));
        }
        RtfPageSetup rootPageSetup = document.PageSetup;
        if (document.PageSetup.Landscape && document.Sections.Any(section => section.PageSetup.DirectLandscape == false)) {
            rootPageSetup = new RtfCloneContext().Clone(document.PageSetup)!;
            rootPageSetup.DirectLandscape = null;
        }
        WritePageSetup(builder, rootPageSetup, isSection: false);
        WriteNoteSettings(builder, document.NoteSettings);
        WriteDocumentSettings(builder, document.Settings);
        WriteHtmlEncapsulation(builder, document, options, unicodeSkipCount);
        if (options.IncludeGenerator) {
            builder.Append(@"{\*\generator ");
            builder.Append(EscapeText(string.IsNullOrWhiteSpace(document.Properties.Generator) ? "OfficeIMO.Rtf" : document.Properties.Generator!.Trim(), unicodeSkipCount));
            builder.Append(";}");
        }

        WriteFontTable(builder, document, options, context);
        WriteFileTable(builder, document, unicodeSkipCount);
        WriteXmlNamespaceTable(builder, document, unicodeSkipCount);
        WriteColorTable(builder, document);
        WriteStyleSheet(builder, document, unicodeSkipCount);
        WriteListTables(builder, document, unicodeSkipCount, context);
        WriteRevisionTable(builder, document, unicodeSkipCount);
        WriteRevisionSaveIdTable(builder, document);
        WriteInfo(builder, document, unicodeSkipCount);
        WriteUserProperties(builder, document, unicodeSkipCount);
        WriteDocumentVariables(builder, document, unicodeSkipCount);
        WriteHeaderFooters(builder, document, context);
        WriteDetachedNotes(builder, document, referencedNotes, context);
        builder.AppendLine();

        if (document.Sections.Count > 0) {
            foreach (RtfSection section in document.Sections) {
                WriteSection(builder, section, context, document.GetPageSetup(section));
            }
        } else {
            WriteBlocks(builder, document.Blocks, context);
        }

        builder.Append('}');
        context.CheckOutput(builder);
        context.ReportMaterialization(report);
        return builder.ToString();
    }

    private static int GetUnicodeSkipCount(RtfDocumentSettings settings) => settings.UnicodeSkipCount ?? 1;

    private static void WriteHtmlEncapsulation(StringBuilder builder, RtfDocument document, RtfSaveOptions options, int unicodeSkipCount) {
        if (!options.IncludeHtmlEncapsulation || !document.IsHtmlEncapsulationCurrent) return;
        RtfHtmlEncapsulation? encapsulation = document.HtmlEncapsulation;
        if (encapsulation == null || string.IsNullOrEmpty(encapsulation.Html)) return;

        builder.Append(@"\fromhtml");
        builder.Append(encapsulation.Version.ToString(CultureInfo.InvariantCulture));
        builder.Append(@"{\*\htmltag ");
        builder.Append(EscapeText(encapsulation.Html, unicodeSkipCount));
        builder.Append(@"}\htmlrtf1 ");
    }

    private static void WriteDocumentCharacterSet(StringBuilder builder, RtfDocumentSettings settings) {
        builder.Append(settings.CharacterSet switch {
            RtfDocumentCharacterSet.Mac => @"\mac",
            RtfDocumentCharacterSet.Pc => @"\pc",
            RtfDocumentCharacterSet.Pca => @"\pca",
            _ => @"\ansi"
        });

        AppendOptionalTwips(builder, @"\ansicpg", settings.AnsiCodePage);
    }

    private static void WriteSection(StringBuilder builder, RtfSection section, RtfWriteContext context, RtfPageSetup pageSetup) {
        WriteSectionStart(builder, section, pageSetup);
        WriteHeaderFooters(builder, section.HeaderFooters, context);
        WriteBlocks(builder, section.Blocks, context);

        builder.Append(@"\sect");
        builder.AppendLine();
    }

    private static void WriteBlocks(StringBuilder builder, IReadOnlyList<IRtfBlock> blocks, RtfWriteContext context) {
        bool followsTable = false;
        foreach (IRtfBlock block in blocks) {
            context.CheckOutput(builder);
            if (block is RtfTable table) {
                if (table.Rows.Count == 0) continue;
                if (followsTable) builder.AppendLine(@"\pard\par");
                followsTable = true;
            } else {
                followsTable = false;
            }
            WriteBlock(builder, block, context);
        }
    }

    private static void WriteBlock(StringBuilder builder, IRtfBlock block, RtfWriteContext context) {
        switch (block) {
            case RtfParagraph paragraph:
                WriteParagraph(builder, paragraph, context);
                break;
            case RtfTable table:
                WriteTable(builder, table, context);
                break;
            case RtfImage image:
                var imageParagraph = new RtfParagraph();
                imageParagraph.AddImage(image);
                WriteParagraph(builder, imageParagraph, context);
                break;
            case RtfObject rtfObject:
                var objectParagraph = new RtfParagraph();
                objectParagraph.AddObject(rtfObject);
                WriteParagraph(builder, objectParagraph, context);
                break;
            case RtfShape shape:
                var shapeParagraph = new RtfParagraph();
                shapeParagraph.AddShape(shape);
                WriteParagraph(builder, shapeParagraph, context);
                break;
        }
    }

    private static void WriteDocumentSettings(StringBuilder builder, RtfDocumentSettings settings) {
        if (!settings.HasAnyValue) return;

        AppendOptionalTwips(builder, @"\uc", settings.UnicodeSkipCount);
        AppendOptionalTwips(builder, @"\deftab", settings.DefaultTabWidthTwips);
        AppendOptionalTwips(builder, @"\deflang", settings.DefaultLanguageId);
        AppendOptionalTwips(builder, @"\deflangfe", settings.DefaultFarEastLanguageId);
        AppendOptionalTwips(builder, @"\adeflang", settings.DefaultAlternateLanguageId);
        AppendOptionalTwips(builder, @"\viewkind", settings.ViewKind);
        AppendOptionalTwips(builder, @"\viewscale", settings.ViewScale);
        AppendOptionalTwips(builder, @"\viewzk", settings.ZoomKind);
        AppendOptionalTwips(builder, @"\viewbksp", settings.ViewBackspaceBehavior);
        AppendOptionalToggle(builder, @"\widowctrl", settings.WidowOrphanControl);
        AppendOptionalToggle(builder, @"\htmautsp", settings.CollapsesParagraphSpacing);
        AppendOptionalToggle(builder, @"\hyphauto", settings.AutoHyphenation);
        AppendOptionalToggle(builder, @"\hyphcaps", settings.HyphenateCaps);
        AppendOptionalTwips(builder, @"\hyphconsec", settings.ConsecutiveHyphenLimit);
        AppendOptionalTwips(builder, @"\hyphhotz", settings.HyphenationZoneTwips);
        AppendOptionalToggle(builder, @"\facingp", settings.DifferentOddAndEvenPages);
        AppendOptionalToggle(builder, @"\margmirror", settings.MirrorMargins);
        AppendOptionalToggle(builder, @"\formprot", settings.FormProtection);
        AppendOptionalToggle(builder, @"\revprot", settings.RevisionProtection);
        AppendOptionalToggle(builder, @"\annotprot", settings.AnnotationProtection);
        AppendOptionalToggle(builder, @"\readprot", settings.ReadOnlyProtection);
        AppendOptionalToggle(builder, @"\revisions", settings.TrackRevisions);
        AppendOptionalTwips(builder, @"\revprop", settings.RevisionDisplayStyle);
        AppendOptionalTwips(builder, @"\revbar", settings.RevisionBarPlacement);
        AppendOptionalTwips(builder, @"\dghspace", settings.DrawingGridHorizontalSpacingTwips);
        AppendOptionalTwips(builder, @"\dgvspace", settings.DrawingGridVerticalSpacingTwips);
        AppendOptionalTwips(builder, @"\dghorigin", settings.DrawingGridHorizontalOriginTwips);
        AppendOptionalTwips(builder, @"\dgvorigin", settings.DrawingGridVerticalOriginTwips);
        AppendOptionalTwips(builder, @"\dghshow", settings.DrawingGridHorizontalShow);
        AppendOptionalTwips(builder, @"\dgvshow", settings.DrawingGridVerticalShow);
        AppendOptionalToggle(builder, @"\dgsnap", settings.SnapToDrawingGrid);
        AppendOptionalToggle(builder, @"\dgmargin", settings.DrawingGridUsesMargins);
        if (settings.Direction.HasValue) {
            builder.Append(settings.Direction.Value == RtfTextDirection.RightToLeft ? @"\rtldoc" : @"\ltrdoc");
        }
    }

    private static void WriteHeaderFooters(StringBuilder builder, RtfDocument document, RtfWriteContext context) {
        var owned = new HashSet<RtfHeaderFooter>(document.Sections.SelectMany(section => section.HeaderFooters));
        WriteHeaderFooters(builder, document.HeaderFooters.Where(item => !owned.Contains(item)), context);
    }

    private static void WriteHeaderFooters(StringBuilder builder, IEnumerable<RtfHeaderFooter> headerFooters, RtfWriteContext context) {
        foreach (RtfHeaderFooter headerFooter in headerFooters) {
            builder.Append(@"{\");
            builder.Append(GetHeaderFooterControlWord(headerFooter.Kind));
            foreach (RtfParagraph paragraph in headerFooter.Paragraphs) {
                WriteParagraph(builder, paragraph, context);
            }

            builder.Append('}');
        }
    }

    private static string GetHeaderFooterControlWord(RtfHeaderFooterKind kind) {
        switch (kind) {
            case RtfHeaderFooterKind.LeftHeader:
                return "headerl";
            case RtfHeaderFooterKind.RightHeader:
                return "headerr";
            case RtfHeaderFooterKind.FirstHeader:
                return "headerf";
            case RtfHeaderFooterKind.Footer:
                return "footer";
            case RtfHeaderFooterKind.LeftFooter:
                return "footerl";
            case RtfHeaderFooterKind.RightFooter:
                return "footerr";
            case RtfHeaderFooterKind.FirstFooter:
                return "footerf";
            default:
                return "header";
        }
    }

    private static void WriteInfo(StringBuilder builder, RtfDocument document, int unicodeSkipCount) {
        RtfDocumentProperties info = document.Properties;
        if (!HasText(info.Title) && !HasText(info.Subject) && !HasText(info.Author) &&
            !HasText(info.Manager) && !HasText(info.Company) && !HasText(info.LastModifiedBy) &&
            !HasText(info.Category) && !HasText(info.Keywords) && !HasText(info.Description) &&
            !HasText(info.HyperlinkBase) && !info.Created.HasValue && !info.Modified.HasValue &&
            !info.LastPrinted.HasValue && !info.BackedUp.HasValue && !info.EditingMinutes.HasValue &&
            !info.NumberOfPages.HasValue && !info.NumberOfWords.HasValue &&
            !info.NumberOfCharacters.HasValue && !info.NumberOfCharactersWithSpaces.HasValue &&
            !info.InternalVersion.HasValue) {
            return;
        }

        builder.Append(@"{\info");
        WriteInfoValue(builder, "title", info.Title, unicodeSkipCount);
        WriteInfoValue(builder, "subject", info.Subject, unicodeSkipCount);
        WriteInfoValue(builder, "author", info.Author, unicodeSkipCount);
        WriteInfoValue(builder, "manager", info.Manager, unicodeSkipCount);
        WriteInfoValue(builder, "company", info.Company, unicodeSkipCount);
        WriteInfoValue(builder, "operator", info.LastModifiedBy, unicodeSkipCount);
        WriteInfoValue(builder, "category", info.Category, unicodeSkipCount);
        WriteInfoValue(builder, "keywords", info.Keywords, unicodeSkipCount);
        WriteInfoValue(builder, "comment", info.Description, unicodeSkipCount);
        WriteInfoValue(builder, "hlinkbase", info.HyperlinkBase, unicodeSkipCount);
        WriteInfoTimestamp(builder, "creatim", info.Created?.DateTime);
        WriteInfoTimestamp(builder, "revtim", info.Modified?.DateTime);
        WriteInfoTimestamp(builder, "printim", info.LastPrinted?.DateTime);
        WriteInfoTimestamp(builder, "buptim", info.BackedUp?.DateTime);
        AppendOptionalTwips(builder, @"\edmins", info.EditingMinutes);
        AppendOptionalTwips(builder, @"\nofpages", info.NumberOfPages);
        AppendOptionalTwips(builder, @"\nofwords", info.NumberOfWords);
        AppendOptionalTwips(builder, @"\nofchars", info.NumberOfCharacters);
        AppendOptionalTwips(builder, @"\nofcharsws", info.NumberOfCharactersWithSpaces);
        AppendOptionalTwips(builder, @"\vern", info.InternalVersion);
        builder.Append('}');
    }

    private static bool HasText(string? value) => !string.IsNullOrEmpty(value);

    private static void WriteInfoValue(StringBuilder builder, string name, string? value, int unicodeSkipCount) {
        if (string.IsNullOrEmpty(value)) return;
        builder.Append(@"{\");
        builder.Append(name);
        builder.Append(' ');
        builder.Append(EscapeText(value!, unicodeSkipCount));
        builder.Append('}');
    }

    private static void WriteInfoTimestamp(StringBuilder builder, string name, DateTime? value) {
        if (!value.HasValue) return;

        DateTime timestamp = value.Value;
        builder.Append(@"{\");
        builder.Append(name);
        AppendOptionalTwips(builder, @"\yr", timestamp.Year);
        AppendOptionalTwips(builder, @"\mo", timestamp.Month);
        AppendOptionalTwips(builder, @"\dy", timestamp.Day);
        AppendOptionalTwips(builder, @"\hr", timestamp.Hour);
        AppendOptionalTwips(builder, @"\min", timestamp.Minute);
        AppendOptionalTwips(builder, @"\sec", timestamp.Second);
        builder.Append('}');
    }

    private static void WriteParagraph(StringBuilder builder, RtfParagraph paragraph, RtfWriteContext context, bool terminateParagraph = true, IRtfInline? prefix = null) {
        context = context.ForParagraph(paragraph);
        WriteListText(builder, paragraph.ListText, context);
        WriteParagraphStart(builder, paragraph, inTable: false, context);

        var state = new RunWriteState(context.DefaultLanguageId);
        state.PreserveStyleInheritance = paragraph.StyleId.HasValue || context.DefaultParagraphStyleId.HasValue;
        if (prefix != null) WriteInline(builder, prefix, state, context);
        foreach (IRtfInline inline in paragraph.Inlines) {
            WriteInline(builder, inline, state, context);
        }

        ResetRunState(builder, state);
        if (terminateParagraph) {
            builder.Append(@"\par");
            builder.AppendLine();
        }
    }

    private static string AlignmentControl(OfficeAlignment alignment, RtfTextDirection? direction) => alignment switch {
        OfficeAlignment.Left => @"\ql",
        OfficeAlignment.Right => @"\qr",
        OfficeAlignment.Start => direction == RtfTextDirection.RightToLeft ? @"\qr" : @"\ql",
        OfficeAlignment.End => direction == RtfTextDirection.RightToLeft ? @"\ql" : @"\qr",
        OfficeAlignment.Center => @"\qc",
        OfficeAlignment.Justify => @"\qj",
        OfficeAlignment.Distribute => @"\qd",
        _ => throw new ArgumentOutOfRangeException(nameof(alignment))
    };

    private static void WriteParagraphStart(StringBuilder builder, RtfParagraph paragraph, bool inTable, RtfWriteContext context) {
        paragraph = context.ResolveParagraph(paragraph);
        int? styleId = paragraph.StyleId ?? context.DefaultParagraphStyleId;
        builder.Append(@"\pard");
        if (inTable) {
            builder.Append(@"\intbl");
        }

        if (styleId.HasValue) {
            builder.Append(@"\s");
            builder.Append(styleId.Value.ToString(CultureInfo.InvariantCulture));
        }

        if (paragraph.Direction.HasValue) {
            builder.Append(paragraph.Direction.Value == RtfTextDirection.RightToLeft ? @"\rtlpar" : @"\ltrpar");
        }

        AppendOptionalBinary(builder, @"\pagebb", paragraph.DirectPageBreakBefore);
        AppendOptionalBinary(builder, @"\keepn", paragraph.DirectKeepWithNext);
        AppendOptionalBinary(builder, @"\keep", paragraph.DirectKeepLinesTogether);
        AppendOptionalBinary(builder, @"\noline", paragraph.DirectSuppressLineNumbers);

        if (paragraph.AutoHyphenation.HasValue) {
            builder.Append(paragraph.AutoHyphenation.Value ? @"\hyphpar" : @"\hyphpar0");
        }

        if (paragraph.ContextualSpacing.HasValue) {
            builder.Append(paragraph.ContextualSpacing.Value ? @"\contextualspace" : @"\contextualspace0");
        }

        if (paragraph.AdjustRightIndent.HasValue) {
            builder.Append(paragraph.AdjustRightIndent.Value ? @"\adjustright" : @"\adjustright0");
        }

        if (paragraph.SnapToLineGrid.HasValue) {
            builder.Append(paragraph.SnapToLineGrid.Value ? @"\nosnaplinegrid0" : @"\nosnaplinegrid");
        }

        if (paragraph.WidowControl.HasValue) {
            builder.Append(paragraph.WidowControl.Value ? @"\widctlpar" : @"\nowidctlpar");
        }

        AppendOptionalTwips(builder, @"\outlinelevel", paragraph.OutlineLevel);
        AppendOptionalTwips(builder, @"\pararsid", paragraph.RevisionSaveId);

        WriteLegacyNumbering(builder, paragraph.LegacyNumbering, context.UnicodeSkipCount);
        if (paragraph.ListId.HasValue) {
            builder.Append(@"\ls");
            builder.Append(paragraph.ListId.Value.ToString(CultureInfo.InvariantCulture));
            builder.Append(@"\ilvl");
            builder.Append(Math.Min(8, Math.Max(0, paragraph.ListLevel ?? 0)).ToString(CultureInfo.InvariantCulture));
        }

        WriteParagraphFrame(builder, paragraph.Frame);
        WriteTabStops(builder, paragraph.TabStops);
        AppendOptionalTwips(builder, @"\li", paragraph.LeftIndentTwips);
        AppendOptionalTwips(builder, @"\ri", paragraph.RightIndentTwips);
        AppendOptionalTwips(builder, @"\fi", paragraph.FirstLineIndentTwips);
        AppendOptionalTwips(builder, @"\sb", paragraph.SpaceBeforeTwips);
        AppendOptionalTwips(builder, @"\sa", paragraph.SpaceAfterTwips);
        AppendOptionalBinary(builder, @"\sbauto", paragraph.SpacingBeforeAuto);
        AppendOptionalBinary(builder, @"\saauto", paragraph.SpacingAfterAuto);
        AppendOptionalTwips(builder, @"\sl", paragraph.LineSpacingTwips);
        AppendOptionalBinary(builder, @"\slmult", paragraph.LineSpacingMultiple);
        AppendOptionalTwips(builder, @"\cbpat", paragraph.BackgroundColorIndex);
        AppendOptionalTwips(builder, @"\cfpat", paragraph.ShadingForegroundColorIndex);
        AppendOptionalTwips(builder, @"\shading", paragraph.ShadingPatternPercent);
        WriteParagraphShadingPattern(builder, paragraph.ShadingPattern);
        WriteParagraphBorder(builder, @"\brdrt", paragraph.TopBorder);
        WriteParagraphBorder(builder, @"\brdrl", paragraph.LeftBorder);
        WriteParagraphBorder(builder, @"\brdrb", paragraph.BottomBorder);
        WriteParagraphBorder(builder, @"\brdrr", paragraph.RightBorder);
        WriteParagraphBorder(builder, @"\brdrbtw", paragraph.BetweenBorder);
        if (paragraph.DirectAlignment.HasValue || !styleId.HasValue) {
            var direction = paragraph.Direction;
            if (paragraph.Alignment is OfficeAlignment.Start or OfficeAlignment.End)
                direction ??= context.DirectionSource?.ParagraphDirection(styleId);
            builder.Append(AlignmentControl(paragraph.Alignment, direction));
        } else if (context.DirectionSource?.InheritedAlignmentOverride(styleId.Value, paragraph.Direction) is { } inherited) {
            builder.Append(AlignmentControl(inherited.Alignment, inherited.Direction));
        }
        builder.Append(' ');
    }

    private static void WriteTabStops(StringBuilder builder, IEnumerable<RtfTabStop> tabStops) {
        foreach (RtfTabStop tabStop in tabStops) {
            builder.Append(tabStop.Leader switch {
                RtfTabLeader.Dots => @"\tldot",
                RtfTabLeader.MiddleDots => @"\tlmdot",
                RtfTabLeader.Hyphen => @"\tlhyph",
                RtfTabLeader.Underline => @"\tlul",
                RtfTabLeader.ThickLine => @"\tlth",
                RtfTabLeader.EqualSign => @"\tleq",
                _ => string.Empty
            });

            if (tabStop.Alignment == RtfTabAlignment.Bar) {
                builder.Append(@"\tb");
                builder.Append(tabStop.PositionTwips.ToString(CultureInfo.InvariantCulture));
                continue;
            }

            builder.Append(tabStop.Alignment switch {
                RtfTabAlignment.Center => @"\tqc",
                RtfTabAlignment.Right => @"\tqr",
                RtfTabAlignment.Decimal => @"\tqdec",
                _ => string.Empty
            });
            builder.Append(@"\tx");
            builder.Append(tabStop.PositionTwips.ToString(CultureInfo.InvariantCulture));
        }
    }

    private static void WriteParagraphShadingPattern(StringBuilder builder, RtfShadingPattern pattern) {
        string? control = pattern switch {
            RtfShadingPattern.Horizontal => @"\bghoriz",
            RtfShadingPattern.Vertical => @"\bgvert",
            RtfShadingPattern.ForwardDiagonal => @"\bgfdiag",
            RtfShadingPattern.BackwardDiagonal => @"\bgbdiag",
            RtfShadingPattern.Cross => @"\bgcross",
            RtfShadingPattern.DiagonalCross => @"\bgdcross",
            RtfShadingPattern.DarkHorizontal => @"\bgdkhoriz",
            RtfShadingPattern.DarkVertical => @"\bgdkvert",
            RtfShadingPattern.DarkForwardDiagonal => @"\bgdkfdiag",
            RtfShadingPattern.DarkBackwardDiagonal => @"\bgdkbdiag",
            RtfShadingPattern.DarkCross => @"\bgdkcross",
            RtfShadingPattern.DarkDiagonalCross => @"\bgdkdcross",
            _ => null
        };
        if (control != null) {
            builder.Append(control);
        }
    }

    private static void WriteParagraphBorder(StringBuilder builder, string sideControl, RtfParagraphBorder border) {
        if (!border.HasAnyValue) return;

        builder.Append(sideControl);
        builder.Append(border.Style switch {
            RtfBorderStyle.Double => @"\brdrdb",
            RtfBorderStyle.Dotted => @"\brdrdot",
            RtfBorderStyle.Dashed => @"\brdrdash",
            RtfBorderStyle.None => @"\brdrnil",
            _ => @"\brdrs"
        });
        AppendOptionalTwips(builder, @"\brdrw", border.WidthTwips);
        AppendOptionalTwips(builder, @"\brsp", border.SpaceTwips);
        AppendOptionalTwips(builder, @"\brdrcf", border.ColorIndex);
    }

    private static void AppendOptionalTwips(StringBuilder builder, string control, int? value) {
        if (!value.HasValue) return;
        builder.Append(control);
        builder.Append(value.Value.ToString(CultureInfo.InvariantCulture));
    }

    private static void AppendOptionalToggle(StringBuilder builder, string control, bool? value) {
        if (!value.HasValue) return;
        builder.Append(control);
        if (!value.Value) {
            builder.Append('0');
        }
    }

    private static void AppendOptionalBinary(StringBuilder builder, string control, bool? value) {
        if (!value.HasValue) return;
        builder.Append(control);
        builder.Append(value.Value ? '1' : '0');
    }

    private static void WriteImage(StringBuilder builder, RtfImage image, RtfWriteContext context) {
        builder.Append(@"{\pict");
        builder.Append(image.Format switch {
            OfficeImageFormat.Png => @"\pngblip",
            OfficeImageFormat.Jpeg => @"\jpegblip",
            OfficeImageFormat.Dib => @"\dibitmap0",
            OfficeImageFormat.Wmf => @"\wmetafile8",
            OfficeImageFormat.Emf => @"\emfblip",
            _ => @"\bliptag0"
        });

        AppendOptionalTwips(builder, @"\picw", image.SourceWidth);
        AppendOptionalTwips(builder, @"\pich", image.SourceHeight);
        AppendOptionalTwips(builder, @"\picwgoal", image.DesiredWidthTwips);
        AppendOptionalTwips(builder, @"\pichgoal", image.DesiredHeightTwips);
        AppendOptionalTwips(builder, @"\picscalex", image.ScaleXPercent);
        AppendOptionalTwips(builder, @"\picscaley", image.ScaleYPercent);
        AppendOptionalTwips(builder, @"\piccropl", image.CropLeftTwips);
        AppendOptionalTwips(builder, @"\piccropt", image.CropTopTwips);
        AppendOptionalTwips(builder, @"\piccropr", image.CropRightTwips);
        AppendOptionalTwips(builder, @"\piccropb", image.CropBottomTwips);
        builder.AppendLine();
        WriteHexBytes(builder, image.Data, context);
        builder.Append('}');
    }

    private static void WriteHexBytes(StringBuilder builder, byte[] data, RtfWriteContext context) {
        for (int i = 0; i < data.Length; i++) {
            if ((i & 4095) == 0) context.CheckOutput(builder);
            builder.Append(data[i].ToString("x2", CultureInfo.InvariantCulture));
            if ((i + 1) % 32 == 0) {
                builder.AppendLine();
            }
        }
    }

    private static void WriteRun(StringBuilder builder, RtfRun run, RunWriteState state, RtfWriteContext context) {
        context.CheckOutput(builder);
        WriteFormattedRun(builder, context.ResolveRun(run), state, context);
    }

    private static void WriteFormattedRun(StringBuilder builder, RtfRun run, RunWriteState state, RtfWriteContext context) {
        if (!state.InStyleScope && (context.PreserveStyleInheritance || state.PreserveStyleInheritance || run.StyleId.HasValue || run.UseDefaultCharacterFormatting)) {
            builder.Append(@"{\uc");
            builder.Append(context.UnicodeSkipCount.ToString(CultureInfo.InvariantCulture));
            builder.Append(' ');
            var scoped = new RunWriteState(context.DefaultLanguageId) { PreserveStyleInheritance = true, InStyleScope = true };
            WriteFormattedRun(builder, run, scoped, context);
            builder.Append('}');
            return;
        }
        if (run.UseDefaultCharacterFormatting) builder.Append(@"\plain ");
        if (run.Hyperlink != null) {
            builder.Append(@"{\field{\*\fldinst HYPERLINK """);
            builder.Append(EscapeText(run.Hyperlink.ToString(), context.UnicodeSkipCount));
            builder.Append(@"""}{\fldrslt ");
            WriteRunPrefix(builder, run, state);
            RtfTextEncoding.AppendText(builder, run.Text, context.UnicodeSkipCount, context: context);
            builder.Append("}}");
            if (run.Note != null) {
                WriteNote(builder, run.Note, context);
            }

            return;
        }

        WriteRunPrefix(builder, run, state);
        RtfTextEncoding.AppendText(builder, run.Text, context.UnicodeSkipCount, context: context);
        if (run.Note != null) {
            WriteNote(builder, run.Note, context);
        }
    }

    private static void WriteInline(StringBuilder builder, IRtfInline inline, RunWriteState state, RtfWriteContext context) {
        context = context.ForCharacterScope(state.PreserveStyleInheritance);
        switch (inline) {
            case RtfRun run:
                WriteRun(builder, run, state, context);
                break;
            case RtfBookmarkMarker marker:
                WriteBookmarkMarker(builder, marker, context.UnicodeSkipCount);
                break;
            case RtfField field:
                WriteField(builder, field, context);
                break;
            case RtfGeneratedText generatedText:
                WriteGeneratedText(builder, generatedText);
                if (generatedText.Note != null) {
                    WriteNote(builder, generatedText.Note, context);
                }

                break;
            case RtfBreak rtfBreak:
                WriteBreak(builder, rtfBreak);
                break;
            case RtfObject rtfObject:
                ResetRunState(builder, state);
                WriteObject(builder, rtfObject, context);
                break;
            case RtfShape shape:
                ResetRunState(builder, state);
                WriteShape(builder, shape, context);
                break;
            case RtfImage image:
                ResetRunState(builder, state);
                WriteImage(builder, image, context);
                break;
        }
    }

    private static void WriteBreak(StringBuilder builder, RtfBreak rtfBreak) {
        builder.Append(rtfBreak.Kind switch {
            RtfBreakKind.SoftLine => @"\softline ",
            RtfBreakKind.Page => @"\page ",
            RtfBreakKind.SoftPage => @"\softpage ",
            RtfBreakKind.Column => @"\column ",
            _ => @"\line "
        });
    }

    private static void WriteGeneratedText(StringBuilder builder, RtfGeneratedText generatedText) {
        builder.Append(generatedText.Kind switch {
            RtfGeneratedTextKind.SectionNumber => @"\sectnum ",
            RtfGeneratedTextKind.CurrentDate => @"\chdate ",
            RtfGeneratedTextKind.CurrentDateLong => @"\chdpl ",
            RtfGeneratedTextKind.CurrentDateAbbreviated => @"\chdpa ",
            RtfGeneratedTextKind.CurrentTime => @"\chtime ",
            RtfGeneratedTextKind.NoteReference => @"\chftn ",
            _ => @"\chpgn "
        });
    }

    private static void WriteField(StringBuilder builder, RtfField field, RtfWriteContext context) {
        builder.Append(@"{\field{\*\fldinst ");
        builder.Append(EscapeText(field.Instruction, context.UnicodeSkipCount));
        builder.Append('}');
        WriteFormFieldData(builder, field.FormFieldData, context.UnicodeSkipCount);
        builder.Append(@"{\fldrslt ");
        var state = new RunWriteState(context.DefaultLanguageId);
        foreach (IRtfInline inline in field.Result.Inlines) {
            WriteInline(builder, inline, state, context);
        }

        ResetRunState(builder, state);
        builder.Append("}}");
    }

    private static void WriteBookmarkMarker(StringBuilder builder, RtfBookmarkMarker marker, int unicodeSkipCount) {
        builder.Append(@"{\*\");
        builder.Append(marker.Kind == RtfBookmarkMarkerKind.Start ? "bkmkstart " : "bkmkend ");
        builder.Append(EscapeText(marker.Name, unicodeSkipCount));
        builder.Append('}');
    }

    private static string EscapeText(string text) {
        return RtfTextEncoding.EncodeText(text);
    }

    private static string EscapeText(string text, int unicodeSkipCount) {
        return RtfTextEncoding.EncodeText(text, unicodeSkipCount);
    }

}
