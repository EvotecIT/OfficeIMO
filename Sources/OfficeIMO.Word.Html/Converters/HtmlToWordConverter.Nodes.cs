using AngleSharp;
using AngleSharp.Css;
using AngleSharp.Css.Dom;
using AngleSharp.Css.Parser;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using AngleSharp.Io;
using OfficeIMO.Core.Internal;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
using System.Collections.Concurrent;
using System.Globalization;
using System.Net;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private static bool HasBlockDescendant(IElement element) {
            var stack = new Stack<IElement>();
            stack.Push(element);
            while (stack.Count > 0) {
                var current = stack.Pop();
                foreach (var child in current.Children) {
                    if (_blockTags.Contains(child.TagName)) {
                        return true;
                    }
                    stack.Push(child);
                }
            }
            return false;
        }

        private void ProcessNode(INode node, WordDocument doc, WordSection section, HtmlWordExportOptions options,
            WordParagraph? currentParagraph, Stack<WordList> listStack, TextFormatting formatting, WordTableCell? cell, WordHeaderFooter? headerFooter = null, WordList? headingList = null) {
            if (!OfficeExecutionStack.HasRoom()) {
                ProcessNodeOnContinuationStack(node, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList);
                return;
            }
            ProcessNodeOnCurrentStack(node, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList);
        }

        // MaxHtmlDepth allows more nesting than a small thread stack holds, so the rest continues on a larger one.
        private void ProcessNodeOnContinuationStack(INode node, WordDocument doc, WordSection section, HtmlWordExportOptions options,
            WordParagraph? currentParagraph, Stack<WordList> listStack, TextFormatting formatting, WordTableCell? cell, WordHeaderFooter? headerFooter, WordList? headingList) {
            int? maximumDepth = _options.Limits.MaxHtmlDepth;
            if (!_onContinuationStack) {
                _onContinuationStack = true;
                try {
                    if (OfficeExecutionStack.TryRun(() => {
                        ProcessNode(node, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList);
                        return true;
                    }, OfficeExecutionStack.StackBytesFor(maximumDepth ?? 1024), out _)) return;
                } finally {
                    _onContinuationStack = false;
                }
            }
            ThrowLimitExceeded(_options, OfficeIMO.Html.HtmlConversionDiagnosticCodes.HtmlDepthLimitExceeded,
                "HTML nesting exceeded what the available stack can convert.", nameof(HtmlConversionLimits.MaxHtmlDepth), null, maximumDepth);
        }

        private void ProcessNodeOnCurrentStack(INode node, WordDocument doc, WordSection section, HtmlWordExportOptions options,
            WordParagraph? currentParagraph, Stack<WordList> listStack, TextFormatting formatting, WordTableCell? cell, WordHeaderFooter? headerFooter, WordList? headingList) {
            if (StartsHiddenContent(node)) {
                ProcessHiddenNode(() => ProcessNodeContent(node, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList),
                    section, currentParagraph, cell, headerFooter);
            } else {
                ProcessNodeContent(node, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList);
            }
            if (node is IHtmlBodyElement) HideParagraphsWithoutVisibleContent();
        }

        private void ProcessNodeContent(INode node, WordDocument doc, WordSection section, HtmlWordExportOptions options,
            WordParagraph? currentParagraph, Stack<WordList> listStack, TextFormatting formatting, WordTableCell? cell, WordHeaderFooter? headerFooter, WordList? headingList) {
            if (node is IElement element) {
                ApplyCssToElement(element);
                ReportAccessibilityDiagnostics(element);
                switch (element.TagName.ToLowerInvariant()) {
                    case "math": {
                            WordParagraph paragraph = currentParagraph ?? AddParagraphInScope(section, cell, headerFooter);
                            string? equationLabel = element.GetAttribute("aria-label");
                            bool hasStructuredEquation = HtmlMathMlToOmmlConverter.TryConvert(element,
                                out string structuredOmml, out bool hasUnsupportedOperatorProperties);
                            if (hasUnsupportedOperatorProperties) {
                                AddDiagnostic(options, OfficeIMO.Html.HtmlConversionDiagnosticCodes.ContentApproximated,
                                    "MathML operator form and spacing are approximated by editable Word equations.",
                                    string.IsNullOrEmpty(element.Id) ? "math" : "math#" + element.Id,
                                    lossKind: OfficeConversionLossKind.Approximation);
                            }
                            if (hasStructuredEquation) {
                                paragraph.AddEquation(structuredOmml);
                            } else {
                                string equationText = equationLabel ?? element.TextContent ?? string.Empty;
                                paragraph.AddEquation(CreatePlainEquationXml(equationText));
                            }
                            break;
                        }
                    case "body": {
                            var fmt = formatting;
                            var bodyStyle = element.GetAttribute("style");
                            if (!string.IsNullOrWhiteSpace(bodyStyle)) {
                                ApplySpanStyles(element, ref fmt);
                                PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            }
                            WordParagraph? para = currentParagraph;
                            if (para == null && cell != null) {
                                var existingParagraphs = cell.Paragraphs;
                                if (existingParagraphs.Count == 1 && IsReplaceableEmptyCellParagraph(existingParagraphs[0])) {
                                    para = existingParagraphs[0];
                                }
                            }
                            foreach (var child in element.ChildNodes) {
                                bool standaloneResource = ShouldStartBodyResourceParagraph(child);
                                bool startsOwnParagraph = standaloneResource ||
                                    child is IElement childElement &&
                                    ShouldStartContainerChildParagraph(childElement);
                                ScopeMark? childMark = !startsOwnParagraph && para == null
                                    ? MarkScope(section, cell, headerFooter, replaceableCellParagraphIsGenerated: false, includeTables: false)
                                    : null;
                                ProcessNode(child, doc, section, options, startsOwnParagraph ? null : para, listStack, fmt, cell, headerFooter, headingList);
                                if (startsOwnParagraph) {
                                    para = null;
                                } else if (childMark.HasValue) {
                                    para = GetLastGeneratedParagraph(section, cell, headerFooter, childMark.Value);
                                }
                            }
                            break;
                        }
                    case "section": {
                            var fmt = formatting;
                            var divStyle = element.GetAttribute("style");
                            var mergeSectionStyleIntoChildren = !IsExportedWordSectionElement(element);
                            if (!string.IsNullOrWhiteSpace(divStyle)) {
                                ApplySpanStyles(element, ref fmt);
                                PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            }
                            if (options.SectionTagHandling == WordHtmlSectionTagHandling.WordSection && cell == null) {
                                var newSection = ShouldReuseInitialWordSection(element, doc, section) ? section : doc.AddSection();
                                ApplyExportedSectionMetadata(element, newSection);
                                ScopeMark scopeMark = MarkScope(newSection, null, headerFooter);
                                WordParagraph? para = null;
                                foreach (var child in element.ChildNodes) {
                                    if (mergeSectionStyleIntoChildren && !string.IsNullOrWhiteSpace(divStyle) && child is IElement childElement) {
                                        ResolveComputedFontSizePixels(childElement);
                                        var merged = MergeStyles(divStyle, childElement);
                                        if (!string.IsNullOrEmpty(merged)) {
                                            childElement.SetAttribute("style", merged);
                                        }
                                    }
                                    ProcessNode(child, doc, newSection, options, para, listStack, fmt, null, headerFooter, headingList);
                                    para = null;
                                }
                                if (mergeSectionStyleIntoChildren) {
                                    List<WordParagraph> generatedParagraphs = GetMaterializedContainerParagraphs(
                                        element,
                                        newSection,
                                        null,
                                        headerFooter,
                                        null,
                                        scopeMark);
                                    List<WordTable> generatedTables = GetGeneratedTables(newSection, null, headerFooter, scopeMark);
                                    ApplyContainerFrameFromCss(element, generatedParagraphs, generatedTables);
                                    ApplyContainerPageBreaksFromCss(element, generatedParagraphs, generatedTables);
                                }
                                var secId = element.GetAttribute("id");
                                if (!string.IsNullOrEmpty(secId)) {
                                    var paragraph = GetFirstGeneratedParagraph(newSection, null, headerFooter, scopeMark) ?? newSection.AddParagraph("");
                                    WordBookmark.AddBookmark(paragraph, $"section:{secId}");
                                }
                            } else {
                                ScopeMark scopeMark = MarkScope(section, cell, headerFooter);
                                WordParagraph? para = currentParagraph;
                                foreach (var child in element.ChildNodes) {
                                    if (mergeSectionStyleIntoChildren && !string.IsNullOrWhiteSpace(divStyle) && child is IElement childElement) {
                                        ResolveComputedFontSizePixels(childElement);
                                        var merged = MergeStyles(divStyle, childElement);
                                        if (!string.IsNullOrEmpty(merged)) {
                                            childElement.SetAttribute("style", merged);
                                        }
                                    }
                                    ProcessNode(child, doc, section, options, para, listStack, fmt, cell, headerFooter, headingList);
                                    para = null;
                                }
                                if (mergeSectionStyleIntoChildren) {
                                    List<WordParagraph> generatedParagraphs = GetMaterializedContainerParagraphs(
                                        element,
                                        section,
                                        cell,
                                        headerFooter,
                                        currentParagraph,
                                        scopeMark);
                                    List<WordTable> generatedTables = GetGeneratedTables(section, cell, headerFooter, scopeMark);
                                    ApplyContainerFrameFromCss(element, generatedParagraphs, generatedTables);
                                    ApplyContainerPageBreaksFromCss(element, generatedParagraphs, generatedTables);
                                }
                                var secId = element.GetAttribute("id");
                                if (!string.IsNullOrEmpty(secId)) {
                                    var paragraph = GetFirstGeneratedParagraph(section, cell, headerFooter, scopeMark) ?? AddParagraphInScope(section, cell, headerFooter);
                                    WordBookmark.AddBookmark(paragraph, $"section:{secId}");
                                }
                            }
                            break;
                        }
                    case "article":
                    case "aside":
                    case "nav":
                    case "header":
                    case "footer":
                    case "main": {
                            if (TryProcessExportedHeaderFooterRegion(element, doc, section, options, formatting, cell, headerFooter)) break;

                            var fmt = formatting;
                            var divStyle = element.GetAttribute("style");
                            if (!string.IsNullOrWhiteSpace(divStyle)) {
                                ApplySpanStyles(element, ref fmt);
                                PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            }
                            ScopeMark scopeMark = MarkScope(section, cell, headerFooter);
                            WordParagraph? para = currentParagraph;
                            foreach (var child in element.ChildNodes) {
                                if (!string.IsNullOrWhiteSpace(divStyle) && child is IElement childElement) {
                                    ResolveComputedFontSizePixels(childElement);
                                    var merged = MergeStyles(divStyle, childElement);
                                    if (!string.IsNullOrEmpty(merged)) {
                                        childElement.SetAttribute("style", merged);
                                    }
                                }
                                ProcessNode(child, doc, section, options, para, listStack, fmt, cell, headerFooter, headingList);
                                para = null;
                            }
                            var id = element.GetAttribute("id");
                            if (!string.IsNullOrEmpty(id)) {
                                var paragraph = GetFirstGeneratedParagraph(section, cell, headerFooter, scopeMark) ?? AddParagraphInScope(section, cell, headerFooter);
                                WordBookmark.AddBookmark(paragraph, $"{element.TagName.ToLowerInvariant()}:{id}");
                            }
                            var generatedParagraphs = GetMaterializedContainerParagraphs(
                                element,
                                section,
                                cell,
                                headerFooter,
                                currentParagraph,
                                scopeMark);
                            List<WordTable> generatedTables = GetGeneratedTables(section, cell, headerFooter, scopeMark);
                            ApplyContainerFrameFromCss(element, generatedParagraphs, generatedTables);
                            ApplyContainerPageBreaksFromCss(element, generatedParagraphs, generatedTables);
                            break;
                        }
                    case "h1":
                    case "h2":
                    case "h3":
                    case "h4":
                    case "h5":
                    case "h6": {
                            int level = int.Parse(element.TagName.Substring(1));
                            WordParagraph paragraph;
                            if (options.SupportsHeadingNumbering && headingList != null) {
                                WordParagraph? insertionAnchor = null;
                                if (cell != null) {
                                    var cellParagraphs = cell.Paragraphs;
                                    insertionAnchor = cellParagraphs.LastOrDefault();
                                }
                                paragraph = insertionAnchor == null
                                    ? headingList.AddItem("", level - 1)
                                    : headingList.AddItemAfter("", level - 1, insertionAnchor);
                            } else {
                                paragraph = AddParagraphInScope(section, cell, headerFooter);
                            }
                            paragraph.Style = WordHeadingStyleMapper.GetHeadingStyleForLevel(level);
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            var props = ApplyParagraphStyleFromCss(paragraph, element);
                            PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            ApplyClassStyle(element, paragraph, options);
                            ApplyBidiIfPresent(element, paragraph);
                            AddBookmarkIfPresent(element, paragraph);
                            if (props.WhiteSpace.HasValue) {
                                fmt.WhiteSpace = props.WhiteSpace.Value;
                            }
                            foreach (var child in element.ChildNodes) {
                                // A Word heading's exported number is drawn again by the heading numbering.
                                if (options.SupportsHeadingNumbering &&
                                    child is IElement { LocalName: "span" } numberSpan &&
                                    numberSpan.ClassList.Contains(HtmlWordRoundTripMarkers.HeadingNumberClass)) {
                                    continue;
                                }
                                ProcessNode(child, doc, section, options, paragraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            ApplyParagraphFrameFromCss(paragraph, element);
                            ApplyPageBreakAfterFromCss(paragraph, element);
                            break;
                        }
                    case "p": {
                            var paragraph = AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            var props = ApplyParagraphStyleFromCss(paragraph, element);
                            PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            if (props.WhiteSpace.HasValue) {
                                fmt.WhiteSpace = props.WhiteSpace.Value;
                            }
                            ApplyClassStyle(element, paragraph, options);
                            ApplyBidiIfPresent(element, paragraph);
                            AddBookmarkIfPresent(element, paragraph);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, paragraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            ApplyParagraphFrameFromCss(paragraph, element);
                            ApplyPageBreakAfterFromCss(paragraph, element);
                            break;
                        }
                    case "dt": {
                            var paragraph = AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            var props = ApplyParagraphStyleFromCss(paragraph, element);
                            PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            if (props.WhiteSpace.HasValue) {
                                fmt.WhiteSpace = props.WhiteSpace.Value;
                            }
                            if (ApplyClassStyle(element, paragraph, options)) {
                                HtmlSemanticMetadata.MarkDefinitionListItem(paragraph, description: false);
                            } else {
                                paragraph.StyleId(HtmlSemanticStyleIds.DefinitionTerm);
                            }
                            ApplyBidiIfPresent(element, paragraph);
                            AddBookmarkIfPresent(element, paragraph);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, paragraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            ApplyParagraphFrameFromCss(paragraph, element);
                            ApplyPageBreakAfterFromCss(paragraph, element);
                            break;
                        }
                    case "dd": {
                            var paragraph = AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            var props = ApplyParagraphStyleFromCss(paragraph, element);
                            PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            if (props.WhiteSpace.HasValue) {
                                fmt.WhiteSpace = props.WhiteSpace.Value;
                            }
                            bool classStyled = ApplyClassStyle(element, paragraph, options);
                            if (classStyled) {
                                HtmlSemanticMetadata.MarkDefinitionListItem(paragraph, description: true);
                            } else {
                                paragraph.StyleId(HtmlSemanticStyleIds.DefinitionDescription);
                            }
                            ApplyBidiIfPresent(element, paragraph);
                            AddBookmarkIfPresent(element, paragraph);
                            // The semantic style id usually has no definition, so the indent shows the description.
                            // A class style, or a document definition of the semantic style, owns its own layout.
                            // The description indent goes on top of the indent the paragraph has from its style.
                            int descriptionIndent = doc.GetStyleIndentationBeforeTwips(paragraph.StyleId) + 720;
                            var currentIndent = checked((int?)(paragraph.IndentStart?.ToTwips())) ?? 0;
                            if (!classStyled && !doc.StyleExists(HtmlSemanticStyleIds.DefinitionDescription) && currentIndent < descriptionIndent) {
                                paragraph.IndentStart = global::OfficeIMO.OfficeLength.Points(descriptionIndent / 20D);
                            }
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, paragraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            ApplyParagraphFrameFromCss(paragraph, element);
                            ApplyPageBreakAfterFromCss(paragraph, element);
                            break;
                        }
                    case "blockquote": {
                            ScopeMark scopeMark = MarkScope(section, cell, headerFooter, includeTables: false);
                            var cite = element.GetAttribute("cite");
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            WordParagraph? firstPara = null;
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, firstPara, listStack, fmt, cell, headerFooter, headingList);
                                firstPara ??= GetFirstGeneratedParagraph(section, cell, headerFooter, scopeMark);
                            }
                            if (firstPara == null) {
                                firstPara = AddParagraphInScope(section, cell, headerFooter);
                            }
                            List<WordParagraph> generatedBlockquoteParagraphs = GetGeneratedParagraphs(section, cell, headerFooter, scopeMark);
                            string? quoteStyleId = doc.FindBuiltInStyleId("Quote");
                            // A Word border group's box carries its quotations' indent, so they don't add their own.
                            bool inBorderGroup = element.ParentElement?.ClassList.Contains(HtmlWordRoundTripMarkers.ParagraphBorderGroupClass) == true;
                            foreach (var para in generatedBlockquoteParagraphs) {
                                bool styled = options.PreferDocumentStyles && HasOwnStyle(para);
                                if (!styled && quoteStyleId != null) {
                                    para.StyleId(quoteStyleId);
                                    styled = true;
                                }
                                // A quote style owns the indent. Any other style the paragraph keeps, from a class
                                // or its own element, gets the quotation's 36pt on top of the style's own indent, so
                                // the style and the quote both survive. Authored CSS margins apply afterwards.
                                bool classStyled = ApplyClassStyle(element, para, options);
                                string? classStyleId = classStyled ? para.StyleId : null;
                                if (!inBorderGroup && para.BuiltInStyleId is not ("Quote" or "IntenseQuote")) {
                                    int styleIndent = doc.GetStyleIndentationBeforeTwips(para.StyleId);
                                    para.IndentStart = global::OfficeIMO.OfficeLength.Points((styleIndent + 720) / 20D);
                                }
                                HtmlSemanticMetadata.MarkBlockquote(para);
                                ApplyParagraphStyleFromCss(
                                    para,
                                    element,
                                    applyVerticalBoxSpacing: false);
                                // The class style outranks a style the CSS heuristics infer.
                                if (classStyleId != null && !string.Equals(para.StyleId, classStyleId, StringComparison.Ordinal)) {
                                    para.StyleId(classStyleId);
                                }
                                ApplyBidiIfPresent(element, para);
                                if (para == firstPara) {
                                    AddBookmarkIfPresent(element, para);
                                }
                            }
                            ApplyContainerFrameFromCss(
                                element,
                                generatedBlockquoteParagraphs,
                                applyContainerSpacing: false);
                            CssStyleMapper.CssProperties quoteBox = ParseElementBoxStyles(element);
                            ApplyParagraphBorderSpacing(
                                element,
                                generatedBlockquoteParagraphs,
                                0,
                                0,
                                quoteBox.PaddingTop ?? 0,
                                quoteBox.PaddingBottom ?? 0);
                            // Each paragraph already took the padding beside a quotation border as its w:space.
                            ApplyContainerVerticalSpacingFromCss(
                                element,
                                generatedBlockquoteParagraphs,
                                Array.Empty<WordTable>(),
                                topPaddingIsSpace: generatedBlockquoteParagraphs.Count > 0 &&
                                    IsBorderSpacePadding(element, generatedBlockquoteParagraphs[0], BlockBorderSide.Top),
                                bottomPaddingIsSpace: generatedBlockquoteParagraphs.Count > 0 &&
                                    IsBorderSpacePadding(element, generatedBlockquoteParagraphs[generatedBlockquoteParagraphs.Count - 1], BlockBorderSide.Bottom));
                            if (!string.IsNullOrEmpty(cite)) {
                                HtmlSemanticMetadata.SetBlockquoteCite(firstPara!, cite);
                                var noteRef = AddNoteReference(firstPara!, cite ?? string.Empty, options);
                                noteRef.CharacterStyleId(HtmlSemanticStyleIds.BlockquoteCite);
                                TryLinkNoteReference(noteRef, cite ?? string.Empty, options);
                            }
                            break;
                        }
                    case "svg": {
                            WordParagraph? svgParagraph = currentParagraph;
                            int cellParagraphCount = cell?.Paragraphs.Count ?? 0;
                            bool createdSvgParagraph = false;
                            if (svgParagraph == null && cell != null) {
                                svgParagraph = AddParagraphInScope(section, cell, headerFooter);
                                createdSvgParagraph = true;
                            }
                            if (!ProcessSvgElement(element, doc, section, options, svgParagraph, headerFooter) &&
                                createdSvgParagraph &&
                                cell != null &&
                                cell.Paragraphs.Count > cellParagraphCount) {
                                svgParagraph!.Remove();
                            }
                            break;
                        }
                    case "pre": {
                            ProcessPreformattedElement(element, doc, section, options, currentParagraph, cell, headerFooter);
                            break;
                        }
                    case "code": {
                            ProcessInlineCodeElement(element, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList);
                            break;
                        }
                    case "div" when IsExportedPageBorders(element): {
                            // Page borders belong to the Word section an exported section starts. A section read as a
                            // generic block starts none, so its border box draws nothing.
                            if (options.SectionTagHandling == WordHtmlSectionTagHandling.WordSection && cell == null && headerFooter == null) {
                                ApplyExportedPageBorders(element, section);
                            }
                            break;
                        }
                    case "div":
                    case "address":
                    case "dl": {
                            var fmt = formatting;
                            var divStyle = element.GetAttribute("style");
                            if (!string.IsNullOrWhiteSpace(divStyle)) {
                                ApplySpanStyles(element, ref fmt);
                                PreserveBlockBackgroundAsTextBackdrop(ref fmt, formatting);
                            }
                            ScopeMark scopeMark = MarkScope(section, cell, headerFooter);
                            WordParagraph? para = currentParagraph;
                            foreach (var child in element.ChildNodes) {
                                if (!string.IsNullOrWhiteSpace(divStyle) && child is IElement childElement) {
                                    ResolveComputedFontSizePixels(childElement);
                                    var merged = MergeStyles(divStyle, childElement);
                                    if (!string.IsNullOrEmpty(merged)) {
                                        childElement.SetAttribute("style", merged);
                                    }
                                }
                                bool startsOwnParagraph =
                                    child is IElement blockChild &&
                                    ShouldStartContainerChildParagraph(blockChild);
                                ScopeMark? childMark = !startsOwnParagraph && para == null
                                    ? MarkScope(section, cell, headerFooter, replaceableCellParagraphIsGenerated: false, includeTables: false)
                                    : null;
                                ProcessNode(
                                    child,
                                    doc,
                                    section,
                                    options,
                                    startsOwnParagraph ? null : para,
                                    listStack,
                                    fmt,
                                    cell,
                                    headerFooter,
                                    headingList);
                                if (startsOwnParagraph) {
                                    para = null;
                                } else if (childMark.HasValue) {
                                    para = GetLastGeneratedParagraph(section, cell, headerFooter, childMark.Value);
                                }
                            }
                            var generatedParagraphs = GetMaterializedContainerParagraphs(
                                element,
                                section,
                                cell,
                                headerFooter,
                                currentParagraph,
                                scopeMark);
                            List<WordTable> generatedTables = GetGeneratedTables(section, cell, headerFooter, scopeMark);
                            ApplyContainerFrameFromCss(element, generatedParagraphs, generatedTables);
                            ApplyContainerPageBreaksFromCss(element, generatedParagraphs, generatedTables);
                            ApplyContainerAlignment(element, generatedParagraphs);
                            break;
                        }
                    case "br": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            if (IsBlankBlockPlaceholder(element) && IsBlankParagraph(currentParagraph)) {
                                // The blank line takes the block's text size, as a typed blank line would.
                                if (GetReusableInitialRun(currentParagraph).Exists) {
                                    currentParagraph.CopyRunFormattingToParagraphMark();
                                }
                            } else {
                                currentParagraph.AddBreak();
                            }
                            break;
                        }
                    case "hr": {
                            var ruleParagraph = AddParagraphInScope(section, cell, headerFooter);
                            if (TryParseHorizontalRuleBorder(element, out var ruleStyle, out var ruleSize, out var ruleColor)) {
                                ruleParagraph.AddHorizontalLine(ruleStyle, ruleColor, ruleSize);
                            } else {
                                ruleParagraph.AddHorizontalLine();
                            }
                            break;
                        }
                    case "strong":
                    case "b": {
                            var fmt = formatting;
                            fmt.Bold = true;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "em":
                    case "i": {
                            var fmt = formatting;
                            fmt.Italic = true;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "u": {
                            var fmt = formatting;
                            fmt.Underline = true;
                            fmt.UnderlineStyle ??= WordUnderlineStyle.Single;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "s":
                    case "del": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            fmt.Strike = true;
                            ApplySpanStyles(element, ref fmt);
                            var runStart = CaptureTextRunStart(currentParagraph);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            if (string.Equals(element.TagName, "del", StringComparison.OrdinalIgnoreCase)) {
                                var runs = currentParagraph.GetRuns().ToList();
                                for (int i = FirstEmittedTextRunIndex(runStart, runs); i < runs.Count; i++) {
                                    runs[i].CharacterStyleId(HtmlSemanticStyleIds.DeletedText);
                                }
                            }
                            break;
                        }
                    case "ins": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            fmt.Underline = true;
                            fmt.UnderlineStyle ??= WordUnderlineStyle.Single;
                            ApplySpanStyles(element, ref fmt);
                            var runStart = CaptureTextRunStart(currentParagraph);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            var runs = currentParagraph.GetRuns().ToList();
                            for (int i = FirstEmittedTextRunIndex(runStart, runs); i < runs.Count; i++) {
                                runs[i].CharacterStyleId(HtmlSemanticStyleIds.InsertedText);
                            }
                            break;
                        }
                    case "mark" when element.ClassList.Contains(HtmlWordRoundTripMarkers.CommentRangeClass): {
                            // Exported commented text: Word keeps it as the comment's range, not as highlighted text.
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            // Only a range's first mark sets its start; later marks of a long range skip the run scan.
                            string[] pendingIds = PendingCommentRangeIds(element);
                            var runStart = pendingIds.Length > 0 ? CaptureTextRunStart(currentParagraph) : default;
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            if (pendingIds.Length > 0) RecordCommentRangeStart(pendingIds, currentParagraph, runStart);
                            break;
                        }
                    case "mark": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            fmt.Highlight = WordHighlightColor.Yellow;
                            fmt.PreserveHighlightOverBackground = !string.IsNullOrEmpty(formatting.BackgroundColorHex);
                            ApplySpanStyles(element, ref fmt);
                            var runStart = CaptureTextRunStart(currentParagraph);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            var runs = currentParagraph.GetRuns().ToList();
                            for (int i = FirstEmittedTextRunIndex(runStart, runs); i < runs.Count; i++) {
                                runs[i].CharacterStyleId(HtmlSemanticStyleIds.MarkedText);
                            }
                            break;
                        }
                    case "q": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            var open = currentParagraph.AddFormattedText(options.QuotePrefix, fmt.Bold ?? false, fmt.Italic ?? false, GetUnderlineValue(fmt) is { } underline ? WordTextFormattingMaps.ToOffice(underline) : null);
                            ApplyFormatting(open, fmt, options);
                            open.CharacterStyleId("HtmlQuote");
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            var close = currentParagraph.AddFormattedText(options.QuoteSuffix, fmt.Bold ?? false, fmt.Italic ?? false, GetUnderlineValue(fmt) is { } closeUnderline ? WordTextFormattingMaps.ToOffice(closeUnderline) : null);
                            ApplyFormatting(close, fmt, options);
                            close.CharacterStyleId("HtmlQuote");
                            break;
                        }
                    case "cite": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            fmt.Italic = true;
                            ApplySpanStyles(element, ref fmt);
                            var runStart = CaptureTextRunStart(currentParagraph);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            var runs = currentParagraph.GetRuns().ToList();
                            for (int i = FirstEmittedTextRunIndex(runStart, runs); i < runs.Count; i++) {
                                runs[i].CharacterStyleId("HtmlCite");
                            }
                            break;
                        }
                    case "dfn": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            fmt.Italic = true;
                            ApplySpanStyles(element, ref fmt);
                            var runStart = CaptureTextRunStart(currentParagraph);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            var runs = currentParagraph.GetRuns().ToList();
                            for (int i = FirstEmittedTextRunIndex(runStart, runs); i < runs.Count; i++) {
                                runs[i].CharacterStyleId("HtmlDfn");
                            }
                            break;
                        }
                    case "time": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            var dateTime = element.GetAttribute("datetime");
                            var runStart = CaptureTextRunStart(currentParagraph);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            var runs = currentParagraph.GetRuns().ToList();
                            for (int i = FirstEmittedTextRunIndex(runStart, runs); i < runs.Count; i++) {
                                runs[i].CharacterStyleId("HtmlTime");
                                HtmlSemanticMetadata.SetTimeDateTime(runs[i], dateTime);
                            }
                            break;
                        }
                    case "sup": {
                            var fmt = formatting;
                            fmt.Superscript = true;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "sub": {
                            var fmt = formatting;
                            fmt.Subscript = true;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "font": {
                            var fmt = formatting;
                            ApplyFontStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "small": {
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            if (!fmt.FontSize.HasValue) {
                                fmt.FontSize = 10;
                            }
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "big": {
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            if (!fmt.FontSize.HasValue) {
                                fmt.FontSize = 18;
                            }
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "kbd":
                    case "samp":
                    case "tt": {
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            var mono = WordFontResolver.Resolve("monospace");
                            if (!string.IsNullOrEmpty(mono)) {
                                fmt.FontFamily = mono;
                            }
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "var": {
                            var fmt = formatting;
                            fmt.Italic = true;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "nobr": {
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            fmt.WhiteSpace = WhiteSpaceMode.NoWrap;
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "ruby": {
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            if (TryProcessRubyElement(element, section, options, currentParagraph, fmt, cell, headerFooter)) {
                                break;
                            }
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "rb":
                    case "rt":
                    case "rp": {
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "span" when element.ClassList.Contains(HtmlWordRoundTripMarkers.TabClass): {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            currentParagraph.AddTab();
                            break;
                        }
                    case "span" when element.ClassList.Contains(HtmlWordRoundTripMarkers.PageBreakClass) &&
                        element.ChildElementCount == 0 && string.IsNullOrWhiteSpace(element.TextContent): {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            currentParagraph.AddBreak(WordBreakType.Page);
                            break;
                        }
                    case "span": {
                            if (element.ClassList.Contains(HtmlWordRoundTripMarkers.TabStopClass)) {
                                currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                                AddExportedTabStop(currentParagraph, element);
                            }
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            break;
                        }
                    case "abbr":
                    case "acronym": {
                            currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                            var title = element.GetAttribute("title");
                            var fmt = formatting;
                            ApplySpanStyles(element, ref fmt);
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                            }
                            if (!string.IsNullOrEmpty(title)) {
                                currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                                var fnRun = AddNoteReference(currentParagraph, title ?? string.Empty, options);
                                fnRun.CharacterStyleId("HtmlAbbr");
                                TryLinkNoteReference(fnRun, title ?? string.Empty, options);
                            }
                            break;
                        }
                    case "a": {
                            var href = element.GetAttribute("href");
                            var title = element.GetAttribute("title");
                            var target = element.GetAttribute("target");
                            var idAttr = element.GetAttribute("id");
                            var nameAttr = element.GetAttribute("name");
                            if (!string.IsNullOrEmpty(idAttr) || !string.IsNullOrEmpty(nameAttr)) {
                                currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                                AddBookmarkIfPresent(element, currentParagraph);
                            }
                            if (string.IsNullOrWhiteSpace(href)) {
                                var fmt = formatting;
                                ApplySpanStyles(element, ref fmt);
                                foreach (var child in element.ChildNodes) {
                                    ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                                }
                                break;
                            }

                            var normalizedHref = NormalizeHref(href!);
                            if (IsInvalidHref(normalizedHref, options)) {
                                var fmt = formatting;
                                ApplySpanStyles(element, ref fmt);
                                foreach (var child in element.ChildNodes) {
                                    ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                                }
                                break;
                            }

                            if (normalizedHref.StartsWith("#", StringComparison.Ordinal)) {
                                var anchor = normalizedHref.TrimStart('#');
                                if (string.IsNullOrEmpty(anchor)) {
                                    var fmt = formatting;
                                    ApplySpanStyles(element, ref fmt);
                                    foreach (var child in element.ChildNodes) {
                                        ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                                    }
                                    break;
                                }

                                if (string.Equals(anchor, "top", StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(anchor, "_top", StringComparison.OrdinalIgnoreCase)) {
                                    anchor = "_top";
                                    if (headerFooter == null) {
                                        _pendingTopBookmark = true;
                                    }
                                }

                                if (TryProcessNoteAnchor(anchor, section, options, ref currentParagraph, cell, headerFooter)) {
                                    break;
                                }

                                if (TryProcessCommentAnchor(anchor, element.GetAttribute("data-word-comment-id"), section, ref currentParagraph, cell, headerFooter)) {
                                    break;
                                }

                                anchor = ResolveBookmarkAnchor(anchor);

                                currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                                var fmtAnchor = formatting;
                                ApplySpanStyles(element, ref fmtAnchor);
                                WordParagraph linkParaAnchor;
                                if (element.ChildNodes.Length > 0) {
                                    var inlineContent = BuildLinkedInlineContent(element, doc, section, options,
                                        listStack, fmtAnchor, cell, headerFooter, headingList);
                                    linkParaAnchor = inlineContent.Count > 0
                                        ? WordConverterNodes.AddHyperlinkContent(currentParagraph!, inlineContent, anchor, tooltip: title ?? string.Empty, moveContent: true)
                                        : currentParagraph!.AddBookmarkLink(element.TextContent, anchor).Paragraph;
                                } else {
                                    linkParaAnchor = currentParagraph!.AddBookmarkLink(element.TextContent, anchor).Paragraph;
                                }

                                if (GetRunFontFamilyOption(options) is { } anchorFont) {
                                    linkParaAnchor.FontFamily(anchorFont);
                                }
                                var linkAnchor = linkParaAnchor.Hyperlink;
                                if (linkAnchor != null) {
                                    if (!string.IsNullOrEmpty(title)) {
                                        linkAnchor.Tooltip = title;
                                    }
                                    if (!string.IsNullOrEmpty(target)) {
                                        linkAnchor.TargetFrame = target;
                                    }
                                }
                                break;
                            }

                            if (!TryResolveHyperlinkUri(element, normalizedHref, out var resolvedUri)) {
                                var fmt = formatting;
                                ApplySpanStyles(element, ref fmt);
                                foreach (var child in element.ChildNodes) {
                                    ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                                }
                                break;
                            }

                            if (IsInvalidResolvedHref(resolvedUri, options)) {
                                var fmt = formatting;
                                ApplySpanStyles(element, ref fmt);
                                foreach (var child in element.ChildNodes) {
                                    ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                                }
                                break;
                            }

                            try {
                                currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                                var fmtExternal = formatting;
                                ApplySpanStyles(element, ref fmtExternal);
                                WordParagraph linkPara;
                                if (element.ChildNodes.Length > 0) {
                                    var inlineContent = BuildLinkedInlineContent(element, doc, section, options,
                                        listStack, fmtExternal, cell, headerFooter, headingList);
                                    linkPara = inlineContent.Count > 0
                                        ? WordConverterNodes.AddHyperlinkContent(currentParagraph!, inlineContent, resolvedUri, tooltip: title ?? string.Empty, moveContent: true)
                                        : currentParagraph!.AddHyperlink(element.TextContent, resolvedUri).Paragraph;
                                } else {
                                    linkPara = currentParagraph!.AddHyperlink(element.TextContent, resolvedUri).Paragraph;
                                }

                                if (GetRunFontFamilyOption(options) is { } linkFont) {
                                    linkPara.FontFamily(linkFont);
                                }
                                var link = linkPara.Hyperlink;
                                if (link != null) {
                                    if (!string.IsNullOrEmpty(title)) {
                                        link.Tooltip = title;
                                    }
                                    if (!string.IsNullOrEmpty(target)) {
                                        link.TargetFrame = target;
                                    }
                                }
                            } catch (Exception) {
                                var fmt = formatting;
                                ApplySpanStyles(element, ref fmt);
                                foreach (var child in element.ChildNodes) {
                                    ProcessNode(child, doc, section, options, currentParagraph, listStack, fmt, cell, headerFooter, headingList);
                                }
                            }
                            break;
                        }
                    case "ul":
                    case "menu":
                    case "dir":
                    case "ol": {
                            ProcessList(element, doc, section, options, listStack, cell, formatting, headerFooter);
                            break;
                        }
                    case "li": {
                            // An item outside a list is shown with a bullet; the ones beside it belong to the same list.
                            bool outsideList = listStack.Count == 0;
                            if (outsideList) {
                                INode? itemParent = element.Parent;
                                if (_looseItemList.List == null || !ReferenceEquals(_looseItemList.Parent, itemParent)) {
                                    _looseItemList = (itemParent, cell != null ? cell.AddList(WordListStyle.Bulleted)
                                        : headerFooter != null ? headerFooter.AddList(WordListStyle.Bulleted) : doc.AddList(WordListStyle.Bulleted));
                                }
                                listStack.Push(_looseItemList.List);
                            }
                            ProcessListItem((IHtmlListItemElement)element, doc, section, options, listStack, formatting, cell, headerFooter, insertionAnchor: null);
                            if (outsideList) listStack.Pop();
                            break;
                        }
                    case "table": {
                            ProcessTable((IHtmlTableElement)element, doc, section, options, listStack, cell, currentParagraph, headerFooter, formatting);
                            break;
                        }
                    case "figure": {
                            ProcessFigureElement(element, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList);
                            break;
                        }
                    case "img": {
                            WordParagraph? imageParagraph = currentParagraph;
                            bool createdCellParagraph = false;
                            if (imageParagraph == null && cell != null) {
                                imageParagraph = AddParagraphInScope(section, cell, headerFooter);
                                createdCellParagraph = true;
                            }
                            Func<int?>? resolveImageContainerWidthTwips = cell == null
                                ? null
                                : () => _tableCellContentWidths.TryGetValue(
                                        cell.Node(),
                                        out int? knownWidth)
                                    ? knownWidth
                                    : WordConverterNodes.EstimateCellContentWidthInDxa(doc, cell.Node());
                            if (cell == null && headerFooter != null) {
                                resolveImageContainerWidthTwips = () => Math.Max(1,
                                    (int)(section.PageSetup.Size.Width?.ToTwips() ?? WordPageSize.A4.Width.ToTwips())
                                    - (int)section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips()
                                    - (int)section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips());
                            }
                            ProcessImage(
                                (IHtmlImageElement)element,
                                doc,
                                options,
                                imageParagraph,
                                headerFooter,
                                resolveImageContainerWidthTwips);
                            if (createdCellParagraph &&
                                imageParagraph != null &&
                                cell!.Paragraphs.Count > 1 &&
                                IsReplaceableEmptyCellParagraph(imageParagraph)) {
                                imageParagraph.Remove();
                            }
                            break;
                        }
                    case "input":
                    case "select":
                    case "textarea":
                    case "meter":
                    case "progress": {
                            ProcessFormControl(element, section, options, currentParagraph, formatting, cell, headerFooter);
                            break;
                        }
                    case "label": {
                            if (IsRadioChoiceLabel(element)) {
                                foreach (var radio in element.QuerySelectorAll("input").Where(IsRadioInput)) {
                                    ProcessFormControl(radio, section, options, currentParagraph, formatting, cell, headerFooter);
                                }

                                break;
                            }

                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList);
                            }

                            break;
                        }
                    case "datalist": {
                            break;
                        }
                    case "script":
                    case "template": {
                            AddDiagnostic(options, "html-element-skipped", "HTML element content was skipped because it is not rendered as document content.", element.TagName.ToLowerInvariant());
                            break;
                        }
                    case "iframe":
                    case "object":
                    case "embed":
                    case "video":
                    case "audio":
                    case "canvas": {
                            AddDiagnostic(options, "html-embedded-content-skipped", "Embedded HTML content was skipped because it does not have a Word conversion contract.", element.TagName.ToLowerInvariant());
                            break;
                        }
                    case "style": {
                            break;
                        }
                    case "link": {
                            break;
                        }
                    default: {
                            foreach (var child in element.ChildNodes) {
                                ProcessNode(child, doc, section, options, currentParagraph, listStack, formatting, cell, headerFooter, headingList);
                            }
                            break;
                        }
                }
            } else if (node is IComment commentNode) {
                ProcessRawHtmlComment(commentNode, section, ref currentParagraph, cell, headerFooter, options);
            } else if (node is IText textNode) {
                var text = textNode.Text;
                if (string.IsNullOrEmpty(text)) {
                    return;
                }
                if (string.IsNullOrWhiteSpace(text)) {
                    if (currentParagraph == null) {
                        return;
                    }
                    var existing = currentParagraph.Text;
                    if (!string.IsNullOrEmpty(existing)) {
                        var last = existing[existing.Length - 1];
                        if (last == ' ' || last == '\u00A0') {
                            return;
                        }
                    }
                }
                if (currentParagraph == null) {
                    currentParagraph = AddParagraphInScope(section, cell, headerFooter);
                    ApplyLayeredParagraphDefaults(currentParagraph, textNode.ParentElement);
                }
                if (textNode.ParentElement != null) {
                    ApplyBidiIfPresent(textNode.ParentElement, currentParagraph);
                    var language = GetElementLanguage(textNode.ParentElement);
                    if (!string.IsNullOrWhiteSpace(language)) {
                        formatting.Language = language;
                    }
                }
                AddTextRun(currentParagraph, text, formatting, options);
            }
        }

        private static void ApplyExportedSectionMetadata(IElement element, WordSection section) {
            if (!IsExportedWordSectionElement(element)) {
                return;
            }

            // A new section starts as a copy of the one before it; its page borders come only from its own border box.
            // A section continued on the page draws no box: it shares the page's borders, which it copied.
            if (!element.ClassList.Contains("word-section-continued")) {
                section.Borders.Type = WordBorder.None;
            }
            // It also copies how the one before it started, so a later section always gets its own start.
            if (TryParseSectionStart(element.GetAttribute("data-section-start"), out var breakType)) {
                section.BreakType = breakType;
            } else if (!ReferenceEquals(section, section._document.Sections[0])) {
                section.BreakType = WordSectionBreakType.NextPage;
            }

            var pageSizeValue = element.GetAttribute("data-page-size");
            if (Enum.TryParse<WordPaperSize>(pageSizeValue, ignoreCase: true, out var pageSize) && pageSize != WordPaperSize.Unknown) {
                section.PageSetup.Size.PaperSize = pageSize;
            }

            var orientationValue = element.GetAttribute("data-page-orientation");
            if (TryParsePageOrientation(orientationValue, out var orientation)) {
                section.PageSetup.Orientation = orientation;
            }

            if (TryGetUInt32Attribute(element, "data-page-width-twips", out var width)) {
                section.PageSetup.Size.Width= ((width) is { } wordLength62092 ? global::OfficeIMO.OfficeLength.Points((wordLength62092) / 20D) : (global::OfficeIMO.OfficeLength?)null);
            }
            if (TryGetUInt32Attribute(element, "data-page-height-twips", out var height)) {
                section.PageSetup.Size.Height= ((height) is { } wordLength62251 ? global::OfficeIMO.OfficeLength.Points((wordLength62251) / 20D) : (global::OfficeIMO.OfficeLength?)null);
            }
            if (TryGetInt32Attribute(element, "data-margin-top-twips", out var top)) {
                section.PageSetup.Margins.Top = global::OfficeIMO.OfficeLength.Points((top) / 20D);
            }
            if (TryGetUInt32Attribute(element, "data-margin-right-twips", out var right)) {
                section.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points((right) / 20D);
            }
            if (TryGetInt32Attribute(element, "data-margin-bottom-twips", out var bottom)) {
                section.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points((bottom) / 20D);
            }
            if (TryGetUInt32Attribute(element, "data-margin-left-twips", out var left)) {
                section.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points((left) / 20D);
            }
        }

        private static bool TryParseSectionStart(string? value, out WordSectionBreakType breakType) {
            switch (value) {
                case "continuous": breakType = WordSectionBreakType.Continuous; return true;
                case "nextColumn": breakType = WordSectionBreakType.NextColumn; return true;
                case "oddPage": breakType = WordSectionBreakType.OddPage; return true;
                case "evenPage": breakType = WordSectionBreakType.EvenPage; return true;
                default: breakType = WordSectionBreakType.NextPage; return false;
            }
        }

        private static bool IsExportedWordSectionElement(IElement element) =>
            string.Equals(element.GetAttribute("data-word-section"), "1", StringComparison.OrdinalIgnoreCase) ||
            element.ClassList.Contains("word-section");

        private static bool TryGetUInt32Attribute(IElement element, string name, out uint value) {
            value = 0U;
            if (!uint.TryParse(element.GetAttribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)) {
                return false;
            }

            value = parsed;
            return true;
        }

        private static bool TryGetInt32Attribute(IElement element, string name, out int value) =>
            int.TryParse(element.GetAttribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out value);

        private static bool TryParsePageOrientation(string? value, out OfficePageOrientation orientation) {
            orientation = OfficePageOrientation.Portrait;
            if (string.Equals(value, "Landscape", StringComparison.OrdinalIgnoreCase)) {
                orientation = OfficePageOrientation.Landscape;
                return true;
            }

            return string.Equals(value, "Portrait", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>The markup of an <c>m:oMath</c> holding one math run of plain <paramref name="text"/>.</summary>
        private static string CreatePlainEquationXml(string text) {
            OfficeXmlNode paragraph = WordConverterNodes.CreateDetachedParagraph();
            OfficeXmlNode officeMath = paragraph.CreateElement(WordXml.M, "oMath");
            OfficeXmlNode run = officeMath.Append(officeMath.CreateElement(WordXml.M, "r"));
            OfficeXmlNode mathText = run.Append(run.CreateElement(WordXml.M, "t"));
            mathText.SetInnerText(text);
            return Encoding.UTF8.GetString(officeMath.OuterXml());
        }
    }
}
