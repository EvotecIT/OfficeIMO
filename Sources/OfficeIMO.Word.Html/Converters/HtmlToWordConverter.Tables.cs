using AngleSharp.Css.Parser;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
using SixColor = OfficeIMO.OfficeColor;
using System.Globalization;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private void ProcessTable(IHtmlTableElement tableElem, WordDocument doc, WordSection section, HtmlWordExportOptions options,
            Stack<WordList> listStack, WordTableCell? cell, WordParagraph? currentParagraph, WordHeaderFooter? headerFooter,
            TextFormatting inheritedFormatting) {
            int headRows = tableElem.Head?.Rows.Length ?? 0;
            int bodyRows = 0;
            foreach (var body in tableElem.Bodies) {
                bodyRows += body.Rows.Length;
            }
            int footRows = tableElem.Foot?.Rows.Length ?? 0;
            int rows = headRows + bodyRows + footRows;

            var caption = tableElem.Caption;
            if (caption != null) {
                ApplyCssToElement(caption);
            }
            ApplyCssToElement(tableElem);
            var tableFormatting = GetTableTextFormatting(tableElem, inheritedFormatting);

            int cols = DetermineTableColumnCount(tableElem, rows, options);
            ValidateTableLimit(options, rows, cols);
            WordParagraph? captionParagraph = null;
            if (caption != null && options.TableCaptionPosition == WordCaptionPosition.Above) {
                captionParagraph = cell != null ? AddParagraphInScope(section, cell, headerFooter)
                    : currentParagraph != null ? currentParagraph.AddParagraphAfterSelf()
                    : headerFooter != null ? headerFooter.AddParagraph("")
                    : section.AddParagraph("");
                captionParagraph.StyleId("Caption");
                var props = ApplyParagraphStyleFromCss(captionParagraph, caption);
                ApplyClassStyle(caption, captionParagraph, options);
                ApplyBidiIfPresent(caption, captionParagraph);
                AddBookmarkIfPresent(caption, captionParagraph);
                var fmt = GetTableTextFormatting(caption, tableFormatting);
                if (props.WhiteSpace.HasValue) {
                    fmt.WhiteSpace = props.WhiteSpace.Value;
                }
                foreach (var child in caption.ChildNodes) {
                    ProcessNode(child, doc, section, options, captionParagraph, listStack, fmt, cell, headerFooter);
                }
                // The caption's padding beside a border is that border's space, so the border must be drawn too.
                ApplyParagraphFrameFromCss(captionParagraph, caption);
            }

            WordTable wordTable;
            if (captionParagraph != null) {
                wordTable = captionParagraph.AddTableAfter(rows, cols, WordTableStyle.TableNormal);
            } else if (cell != null) {
                wordTable = cell.AddTable(rows, cols, WordTableStyle.TableNormal);
            } else if (currentParagraph != null) {
                wordTable = currentParagraph.AddTableAfter(rows, cols, WordTableStyle.TableNormal);
            } else if (headerFooter != null) {
                wordTable = headerFooter.AddTable(rows, cols, WordTableStyle.TableNormal);
            } else {
                wordTable = section.AddTable(rows, cols, WordTableStyle.TableNormal);
            }
            // Source HTML supplies table styling and header semantics independently of Word authoring defaults.
            wordTable.RepeatHeaderRow = false;
            wordTable.ConditionalFormattingFirstRow = tableElem.Head?.Rows.Length > 0 ||
                tableElem.Rows.FirstOrDefault()?.Cells.Any(sourceCell =>
                    sourceCell.TagName.Equals("th", StringComparison.OrdinalIgnoreCase)) == true;
            wordTable.SetLayoutSection(section);
            if (tableElem.ParentElement?.TagName.Equals("li", StringComparison.OrdinalIgnoreCase) == true) {
                WrapListItemTableForRoundTrip(wordTable);
            }
            string accessibleName = HtmlAccessibilitySemantics.GetAccessibleName(tableElem, includeTextFallback: false);
            if (!string.IsNullOrWhiteSpace(accessibleName)) {
                wordTable.Title = accessibleName.Trim();
            }
            string? titleAttribute = tableElem.GetAttribute("title");
            bool titleWasUsedAsName = !string.IsNullOrWhiteSpace(titleAttribute) &&
                                      string.Equals(accessibleName.Trim(), titleAttribute!.Trim(), StringComparison.Ordinal);
            string? accessibleDescription = new[] {
                tableElem.GetAttribute("aria-description"),
                tableElem.GetAttribute("summary"),
                titleWasUsedAsName ? null : titleAttribute,
            }.FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));
            if (!string.IsNullOrWhiteSpace(accessibleDescription)) {
                wordTable.Description = accessibleDescription!.Trim();
            }
            ApplyTableStyles(wordTable, tableElem);
            InitializeDefaultTableColumnWidths(wordTable, cols, doc, section, cell);
            ApplyColumnGroup(wordTable, tableElem, cols);
            Func<OfficeXmlNode, int, int, int?> estimateCellContentWidth =
                WordConverterNodes.CreateCellContentWidthEstimatorInDxa(doc, wordTable.Node());
            var occupied = new bool[rows, cols];
            int rIndex = 0;
            bool useRawSpanAttributes = options.MaxTableCells.HasValue;

            void HandleRows(IHtmlCollection<IHtmlTableRowElement> htmlRows) {
                var groupRowCount = htmlRows.Length;
                int localRowIndex = 0;
                foreach (var htmlRow in htmlRows) {
                    if (htmlRow.ParentElement is IElement rowGroup) ApplyCssToElement(rowGroup);
                    var groupFormatting = htmlRow.ParentElement is IElement group
                        ? GetTableTextFormatting(group, tableFormatting) : tableFormatting;
                    ApplyCssToElement(htmlRow);
                    var rowFormatting = GetTableTextFormatting(htmlRow, groupFormatting);
                    var wordRow = wordTable.Rows[rIndex];
                    ApplyRowStyles(wordRow, htmlRow);
                    int cIndex = 0;
                    foreach (var htmlCell in htmlRow.Cells) {
                        while (cIndex < cols && occupied[rIndex, cIndex]) {     
                            cIndex++;
                        }

                        ApplyCssToElement(htmlCell);
                        var wordCell = wordRow.Cells[cIndex];
                        int rowSpan = 1;
                        int colSpan = 1;
                        if (htmlCell is IHtmlTableCellElement htmlTableCell) {
                            rowSpan = GetHtmlRowSpan(htmlTableCell, useRawSpanAttributes);
                            colSpan = GetHtmlColumnSpan(htmlTableCell, useRawSpanAttributes);
                            if (rowSpan == 0) {
                                rowSpan = groupRowCount - localRowIndex;
                            }
                        }

                        rowSpan = Math.Max(1, rowSpan);
                        colSpan = Math.Max(1, colSpan);
                        rowSpan = Math.Min(rowSpan, rows - rIndex);
                        colSpan = Math.Min(colSpan, cols - cIndex);
                        var alignment = ApplyCellStyles(wordCell, htmlCell as IHtmlTableCellElement);
                        _tableCellContentWidths[wordCell.Node()] =
                            estimateCellContentWidth(wordCell.Node(), cIndex, colSpan);
                        if (wordCell.Paragraphs.Count == 1 && string.IsNullOrEmpty(wordCell.Paragraphs[0].Text)) {
                            wordCell.Paragraphs[0].Remove();
                        }

                        WordParagraph? innerParagraph = null;
                        var cellFormatting = GetTableTextFormatting(htmlCell, rowFormatting);
                        foreach (var child in htmlCell.ChildNodes) {
                            ProcessNode(child, doc, section, options, innerParagraph, listStack, cellFormatting, wordCell, headerFooter);
                            if (wordCell.Paragraphs.Count > 0) {
                                innerParagraph = wordCell.Paragraphs[wordCell.Paragraphs.Count - 1];
                            } else {
                                innerParagraph = null;
                            }
                        }

                        // Empty HTML cells still need a native paragraph. Without one,
                        // Word readers may pull preceding body text into the table.
                        if (wordCell.Paragraphs.Count == 0) wordCell.AddParagraph();

                        if (alignment.HasValue) {
                            // Cell alignment is inherited; a paragraph's own text-align wins.
                            foreach (var p in wordCell.Paragraphs) {
                                if (!_ownAlignmentParagraphs.Contains(p.Node())) p.Justification ??= alignment.Value;
                            }
                        } else if (htmlCell.TagName.Equals("th", StringComparison.OrdinalIgnoreCase)) {
                            foreach (var p in wordCell.Paragraphs) p.Alignment ??= OfficeAlignment.Center;
                        }

                        if (rowSpan > 1 || colSpan > 1) {
                            wordTable.MergeCells(rIndex, cIndex, rowSpan, colSpan);
                            for (int rr = rIndex; rr < rIndex + rowSpan && rr < rows; rr++) {
                                for (int cc = cIndex; cc < cIndex + colSpan && cc < cols; cc++) {
                                    if (rr == rIndex && cc == cIndex) {
                                        continue;
                                    }
                                    occupied[rr, cc] = true;
                                }
                            }
                        }

                        cIndex++;
                    }
                    if (_hiddenElements.Contains(htmlRow) && !_partlyHiddenElements.Contains(htmlRow)) HideContent(wordRow.Node());
                    rIndex++;
                    localRowIndex++;
                }
            }

            if (tableElem.Head != null) {
                var headerStartIndex = rIndex;
                HandleRows(tableElem.Head.Rows);
                for (int headerIndex = headerStartIndex; headerIndex < rIndex; headerIndex++) {
                    wordTable.Rows[headerIndex].RepeatHeaderRow = true;
                }
            }
            foreach (var body in tableElem.Bodies) {
                HandleRows(body.Rows);
            }
            if (tableElem.Foot != null) {
                HandleRows(tableElem.Foot.Rows);
                if (tableElem.Foot.Rows.Length > 0) {
                    wordTable.ConditionalFormattingLastRow = true;
                }
            }

            if (caption != null && options.TableCaptionPosition == WordCaptionPosition.Below) {
                WordParagraph captionParagraphBelow;
                if (cell != null) {
                    OfficeXmlNode trailingParagraph = wordTable.Node().NextSiblingNamed(WordXml.W, "p");
                    if (trailingParagraph.Exists) {
                        ClearSyntheticTableTrailingSpacing(trailingParagraph);
                    }
                    captionParagraphBelow = trailingParagraph.Exists
                        ? doc.ParagraphView(trailingParagraph)
                        : AddParagraphInScope(section, cell, headerFooter);
                } else if (headerFooter != null) {
                    captionParagraphBelow = headerFooter.AddParagraph("");
                } else {
                    OfficeXmlNode paragraph = wordTable.Node().InsertAfterSelf(WordConverterNodes.CreateDetachedParagraph(wordTable.Node()));
                    captionParagraphBelow = doc.ParagraphView(paragraph);
                }
                captionParagraphBelow.StyleId("Caption");
                var propsBelow = ApplyParagraphStyleFromCss(captionParagraphBelow, caption);
                ApplyClassStyle(caption, captionParagraphBelow, options);
                ApplyBidiIfPresent(caption, captionParagraphBelow);
                AddBookmarkIfPresent(caption, captionParagraphBelow);
                var fmtBelow = GetTableTextFormatting(caption, tableFormatting);
                if (propsBelow.WhiteSpace.HasValue) {
                    fmtBelow.WhiteSpace = propsBelow.WhiteSpace.Value;
                }
                foreach (var child in caption.ChildNodes) {
                    ProcessNode(child, doc, section, options, captionParagraphBelow, listStack, fmtBelow, cell, headerFooter);
                }
                ApplyParagraphFrameFromCss(captionParagraphBelow, caption);
            }
        }

        private static IEnumerable<IHtmlTableRowElement> GetAllRows(IHtmlTableElement tableElem) {
            if (tableElem.Head != null) {
                foreach (var r in tableElem.Head.Rows) yield return r;
            }
            foreach (var body in tableElem.Bodies) {
                foreach (var r in body.Rows) yield return r;
            }
            if (tableElem.Foot != null) {
                foreach (var r in tableElem.Foot.Rows) yield return r;
            }
        }

        private static void WrapListItemTableForRoundTrip(WordTable table) {
            OfficeXmlNode tableNode = table.Node();
            OfficeXmlNode parent = tableNode.Parent;
            OfficeXmlNode control = parent.CreateElement(WordXml.W, "sdt");
            OfficeXmlNode properties = control.Append(control.CreateElement(WordXml.W, "sdtPr"));
            OfficeXmlNode tag = properties.Append(properties.CreateElement(WordXml.W, "tag"));
            tag.SetAttribute(WordXml.W, "val", HtmlWordRoundTripMarkers.ListItemTableTag);
            control.Append(control.CreateElement(WordXml.W, "sdtContent"));
            control = parent.InsertBefore(control, tableNode);
            tableNode.Remove();
            // The table element itself moves, so the table object keeps its element.
            control.WChild("sdtContent").Append(tableNode);
        }

        private static void ApplyColumnGroup(WordTable wordTable, IHtmlTableElement tableElem, int cols) {
            var colElements = tableElem.QuerySelectorAll("col")
                .Where(col => ReferenceEquals(col.Closest("table"), tableElem)).ToArray();
            if (colElements.Length == 0) {
                return;
            }
            var widths = new List<WordTableWidth?>();
            foreach (var col in colElements) {
                string? width = null;
                var style = col.GetAttribute("style");
                var styleColText = style ?? string.Empty;
                if (!string.IsNullOrEmpty(style)) {
                    foreach (var part in styleColText.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                        var pieces = part.Split(new[] { ':' }, 2);
                        if (pieces.Length == 2 && pieces[0].Trim().Equals("width", StringComparison.OrdinalIgnoreCase)) {
                            width = pieces[1].Trim();
                            break;
                        }
                    }
                }
                width ??= col.GetAttribute("width");
                int span = 1;
                if (HtmlIntegerSemantics.TryParsePositiveInteger(col.GetAttribute("span"), out int sp) && sp > 1) {
                    span = sp;
                }

                WordTableWidth? preference = null;
                var widthText = width ?? string.Empty;
                if (widthText.Equals("auto", StringComparison.OrdinalIgnoreCase)) {
                    preference = WordTableWidth.Auto;
                } else if (TryParsePercentWidth(widthText, out int pctWidth)) {
                    preference = WordTableWidth.Percent(pctWidth / 50d);
                } else {
                    var decl = ParseInlineDeclaration($"margin-left:{widthText}");
                    if (TryConvertToTwip(decl.GetProperty("margin-left")?.RawValue, out int w) && w >= 0)
                        preference = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus((long)w * 635));
                }

                int remainingColumns = cols - widths.Count;
                if (remainingColumns <= 0) {
                    return;
                }

                int widthsToAdd = Math.Min(span, remainingColumns);
                for (int i = 0; i < widthsToAdd; i++) {
                    widths.Add(preference);
                }
            }

            if (widths.Count == cols) {
                wordTable.ColumnWidths = widths;
            }
        }

        private static bool TryParsePercentWidth(string value, out int width) {
            width = 0;
            if (string.IsNullOrWhiteSpace(value)) {
                return false;
            }
            var trimmed = value.Trim();
            if (!trimmed.EndsWith("%", StringComparison.Ordinal)) {
                return false;
            }
            var num = trimmed.TrimEnd('%');
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(num, NumberStyles.Float, CultureInfo.InvariantCulture, out double pct)) {
                return false;
            }
            if (double.IsNaN(pct) || double.IsInfinity(pct) || pct < 0 || pct > int.MaxValue / 50d) return false;
            width = checked((int)Math.Round(pct * 50, MidpointRounding.AwayFromZero));
            return true;
        }

        private void ApplyTableStyles(WordTable wordTable, IHtmlTableElement tableElem) {
            var style = tableElem.GetAttribute("style");
            var borderAttr = tableElem.GetAttribute("border");
            var alignAttr = tableElem.GetAttribute("align");
            var cellSpacingAttr = tableElem.GetAttribute("cellspacing");
            if (string.IsNullOrWhiteSpace(style) && string.IsNullOrWhiteSpace(borderAttr) && string.IsNullOrWhiteSpace(alignAttr) && string.IsNullOrWhiteSpace(cellSpacingAttr)) {
                return;
            }

            string? backgroundValue = null;
            string? marginLeft = null;
            string? marginRight = null;
            int? padTop = null, padRight = null, padBottom = null, padLeft = null;
            WordBorderStyle? tableBorderStyle = null;
            uint? tableBorderSize = null;
            SixColor tableBorderColor = default;
            var sideBorders = new Dictionary<TableBorderSide, (WordBorderStyle Style, uint Size, SixColor Color)>();
            bool borderSpecified = false;
            bool collapse = true;
            int? cellSpacing = null;

            if (!string.IsNullOrWhiteSpace(cellSpacingAttr) && TryParseTableCellSpacing(cellSpacingAttr!, htmlAttribute: true, out var attrSpacing)) {
                cellSpacing = attrSpacing;
            }

            if (!string.IsNullOrWhiteSpace(style)) {
                foreach (var part in (style ?? string.Empty).Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                    var pieces = part.Split(new[] { ':' }, 2);
                    if (pieces.Length != 2) {
                        continue;
                    }
                    var name = pieces[0].Trim().ToLowerInvariant();
                    var value = pieces[1].Trim();
                    switch (name) {
                        case "border":
                            if (TryParseBorder(value, out var bStyle, out var bSize, out var bColor)) {
                                tableBorderStyle = bStyle;
                                tableBorderSize = bSize;
                                tableBorderColor = bColor;
                                borderSpecified = true;
                            }
                            break;
                        case "border-left":
                        case "border-right":
                        case "border-top":
                        case "border-bottom":
                            if (TryGetBorderSide(name, out var side) && TryParseBorder(value, out var sideStyle, out var sideSize, out var sideColor)) {
                                sideBorders[side] = (sideStyle, sideSize, sideColor);
                            }
                            break;
                        case "background-color":
                            backgroundValue = value;
                            break;
                        case "border-collapse":
                            if (value.Equals("separate", StringComparison.OrdinalIgnoreCase)) {
                                collapse = false;
                            }
                            break;
                        case "border-spacing":
                            if (TryParseTableCellSpacing(value, htmlAttribute: false, out var spacing)) {
                                cellSpacing = spacing;
                            }
                            break;
                        case "margin":
                            ApplyMarginShorthand(value, ref marginLeft, ref marginRight);
                            break;
                        case "margin-left":
                            marginLeft = value;
                            break;
                        case "margin-right":
                            marginRight = value;
                            break;
                        case "width":
                            if (value.Equals("auto", StringComparison.OrdinalIgnoreCase)) {
                                wordTable.Width = WordTableWidth.Auto;
                            } else if (TryParsePercentWidth(value, out int pctWidth)) {
                                wordTable.Width = WordTableWidth.Percent(pctWidth / 50d);
                            } else {
                                var decl = ParseInlineDeclaration($"margin-left:{value}");
                                if (TryConvertToTwip(decl.GetProperty("margin-left")?.RawValue, out int w) && w >= 0) {
                                    wordTable.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus((long)w * 635));
                                }
                            }
                            break;
                        case "padding": {
                                var decl = ParseInlineDeclaration($"margin-left:{value}");
                                if (TryConvertToTwip(decl.GetProperty("margin-left")?.RawValue, out int p)) padTop = padRight = padBottom = padLeft = p;
                                break;
                            }
                        case "padding-top": {
                                var decl = ParseInlineDeclaration($"margin-left:{value}");
                                if (TryConvertToTwip(decl.GetProperty("margin-left")?.RawValue, out int pt)) padTop = pt;
                                break;
                            }
                        case "padding-right": {
                                var decl = ParseInlineDeclaration($"margin-left:{value}");
                                if (TryConvertToTwip(decl.GetProperty("margin-left")?.RawValue, out int pr)) padRight = pr;
                                break;
                            }
                        case "padding-bottom": {
                                var decl = ParseInlineDeclaration($"margin-left:{value}");
                                if (TryConvertToTwip(decl.GetProperty("margin-left")?.RawValue, out int pb)) padBottom = pb;
                                break;
                            }
                        case "padding-left": {
                                var decl = ParseInlineDeclaration($"margin-left:{value}");
                                if (TryConvertToTwip(decl.GetProperty("margin-left")?.RawValue, out int pl)) padLeft = pl;
                                break;
                            }
                    }
                }
            }

            var alignment = ResolveTableAlignment(alignAttr, marginLeft, marginRight);
            if (alignment.HasValue) {
                wordTable.Alignment = alignment.Value;
            }

            if (!borderSpecified && !string.IsNullOrWhiteSpace(borderAttr)) {
                if (TryParseBorderWidth(borderAttr + "px", out var bSize)) {
                    tableBorderStyle = WordBorderStyle.Single;
                    tableBorderSize = bSize;
                    tableBorderColor = SixColor.Black;
                    borderSpecified = true;
                }
            }

            if (borderSpecified && tableBorderStyle.HasValue && tableBorderSize != null) {
                if (collapse) {
                    wordTable.StyleDetails?.BordersForAllSides(tableBorderStyle.Value, global::OfficeIMO.OfficeLength.Points((tableBorderSize.Value) / 8D), tableBorderColor);
                } else {
                    var hex = tableBorderColor.ToRgbHex();
                    foreach (var row in wordTable.Rows) {
                        foreach (var cell in row.Cells) {
                            cell.Borders.LeftStyle = cell.Borders.RightStyle = cell.Borders.TopStyle = cell.Borders.BottomStyle = tableBorderStyle;
                            cell.Borders.LeftSize = cell.Borders.RightSize = cell.Borders.TopSize = cell.Borders.BottomSize = WordBorderLengths.FromSize(tableBorderSize);
                            cell.Borders.LeftColorValue = cell.Borders.RightColorValue = cell.Borders.TopColorValue = cell.Borders.BottomColorValue = hex;
                        }
                    }
                }
            }

            if (sideBorders.Count > 0) {
                var hasTop = sideBorders.TryGetValue(TableBorderSide.Top, out var top);
                var hasBottom = sideBorders.TryGetValue(TableBorderSide.Bottom, out var bottom);
                var hasLeft = sideBorders.TryGetValue(TableBorderSide.Left, out var left);
                var hasRight = sideBorders.TryGetValue(TableBorderSide.Right, out var right);
                wordTable.StyleDetails?.CustomBorders(
                    topStyle: hasTop ? top.Style : null,
                    topSize: hasTop ? global::OfficeIMO.OfficeLength.Points(top.Size / 8D) : (global::OfficeIMO.OfficeLength?)null,
                    topColor: hasTop ? top.Color : null,
                    bottomStyle: hasBottom ? bottom.Style : null,
                    bottomSize: hasBottom ? global::OfficeIMO.OfficeLength.Points(bottom.Size / 8D) : (global::OfficeIMO.OfficeLength?)null,
                    bottomColor: hasBottom ? bottom.Color : null,
                    leftStyle: hasLeft ? left.Style : null,
                    leftSize: hasLeft ? global::OfficeIMO.OfficeLength.Points(left.Size / 8D) : (global::OfficeIMO.OfficeLength?)null,
                    leftColor: hasLeft ? left.Color : null,
                    rightStyle: hasRight ? right.Style : null,
                    rightSize: hasRight ? global::OfficeIMO.OfficeLength.Points(right.Size / 8D) : (global::OfficeIMO.OfficeLength?)null,
                    rightColor: hasRight ? right.Color : null);
            }

            if (backgroundValue != null) {
                string? ancestorBackdrop = ResolveAncestorBlockBackground(tableElem);
                CssStyleMapper.CssProperties parsedBackground =
                    ParseTableBackground(backgroundValue);
                foreach (var row in wordTable.Rows) {
                    foreach (var cell in row.Cells) {
                        ApplyTableBackground(cell, parsedBackground, ancestorBackdrop);
                    }
                }
            }

            var styleDetails = wordTable.StyleDetails;
            if (styleDetails != null) {
                if (padTop != null) styleDetails.MarginDefaultTop = global::OfficeIMO.OfficeLength.Points((padTop.Value) / 20D);
                if (padBottom != null) styleDetails.MarginDefaultBottom = global::OfficeIMO.OfficeLength.Points((padBottom.Value) / 20D);
                if (padLeft != null) styleDetails.MarginDefaultLeft = global::OfficeIMO.OfficeLength.Points((padLeft.Value) / 20D);
                if (padRight != null) styleDetails.MarginDefaultRight = global::OfficeIMO.OfficeLength.Points((padRight.Value) / 20D);
                if (cellSpacing != null) styleDetails.CellSpacing = global::OfficeIMO.OfficeLength.Points((cellSpacing.Value) / 20D);
            }
        }

        private static bool TryParseTableCellSpacing(string value, bool htmlAttribute, out int twips) {
            twips = 0;
            if (string.IsNullOrWhiteSpace(value)) {
                return false;
            }

            var token = value.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault();
            if (string.IsNullOrWhiteSpace(token)) {
                return false;
            }

            if (htmlAttribute && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out double pixels)) {
                if (pixels < 0) {
                    return false;
                }

                return TryRoundTableCellSpacingTwips(pixels * 15, out twips);
            }

            var decl = ParseInlineDeclaration($"margin-left:{token}");
            if (TryConvertToTwipAllowNegative(decl.GetProperty("margin-left")?.RawValue, out twips)) {
                return twips >= 0 && twips <= short.MaxValue;
            }

            return TryParseTableCellSpacingLengthLiteral(token, out twips);
        }

        private static bool TryParseTableCellSpacingLengthLiteral(string token, out int twips) {
            twips = 0;
            var value = token.Trim().ToLowerInvariant();
            if (value == "0") {
                return true;
            }

            (string Unit, double TwipsPerUnit)[] units = {
                ("rem", _renderDevice.FontSize * 15),
                ("em", _renderDevice.FontSize * 15),
                ("px", 15),
                ("pt", 20),
                ("cm", 1440 / 2.54),
                ("mm", 1440 / 25.4),
                ("in", 1440),
                ("pc", 240),
                ("q", 1440 / 101.6),
            };

            foreach (var (unit, twipsPerUnit) in units) {
                if (!value.EndsWith(unit, StringComparison.Ordinal)) {
                    continue;
                }

                var numberText = value.Substring(0, value.Length - unit.Length);
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(numberText, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) || number < 0) {
                    return false;
                }

                return TryRoundTableCellSpacingTwips(number * twipsPerUnit, out twips);
            }

            return false;
        }

        private static bool TryRoundTableCellSpacingTwips(double value, out int twips) {
            twips = 0;
            if (double.IsNaN(value) || double.IsInfinity(value) || value < 0 || value > short.MaxValue) {
                return false;
            }

            twips = (int)Math.Round(value);
            return twips <= short.MaxValue;
        }

        private static void ApplyMarginShorthand(string value, ref string? marginLeft, ref string? marginRight) {
            var parts = value.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 1) {
                marginLeft = parts[0];
                marginRight = parts[0];
            } else if (parts.Length == 2) {
                marginLeft = parts[1];
                marginRight = parts[1];
            } else if (parts.Length == 3) {
                marginLeft = parts[1];
                marginRight = parts[1];
            } else if (parts.Length >= 4) {
                marginRight = parts[1];
                marginLeft = parts[3];
            }
        }

        private static OfficeHorizontalAlignment? ResolveTableAlignment(string? alignAttr, string? marginLeft, string? marginRight) {
            if (!string.IsNullOrWhiteSpace(alignAttr)) {
                var attr = alignAttr!.Trim().ToLowerInvariant();
                if (attr == "center" || attr == "middle") {
                    return OfficeHorizontalAlignment.Center;
                }
                if (attr == "right") {
                    return OfficeHorizontalAlignment.Right;
                }
                if (attr == "left") {
                    return OfficeHorizontalAlignment.Left;
                }
            }

            bool leftAuto = IsCssAuto(marginLeft);
            bool rightAuto = IsCssAuto(marginRight);
            if (leftAuto && rightAuto) {
                return OfficeHorizontalAlignment.Center;
            }
            if (leftAuto) {
                return OfficeHorizontalAlignment.Right;
            }
            if (rightAuto) {
                return OfficeHorizontalAlignment.Left;
            }

            return null;
        }

        private static bool IsCssAuto(string? value) =>
            string.Equals(value?.Trim(), "auto", StringComparison.OrdinalIgnoreCase);

        private void ApplyRowStyles(WordTableRow row, IHtmlTableRowElement htmlRow) {
            var style = htmlRow.GetAttribute("style");
            if (string.IsNullOrWhiteSpace(style)) {
                return;
            }

            // A row's CSS height is a minimum, as Word's at-least row height is; the winning declaration
            // decides, so a later auto or 0 leaves the row without one.
            if (TryGetInlineProperty(style, "height", IsValidCssRowHeight, out string heightValue)) {
                var decl = ParseInlineDeclaration($"height:{heightValue}");
                row.MinimumHeight = TryConvertToTwip(decl.GetProperty("height")?.RawValue, out int twips) && twips > 0
                    ? global::OfficeIMO.OfficeLength.Points(twips / 20D)
                    : null;
            }

            string? backgroundValue = null;
            WordBorderStyle? borderStyle = null;
            uint? borderSize = null;
            SixColor borderColor = default;
            var sideBorders = new Dictionary<TableBorderSide, (WordBorderStyle Style, uint Size, SixColor Color)>();

            foreach (var part in (style ?? string.Empty).Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                var pieces = part.Split(new[] { ':' }, 2);
                if (pieces.Length != 2) {
                    continue;
                }
                var name = pieces[0].Trim().ToLowerInvariant();
                var value = pieces[1].Trim();
                switch (name) {
                    case "background-color":
                        backgroundValue = value;
                        break;
                    case "border":
                        if (TryParseBorder(value, out var bStyle, out var bSize, out var bColor)) {
                            borderStyle = bStyle;
                            borderSize = bSize;
                            borderColor = bColor;
                        }
                        break;
                    case "border-left":
                    case "border-right":
                    case "border-top":
                    case "border-bottom":
                        if (TryGetBorderSide(name, out var side) && TryParseBorder(value, out var sideStyle, out var sideSize, out var sideColor)) {
                            sideBorders[side] = (sideStyle, sideSize, sideColor);
                        }
                        break;
                }
            }

            string? ancestorBackdrop = backgroundValue == null
                ? null
                : ResolveAncestorBlockBackground(htmlRow);
            CssStyleMapper.CssProperties? parsedBackground = backgroundValue == null
                ? null
                : ParseTableBackground(backgroundValue);
            foreach (var cell in row.Cells) {
                if (parsedBackground != null) {
                    ApplyTableBackground(
                        cell,
                        parsedBackground,
                        ancestorBackdrop);
                }
                if (borderStyle != null && borderSize != null) {
                    cell.Borders.LeftStyle = cell.Borders.RightStyle = cell.Borders.TopStyle = cell.Borders.BottomStyle = borderStyle;
                    cell.Borders.LeftSize = cell.Borders.RightSize = cell.Borders.TopSize = cell.Borders.BottomSize = WordBorderLengths.FromSize(borderSize);
                    var hex = borderColor.ToRgbHex();
                    cell.Borders.LeftColorValue = cell.Borders.RightColorValue = cell.Borders.TopColorValue = cell.Borders.BottomColorValue = hex;
                }
                foreach (var sideBorder in sideBorders) {
                    ApplyCellBorder(cell, sideBorder.Key, sideBorder.Value.Style, sideBorder.Value.Size, sideBorder.Value.Color);
                }
            }
        }

        // Text set on its side in a cell is Word's vertical cell text direction; horizontal-tb is Word's default.
        private static bool TryMapCellTextDirection(string value, out WordTextDirection? direction) {
            direction = null;
            switch (value.Trim().ToLowerInvariant()) {
                case "horizontal-tb":
                    return true;
                case "vertical-rl":
                case "sideways-rl":
                    direction = WordTextDirection.TopToBottomRightToLeft;
                    return true;
                case "vertical-lr":
                    direction = WordTextDirection.TopToBottomLeftToRightRotated;
                    return true;
                case "sideways-lr":
                    direction = WordTextDirection.BottomToTopLeftToRight;
                    return true;
                default:
                    return false;
            }
        }

        private WordParagraphAlignment? ApplyCellStyles(WordTableCell cell, IHtmlTableCellElement htmlCell) {
            if (htmlCell == null) {
                return null;
            }
            var style = htmlCell.GetAttribute("style");
            var borderAttr = htmlCell.GetAttribute("border");
            var alignAttr = htmlCell.GetAttribute("align");
            var verticalAlignAttr = htmlCell.GetAttribute("valign");
            if (string.IsNullOrWhiteSpace(style) && string.IsNullOrWhiteSpace(borderAttr) && string.IsNullOrWhiteSpace(alignAttr) && string.IsNullOrWhiteSpace(verticalAlignAttr)) {
                return null;
            }

            WordParagraphAlignment? alignment = null;
            bool borderSet = false;
            string? backgroundValue = null;
            ApplyTableCellPadding(cell, htmlCell);
            // The winning declaration decides, with its priority marker removed.
            if (TryGetInlineProperty(style, "writing-mode", IsValidCssWritingMode, out string writingMode) &&
                TryMapCellTextDirection(writingMode, out WordTextDirection? textDirection)) {
                cell.TextDirection = textDirection;
            }
            if (TryMapTableCellVerticalAlignment(verticalAlignAttr, out var attrVerticalAlignment)) {
                cell.VerticalAlignment = attrVerticalAlignment;
            }

            if (!string.IsNullOrWhiteSpace(style)) {
                var styleText = style!;
                foreach (var part in styleText.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                    var pieces = part.Split(new[] { ':' }, 2);
                    if (pieces.Length != 2) {
                        continue;
                    }
                    var name = pieces[0].Trim().ToLowerInvariant();
                    var value = pieces[1].Trim();
                    switch (name) {
                        case "background-color":
                            backgroundValue = value;
                            break;
                        case "width":
                            if (value.Equals("auto", StringComparison.OrdinalIgnoreCase)) {
                                cell.Width = WordTableWidth.Auto;
                            } else if (TryParsePercentWidth(value, out int pctWidth)) {
                                cell.Width = WordTableWidth.Percent(pctWidth / 50d);
                            } else {
                                var decl = ParseInlineDeclaration($"margin-left:{value}");
                                if (TryConvertToTwip(decl.GetProperty("margin-left")?.RawValue, out int w) && w >= 0) {
                                    cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus((long)w * 635));
                                }
                            }
                            break;
                        case "border":
                            if (TryParseBorder(value, out var bStyle, out var bSize, out var bColor)) {
                                cell.Borders.LeftStyle = cell.Borders.RightStyle = cell.Borders.TopStyle = cell.Borders.BottomStyle = bStyle;
                                cell.Borders.LeftSize = cell.Borders.RightSize = cell.Borders.TopSize = cell.Borders.BottomSize = WordBorderLengths.FromSize(bSize);
                                var hex = bColor.ToRgbHex();
                                cell.Borders.LeftColorValue = cell.Borders.RightColorValue = cell.Borders.TopColorValue = cell.Borders.BottomColorValue = hex;
                                borderSet = true;
                            }
                            break;
                        case "border-left":
                        case "border-right":
                        case "border-top":
                        case "border-bottom":
                            if (TryGetBorderSide(name, out var side) && TryParseBorder(value, out var sideStyle, out var sideSize, out var sideColor)) {
                                ApplyCellBorder(cell, side, sideStyle, sideSize, sideColor);
                                borderSet = true;
                            }
                            break;
                        case "text-align":
                            if (TryMapTextAlign(value, GetBidiFromDir(htmlCell), out var mappedAlignment)) {
                                alignment = mappedAlignment;
                            }
                            break;
                        case "vertical-align":
                            if (TryMapTableCellVerticalAlignment(value, out var verticalAlignment)) {
                                cell.VerticalAlignment = verticalAlignment;
                            }
                            break;
                    }
                }
            }
            if (backgroundValue != null) {
                ApplyTableBackground(
                    cell,
                    ParseTableBackground(backgroundValue),
                    ResolveAncestorBlockBackground(htmlCell));
            }

            if (alignment == null && !string.IsNullOrWhiteSpace(alignAttr)) {
                var align = (alignAttr ?? string.Empty).Trim().ToLowerInvariant();
                alignment = align switch {
                    "center" => WordParagraphAlignment.Center,
                    "right" => WordParagraphAlignment.Right,
                    "justify" => WordParagraphAlignment.Both,
                    "left" => WordParagraphAlignment.Left,
                    _ => alignment
                };
            }

            if (!borderSet && !string.IsNullOrWhiteSpace(borderAttr)) {
                if (TryParseBorderWidth(borderAttr + "px", out var bSize)) {
                    cell.Borders.LeftStyle = cell.Borders.RightStyle = cell.Borders.TopStyle = cell.Borders.BottomStyle = WordBorderStyle.Single;
                    cell.Borders.LeftSize = cell.Borders.RightSize = cell.Borders.TopSize = cell.Borders.BottomSize = WordBorderLengths.FromSize(bSize);
                    cell.Borders.LeftColorValue = cell.Borders.RightColorValue = cell.Borders.TopColorValue = cell.Borders.BottomColorValue = "000000";
                }
            }
            return alignment;
        }

        private static bool TryMapTableCellVerticalAlignment(string? value, out OfficeTextVerticalAlignment alignment) {
            alignment = OfficeTextVerticalAlignment.Top;
            var normalized = value?.Trim().ToLowerInvariant();
            switch (normalized) {
                case "top":
                    alignment = OfficeTextVerticalAlignment.Top;
                    return true;
                case "middle":
                case "center":
                    alignment = OfficeTextVerticalAlignment.Center;
                    return true;
                case "bottom":
                    alignment = OfficeTextVerticalAlignment.Bottom;
                    return true;
                default:
                    return false;
            }
        }

        private enum TableBorderSide {
            Left,
            Right,
            Top,
            Bottom
        }

        private static bool TryGetBorderSide(string propertyName, out TableBorderSide side) {
            switch (propertyName.ToLowerInvariant()) {
                case "border-left":
                    side = TableBorderSide.Left;
                    return true;
                case "border-right":
                    side = TableBorderSide.Right;
                    return true;
                case "border-top":
                    side = TableBorderSide.Top;
                    return true;
                case "border-bottom":
                    side = TableBorderSide.Bottom;
                    return true;
                default:
                    side = TableBorderSide.Left;
                    return false;
            }
        }

        private static void ApplyCellBorder(WordTableCell cell, TableBorderSide side, WordBorderStyle style, uint size, SixColor color) {
            var hex = color.ToRgbHex();
            switch (side) {
                case TableBorderSide.Left:
                    cell.Borders.LeftStyle = style;
                    cell.Borders.LeftSize = WordBorderLengths.FromSize(size);
                    cell.Borders.LeftColorValue = hex;
                    break;
                case TableBorderSide.Right:
                    cell.Borders.RightStyle = style;
                    cell.Borders.RightSize = WordBorderLengths.FromSize(size);
                    cell.Borders.RightColorValue = hex;
                    break;
                case TableBorderSide.Top:
                    cell.Borders.TopStyle = style;
                    cell.Borders.TopSize = WordBorderLengths.FromSize(size);
                    cell.Borders.TopColorValue = hex;
                    break;
                case TableBorderSide.Bottom:
                    cell.Borders.BottomStyle = style;
                    cell.Borders.BottomSize = WordBorderLengths.FromSize(size);
                    cell.Borders.BottomColorValue = hex;
                    break;
            }
        }

        private static bool TryParseBorder(
            string value,
            out WordBorderStyle style,
            out uint size,
            out SixColor color) =>
            TryParseBorder(value, out style, out size, out color, out _);

        private static bool TryParseBorder(
            string value,
            out WordBorderStyle style,
            out uint size,
            out SixColor color,
            out bool hasExplicitStyle) {
            string[] tokens = SplitBorderTokens(value).ToArray();
            string normalized = string.Join(" ", tokens.Select(_ => _.Trim() == "0" ? "0px" : _));
            if (!TryParseBorderTokens(normalized, out style, out size, out color, out hasExplicitStyle, out _, out bool hasExplicitWidth)) {
                return false;
            }
            if (tokens.Any(_ => TryParseRawBlockBorderWidth(_, out double width) && width == 0)) {
                // A zero-width border draws nothing, whatever its style, and still replaces an earlier border.
                style = WordBorderStyle.None;
                size = 0U;
                return true;
            }
            if (hasExplicitWidth) {
                // A CSS border width spans every line and gap of a compound Word border.
                size = WordBorderCss.ToLineEighths(style, size);
            }
            return true;
        }

        /// <summary>
        /// Parses a CSS border shorthand. The size is the whole CSS width in eighths of a point,
        /// not yet converted to the width of one Word border line.
        /// </summary>
        private static bool TryParseBorderTokens(
            string value,
            out WordBorderStyle style,
            out uint size,
            out SixColor color,
            out bool hasExplicitStyle,
            out bool hasExplicitColor,
            out bool hasExplicitWidth) {
            style = WordBorderStyle.Single;
            size = 4U;
            color = SixColor.Black;
            hasExplicitStyle = false;
            bool found = false;
            hasExplicitWidth = false;
            hasExplicitColor = false;
            foreach (var part in SplitBorderTokens(value)) {
                var token = part.Trim().ToLowerInvariant();
                if (TryParseBorderWidth(token, out var s)) {
                    if (hasExplicitWidth) {
                        return false;
                    }
                    size = s;
                    hasExplicitWidth = true;
                    found = true;
                } else if (WordBorderCss.TryParseCssStyle(token, out WordBorderStyle tokenStyle)) {
                    if (hasExplicitStyle) {
                        return false;
                    }
                    style = tokenStyle;
                    hasExplicitStyle = true;
                    found = true;
                } else {
                    var hex = NormalizeColor(token);
                    if (hex == null || hasExplicitColor) {
                        return false;
                    }
                    color = SixColor.Parse("#" + hex);
                    hasExplicitColor = true;
                    found = true;
                }
            }
            return found;
        }

        private static IEnumerable<string> SplitBorderTokens(string value) {
            int tokenStart = -1;
            int parenthesisDepth = 0;
            for (int index = 0; index < value.Length; index++) {
                char character = value[index];
                if (character == '(') {
                    parenthesisDepth++;
                } else if (character == ')' && parenthesisDepth > 0) {
                    parenthesisDepth--;
                }

                if (char.IsWhiteSpace(character) && parenthesisDepth == 0) {
                    if (tokenStart >= 0) {
                        yield return value.Substring(tokenStart, index - tokenStart);
                        tokenStart = -1;
                    }
                } else if (tokenStart < 0) {
                    tokenStart = index;
                }
            }

            if (tokenStart >= 0) {
                yield return value.Substring(tokenStart);
            }
        }

        private static bool TryParseBorderWidth(string token, out uint size) {
            size = 0;
            var raw = token.Trim().ToLowerInvariant();
            if (raw.EndsWith("px") &&
                OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(raw.Substring(0, raw.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out double px)) {
                size = (uint)Math.Max(1, Math.Round(px * 6));
                return true;
            }
            if (raw.EndsWith("pt") &&
                OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(raw.Substring(0, raw.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out double pt)) {
                size = (uint)Math.Max(1, Math.Round(pt * 8));
                return true;
            }
            return false;
        }
    }
}
