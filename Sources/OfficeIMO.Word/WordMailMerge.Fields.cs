using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using System.Text;
using System.Text.RegularExpressions;
using System.Globalization;

namespace OfficeIMO.Word {
    public static partial class WordMailMerge {
        private static readonly Regex MailMergeControlFieldTypePattern = new Regex(
            @"^\s*(?<field>IF|NEXTIF|SKIPIF|NEXT|MERGEREC|MERGESEQ)(?=\s|$|"")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));
        private static readonly Regex MergeFieldTypePattern = new Regex(
            @"^\s*MERGEFIELD(?:\s|$)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        private static void ReplaceMergeFields(OfficeXmlNode root, IDictionary<string, string> values, bool removeFields) {
            ReplaceMergeFields(root, MergeRecordContext.ForValues(values), removeFields, null);
        }

        private static void ReplaceMergeFields(OfficeXmlNode root, MergeRecordContext context, bool removeFields, List<WordMailMergeFieldResult>? results) {
            var consumed = new HashSet<ComplexFieldFrame>();
            foreach (MergeFieldOccurrence occurrence in DiscoverMergeFieldOccurrences(root).OrderBy(item => item.Order)) {
                if (context.StopRequested) return;
                if (occurrence.ComplexField != null && consumed.Contains(occurrence.ComplexField)) continue;
                if (occurrence.ControlKeyword != null) {
                    ExecuteControlField(occurrence, context, removeFields, results, consumed);
                } else if (occurrence.SimpleField.Exists && occurrence.MalformedMessage != null) {
                    ReportMalformedMergeField(
                        results,
                        occurrence.SimpleField.WAttr("instr") ?? string.Empty,
                        occurrence.MalformedMessage);
                } else if (occurrence.SimpleField.Exists) {
                    ReplaceSimpleMergeField(occurrence.SimpleField, context, removeFields, results);
                } else if (occurrence.MalformedMessage != null) {
                    ReportMalformedMergeField(results, occurrence.ComplexField!.Instruction.ToString(), occurrence.MalformedMessage);
                } else {
                    ReplaceComplexFieldRuns(occurrence.ComplexField!, context, removeFields, results);
                }
            }
        }

        private static void ReplaceSimpleMergeField(OfficeXmlNode simpleField, MergeRecordContext context, bool removeFields, List<WordMailMergeFieldResult>? results) {
            string instruction = simpleField.WAttr("instr") ?? string.Empty;
            string? name = TryGetMergeFieldName(instruction);
            if (name == null) {
                ReportMalformedMergeField(results, instruction, "A simple MERGEFIELD instruction could not be parsed as a named field.");
                return;
            }
            if (!TryResolveMergeValue(context, name, instruction, results, out string formattedValue)) return;

            WriteSimpleFieldValue(simpleField, formattedValue, removeFields);
            AddMergeResult(results, name, instruction, WordMailMergeFieldStatus.Merged, formattedValue, "Merge field '" + name + "' was updated.");
        }

        /// <summary>Reads and formats a merge value from the current record, reporting a missing value or unsupported formatting.</summary>
        private static bool TryResolveMergeValue(MergeRecordContext context, string name, string instruction, List<WordMailMergeFieldResult>? results, out string formattedValue) {
            formattedValue = string.Empty;
            if (!context.TryGetValue(name, out string value)) {
                AddMergeResult(results, name, instruction, WordMailMergeFieldStatus.MissingValue, null, "Merge field '" + name + "' has no supplied value.");
                return false;
            }
            if (!TryFormatMergeValue(instruction, value, out formattedValue, out string formatMessage)) {
                AddMergeResult(results, name, instruction, WordMailMergeFieldStatus.UnsupportedFormatting, null, formatMessage);
                return false;
            }
            return true;
        }

        private static void WriteSimpleFieldValue(OfficeXmlNode simpleField, string formattedValue, bool removeFields) {
            if (removeFields) {
                var replacement = CreateReplacementRun(simpleField, formattedValue, EnumerateSimpleFieldOwnedRuns(simpleField).FirstOrDefault());
                simpleField.Parent.InsertBefore(replacement, simpleField);
                simpleField.Remove();
            } else {
                List<OfficeXmlNode> resultRuns = EnumerateSimpleFieldOwnedRuns(simpleField).ToList();
                if (!SetFieldResultText(resultRuns, formattedValue)) {
                    simpleField.InsertBefore(CreateReplacementRun(simpleField, formattedValue), TerminalExtension(simpleField));
                }
            }
        }

        private static IEnumerable<MergeFieldOccurrence> DiscoverMergeFieldOccurrences(OfficeXmlNode root) {
            var occurrences = new List<MergeFieldOccurrence>();
            var beginRunOrders = new Dictionary<OfficeXmlNode, int>();
            int order = 0;
            foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(root)) {
                if (element.Is(W, "fldSimple")) {
                    string instruction = element.WAttr("instr") ?? string.Empty;
                    if (TryGetControlKeyword(instruction, out string? simpleKeyword)) {
                        occurrences.Add(MergeFieldOccurrence.ForSimpleControl(order++, element, simpleKeyword!));
                        continue;
                    }
                    if (!MergeFieldTypePattern.IsMatch(instruction)) {
                        order++;
                        continue;
                    }
                    occurrences.Add(MergeFieldOccurrence.ForSimple(
                        order,
                        element,
                        ContainsNestedField(element)
                            ? "A simple MERGEFIELD contains a nested field and cannot be processed deterministically."
                            : GetMalformedMergeFieldInstructionMessage(instruction)));
                } else if (element.Is(W, "r") && ContainsFieldMarker(element, "begin")) {
                    beginRunOrders[element] = order;
                }
                order++;
            }

            foreach (var paragraph in EnumerateParagraphs(root)) {
                var activeFields = new List<ComplexFieldFrame>();

                foreach (var run in EnumerateParagraphOwnedRuns(paragraph)) {
                    if (activeFields.Count > 0 && WordXmlNodes.Ancestor(run, W, "fldSimple").Exists) {
                        foreach (ComplexFieldFrame activeField in activeFields) activeField.HasNestedField = true;
                    }

                    OfficeXmlNode firstFieldChar = run.WChild("fldChar");
                    if (activeFields.Count == 0 && firstFieldChar.IsNone) continue;
                    if (activeFields.Count > 0) AddRunToActiveFields(activeFields, run);
                    foreach (OfficeXmlNode child in run.Children()) {
                        if (child.Is(W, "instrText")) {
                            if (activeFields.Count > 0) {
                                ComplexFieldFrame owner = activeFields[activeFields.Count - 1];
                                owner.Instruction.Append(child.InnerText);
                                owner.InstructionParts.Add(child.InnerText);
                            }
                            continue;
                        }
                        if (!child.Is(W, "fldChar")) continue;
                        if (child.WAttr("fldCharType") == "begin") {
                            var nestedField = new ComplexFieldFrame(run, child, beginRunOrders[run]);
                            foreach (ComplexFieldFrame activeField in activeFields) {
                                activeField.HasNestedField = true;
                                activeField.NestedFields.Add(nestedField);
                            }
                            if (activeFields.Count > 0 && !activeFields[activeFields.Count - 1].SeparatorSeen) {
                                activeFields[activeFields.Count - 1].InstructionParts.Add(nestedField);
                            }
                            activeFields.Add(nestedField);
                            continue;
                        }
                        if (child.WAttr("fldCharType") == "separate" && activeFields.Count > 0) {
                            activeFields[activeFields.Count - 1].SeparatorSeen = true;
                            continue;
                        }
                        if (child.WAttr("fldCharType") != "end" || activeFields.Count == 0) {
                            continue;
                        }

                        ComplexFieldFrame completedField = activeFields[activeFields.Count - 1];
                        activeFields.RemoveAt(activeFields.Count - 1);
                        completedField.EndMarker = child;
                        string instruction = completedField.Instruction.ToString();
                        if (TryGetControlKeyword(instruction, out string? keyword)) {
                            occurrences.Add(MergeFieldOccurrence.ForComplexControl(completedField.Order, completedField, keyword!));
                            continue;
                        }
                        if (!MergeFieldTypePattern.IsMatch(instruction)) {
                            continue;
                        }
                        string? malformedMessage = completedField.HasNestedField
                            ? "A complex MERGEFIELD contains a nested field and cannot be processed deterministically."
                            : GetMalformedMergeFieldInstructionMessage(instruction);
                        occurrences.Add(MergeFieldOccurrence.ForComplex(
                            completedField.Order,
                            completedField,
                            malformedMessage));
                    }
                }

                foreach (ComplexFieldFrame activeField in activeFields) {
                    string instruction = activeField.Instruction.ToString();
                    if (!MergeFieldTypePattern.IsMatch(instruction)) {
                        continue;
                    }
                    occurrences.Add(MergeFieldOccurrence.ForComplex(
                        activeField.Order,
                        activeField,
                        "A complex MERGEFIELD is missing its closing field marker or a valid field name."));
                }
            }

            return occurrences;
        }

        private static bool ContainsFieldMarker(OfficeXmlNode run, string marker) =>
            run.WElements("fldChar").Any(child => child.WAttr("fldCharType") == marker);

        private static void AddRunToActiveFields(IEnumerable<ComplexFieldFrame> activeFields, OfficeXmlNode run) {
            foreach (ComplexFieldFrame activeField in activeFields) {
                if (activeField.Runs.Count == 0 || activeField.Runs[activeField.Runs.Count - 1] != run) activeField.Runs.Add(run);
            }
        }

        private static bool ContainsNestedField(OfficeXmlNode simpleField) =>
            WordFieldInventory.EnumerateFieldContent(simpleField).Any(child =>
                child.NamespaceId == W && child.LocalName is "fldSimple" or "fldChar" or "instrText");

        private static string? GetMalformedMergeFieldInstructionMessage(string instruction) {
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.FieldType != WordFieldType.MergeField || parsed.Instructions.Count != 1) {
                return "A MERGEFIELD instruction must contain exactly one field name.";
            }
            return null;
        }

        private static IEnumerable<OfficeXmlNode> EnumerateParagraphs(OfficeXmlNode root) {
            if (root.Is(W, "p")) yield return root;
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(root)) {
                if (node.Is(W, "p")) yield return node;
            }
        }

        private static IEnumerable<OfficeXmlNode> EnumerateParagraphOwnedRuns(OfficeXmlNode paragraph) =>
            EnumerateOwnedRuns(paragraph, "p");

        private static IEnumerable<OfficeXmlNode> EnumerateSimpleFieldOwnedRuns(OfficeXmlNode simpleField) =>
            EnumerateOwnedRuns(simpleField, "fldSimple");

        private static IEnumerable<OfficeXmlNode> EnumerateOwnedRuns(OfficeXmlNode root, string boundary) {
            OfficeXmlNode node = root.FirstChild;
            while (node.Exists) {
                OfficeXmlNode next = default;
                if (node.Is(Mc, "AlternateContent")) {
                    next = WordAlternateContentResolver.SelectBranch(node).FirstChild;
                } else if (node.Is(W, "r")) {
                    yield return node;
                } else if (node.LocalName != "extLst" && !node.Is(W, boundary)) {
                    next = node.FirstChild;
                }
                if (next.IsNone) {
                    for (OfficeXmlNode ancestor = node; ancestor.Exists && ancestor != root; ancestor = ancestor.Parent) {
                        if (ancestor.Is(Mc, "Choice") || ancestor.Is(Mc, "Fallback")) continue;
                        next = ancestor.NextSibling;
                        if (next.Exists) break;
                    }
                }
                node = next;
            }
        }

        private static void ReplaceComplexFieldRuns(ComplexFieldFrame field, MergeRecordContext context, bool removeFields, List<WordMailMergeFieldResult>? results) {
            string instruction = field.Instruction.ToString();
            string? name = TryGetMergeFieldName(instruction);
            if (name == null) {
                ReportMalformedMergeField(results, instruction, "A complex MERGEFIELD instruction could not be parsed as a named field.");
                return;
            }
            if (!TryResolveMergeValue(context, name, instruction, results, out string formattedValue)) return;

            WriteComplexFieldValue(field, formattedValue, removeFields);
            AddMergeResult(results, name, instruction, WordMailMergeFieldStatus.Merged, formattedValue, "Merge field '" + name + "' was updated.");
        }

        private static void WriteComplexFieldValue(ComplexFieldFrame field, string formattedValue, bool removeFields) {
            IReadOnlyList<OfficeXmlNode> fieldRuns = field.Runs;
            if (removeFields) {
                OfficeXmlNode sourceRun = GetComplexFieldResultTextElements(field)
                    .Select(text => text.Parent)
                    .FirstOrDefault(run => run.Is(W, "r"));
                if (sourceRun.IsNone) sourceRun = GetComplexFieldResultRuns(field).FirstOrDefault();
                if (sourceRun.IsNone) sourceRun = fieldRuns.FirstOrDefault(run => run.WChild("rPr").Exists);
                if (sourceRun.IsNone) sourceRun = fieldRuns[0];
                if (!ReplaceComplexFieldRangeWithText(field, formattedValue, sourceRun)) {
                    OfficeXmlNode first = fieldRuns[0];
                    first.Parent.InsertBefore(CreateReplacementRun(first, formattedValue, sourceRun), first);
                    foreach (OfficeXmlNode run in fieldRuns) run.Remove();
                }
                return;
            }

            if (!SetComplexFieldResultText(field, formattedValue)) {
                if (!InsertComplexFieldResultBeforeEnd(field, formattedValue)) {
                    OfficeXmlNode endRun = field.EndMarker.Parent;
                    if (!endRun.Is(W, "r")) endRun = fieldRuns[fieldRuns.Count - 1];
                    OfficeXmlNode sourceRun = fieldRuns.FirstOrDefault(run => run.WChild("rPr").Exists);
                    if (!HasComplexFieldMarker(field, "separate")) {
                        OfficeXmlNode separatorRun = endRun.CreateElement(W, "r");
                        separatorRun.Append(CreateSeparator(separatorRun));
                        endRun.Parent.InsertBefore(separatorRun, endRun);
                    }
                    endRun.Parent.InsertBefore(CreateReplacementRun(endRun, formattedValue, sourceRun), endRun);
                }
            }
        }

        private static bool TryFormatMergeValue(string instruction, string value, out string formattedValue, out string message) {
            if (!TryValidateMergeFieldFormattingProfile(instruction, out WordFieldInventory.ParsedFieldInstruction parsed, out message)) {
                formattedValue = string.Empty;
                return false;
            }

            if (!string.IsNullOrWhiteSpace(parsed.NumericPictureSwitch)) {
                if (!decimal.TryParse(value, NumberStyles.Number | NumberStyles.AllowCurrencySymbol, CultureInfo.InvariantCulture, out decimal number)) {
                    formattedValue = string.Empty;
                    message = "Merge field value '" + value + "' is not an invariant number required by numeric picture '" + parsed.NumericPictureSwitch + "'.";
                    return false;
                }
                if (!WordFieldUpdater.TryFormatFormulaValue(number, parsed.NumericPictureSwitch, out formattedValue, out string? diagnostic)) {
                    message = diagnostic ?? "Merge field numeric picture is outside the deterministic formatting profile.";
                    return false;
                }
            } else if (parsed.Switches.Any(fieldSwitch => fieldSwitch.TrimStart().StartsWith(@"\@", StringComparison.Ordinal))) {
                if (!DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal, out DateTimeOffset dateTime)) {
                    formattedValue = string.Empty;
                    message = "Merge field value '" + value + "' is not an invariant date/time required by the date picture switch.";
                    return false;
                }
                if (!WordFieldUpdater.TryFormatDateTime(dateTime, parsed, out formattedValue, out message)) return false;
            } else {
                formattedValue = value;
            }

            if (!WordFieldUpdater.TryApplyReferenceTextFormat(parsed.FormatSwitches, formattedValue, out string textFormatted, out string? unsupportedFormat)) {
                message = "Merge field text format '" + unsupportedFormat + "' is outside the deterministic formatting profile.";
                return false;
            }
            formattedValue = textFormatted;
            message = string.Empty;
            return true;
        }

        private static bool TryValidateMergeFieldFormattingProfile(
            string instruction,
            out WordFieldInventory.ParsedFieldInstruction parsed,
            out string message) {
            parsed = WordFieldInventory.ParseInstruction(instruction);
            if (parsed.Diagnostics.Count > 0) {
                message = "Merge field formatting is unsupported: " + string.Join(" ", parsed.Diagnostics);
                return false;
            }

            string? unsupportedSwitch = parsed.Switches.FirstOrDefault(fieldSwitch => {
                string trimmed = fieldSwitch.TrimStart();
                return !trimmed.StartsWith(@"\#", StringComparison.Ordinal) &&
                       !trimmed.StartsWith(@"\@", StringComparison.Ordinal) &&
                       !trimmed.StartsWith(@"\*", StringComparison.Ordinal);
            });
            if (unsupportedSwitch != null) {
                message = "Merge field switch '" + unsupportedSwitch.Trim() + "' is outside the deterministic formatting profile.";
                return false;
            }

            bool hasDatePictureSwitch = parsed.Switches.Any(fieldSwitch =>
                fieldSwitch.TrimStart().StartsWith(@"\@", StringComparison.Ordinal));
            if (!string.IsNullOrWhiteSpace(parsed.NumericPictureSwitch) && hasDatePictureSwitch) {
                message = "Merge fields cannot combine numeric and date/time picture switches in the deterministic formatting profile.";
                return false;
            }

            if (!string.IsNullOrWhiteSpace(parsed.NumericPictureSwitch)) {
                if (!WordFieldUpdater.TryValidateNumericPictureProfile(parsed.NumericPictureSwitch, out string? diagnostic)) {
                    message = diagnostic ?? "Merge field numeric picture is outside the deterministic formatting profile.";
                    return false;
                }
            } else if (hasDatePictureSwitch) {
                if (!WordFieldUpdater.TryFormatDateTime(new DateTimeOffset(2000, 1, 1, 0, 0, 0, TimeSpan.Zero), parsed, out _, out message)) return false;
            }

            if (!WordFieldUpdater.TryApplyReferenceTextFormat(parsed.FormatSwitches, string.Empty, out _, out string? unsupportedFormat)) {
                message = "Merge field text format '" + unsupportedFormat + "' is outside the deterministic formatting profile.";
                return false;
            }
            message = string.Empty;
            return true;
        }

        private static void AddMergeResult(List<WordMailMergeFieldResult>? results, string name, string instruction, WordMailMergeFieldStatus status, string? value, string message) {
            results?.Add(new WordMailMergeFieldResult(name, NormalizeFieldInstructionForMessage(instruction), status, value, message));
        }

        private static void ReportMalformedMergeField(List<WordMailMergeFieldResult>? results, string instruction, string message) {
            if (!MergeFieldTypePattern.IsMatch(instruction)) return;
            AddMergeResult(results, string.Empty, instruction, WordMailMergeFieldStatus.MalformedField, null, message);
        }

        private sealed class ComplexFieldFrame {
            internal ComplexFieldFrame(OfficeXmlNode beginRun, OfficeXmlNode beginMarker, int order) {
                Runs = new List<OfficeXmlNode> { beginRun };
                BeginMarker = beginMarker;
                Order = order;
            }

            internal List<OfficeXmlNode> Runs { get; }
            /// <summary>Instruction text and the fields nested in the instruction, in document order.</summary>
            internal List<object> InstructionParts { get; } = new List<object>();
            /// <summary>Every field that starts inside this one, at any depth.</summary>
            internal List<ComplexFieldFrame> NestedFields { get; } = new List<ComplexFieldFrame>();
            internal bool SeparatorSeen { get; set; }
            internal OfficeXmlNode BeginMarker { get; }
            internal OfficeXmlNode EndMarker { get; set; }
            internal StringBuilder Instruction { get; } = new StringBuilder();
            internal int Order { get; }
            internal bool HasNestedField { get; set; }
        }

        private sealed class MergeFieldOccurrence {
            private MergeFieldOccurrence(int order, OfficeXmlNode simpleField, ComplexFieldFrame? complexField, string? malformedMessage, string? controlKeyword = null) {
                Order = order;
                SimpleField = simpleField;
                ComplexField = complexField;
                MalformedMessage = malformedMessage;
                ControlKeyword = controlKeyword;
            }

            /// <summary>The upper-case keyword of an IF, NEXT, NEXTIF, SKIPIF, MERGEREC or MERGESEQ field.</summary>
            internal string? ControlKeyword { get; }

            internal static MergeFieldOccurrence ForSimpleControl(int order, OfficeXmlNode simpleField, string keyword) =>
                new MergeFieldOccurrence(order, simpleField, null, null, keyword);

            internal static MergeFieldOccurrence ForComplexControl(int order, ComplexFieldFrame field, string keyword) =>
                new MergeFieldOccurrence(order, default, field, null, keyword);

            internal int Order { get; }
            internal OfficeXmlNode SimpleField { get; }
            internal ComplexFieldFrame? ComplexField { get; }
            internal string? MalformedMessage { get; }

            internal static MergeFieldOccurrence ForSimple(int order, OfficeXmlNode simpleField, string? malformedMessage = null) =>
                new MergeFieldOccurrence(order, simpleField, null, malformedMessage);

            internal static MergeFieldOccurrence ForComplex(int order, ComplexFieldFrame field, string? malformedMessage = null) =>
                new MergeFieldOccurrence(order, default, field, malformedMessage);
        }

        private static IEnumerable<OfficeXmlNode> GetComplexFieldResultRuns(ComplexFieldFrame field) {
            var marker = new FieldMarkerTracker(field);
            foreach (OfficeXmlNode run in field.Runs) {
                bool containsResultContent = false;
                foreach (OfficeXmlNode child in run.Children()) {
                    FieldMarkerPosition position = marker.Advance(child);
                    if (position == FieldMarkerPosition.End) {
                        if (containsResultContent) yield return run;
                        yield break;
                    }
                    if (position == FieldMarkerPosition.Result) containsResultContent = true;
                }
                if (containsResultContent) yield return run;
            }
        }

        private static IEnumerable<OfficeXmlNode> GetComplexFieldResultTextElements(
            ComplexFieldFrame field) {
            var marker = new FieldMarkerTracker(field);
            foreach (OfficeXmlNode run in field.Runs) {
                foreach (OfficeXmlNode child in run.Children()) {
                    FieldMarkerPosition position = marker.Advance(child);
                    if (position == FieldMarkerPosition.End) yield break;
                    if (position == FieldMarkerPosition.Result && child.Is(W, "t")) {
                        yield return child;
                    }
                }
            }
        }

        private enum FieldMarkerPosition {
            Outside,
            Instruction,
            Separator,
            Result,
            End
        }

        /// <summary>
        /// Walks a field's run children and tells whether each one is in its instruction or its result. Separators of
        /// fields nested in the instruction don't start the result.
        /// </summary>
        private sealed class FieldMarkerTracker {
            private readonly ComplexFieldFrame _field;
            private bool _inside;
            private bool _afterSeparator;
            private int _depth;

            internal FieldMarkerTracker(ComplexFieldFrame field) {
                _field = field;
            }

            internal FieldMarkerPosition Advance(OfficeXmlNode child) {
                if (!_inside) {
                    if (child == _field.BeginMarker) _inside = true;
                    return FieldMarkerPosition.Outside;
                }
                if (child == _field.EndMarker) return FieldMarkerPosition.End;
                if (child.Is(W, "fldChar")) {
                    string? type = child.WAttr("fldCharType");
                    if (type == "begin") {
                        _depth++;
                    } else if (type == "end") {
                        if (_depth > 0) _depth--;
                    } else if (type == "separate" && _depth == 0 && !_afterSeparator) {
                        _afterSeparator = true;
                        return FieldMarkerPosition.Separator;
                    }
                }
                return _afterSeparator ? FieldMarkerPosition.Result : FieldMarkerPosition.Instruction;
            }
        }

        private static bool SetComplexFieldResultText(
            ComplexFieldFrame field,
            string value) {
            List<OfficeXmlNode> markerAwareTextElements = GetComplexFieldResultTextElements(field).ToList();
            return markerAwareTextElements.Count > 0 &&
                SetFieldResultTextElements(markerAwareTextElements, value);
        }

        private static bool InsertComplexFieldResultBeforeEnd(ComplexFieldFrame field, string value) {
            OfficeXmlNode endMarker = field.EndMarker;
            OfficeXmlNode endRun = endMarker.Parent;
            if (!endRun.Is(W, "r")) return false;
            bool inlineBoundary = false;
            foreach (OfficeXmlNode child in endRun.Children()) {
                if (child == endMarker) break;
                if (child == field.BeginMarker || child.Is(W, "instrText") ||
                    child.Is(W, "fldChar") && child.WAttr("fldCharType") == "separate") {
                    inlineBoundary = true;
                }
            }
            if (!inlineBoundary) return false;
            if (!HasComplexFieldMarker(field, "separate")) endRun.InsertBefore(CreateSeparator(endRun), endMarker);
            endRun.InsertBefore(CreateMergeText(endRun, value), endMarker);
            return true;
        }

        private static OfficeXmlNode CreateSeparator(OfficeXmlNode parent) {
            OfficeXmlNode marker = parent.CreateElement(W, "fldChar");
            marker.SetAttribute(W, "fldCharType", "separate");
            return marker;
        }

        private static bool HasComplexFieldMarker(ComplexFieldFrame field, string marker) {
            var tracker = new FieldMarkerTracker(field);
            foreach (OfficeXmlNode run in field.Runs) {
                foreach (OfficeXmlNode child in run.Children()) {
                    FieldMarkerPosition position = tracker.Advance(child);
                    if (position == FieldMarkerPosition.End) return marker == "end";
                    if (position == FieldMarkerPosition.Separator && marker == "separate") return true;
                }
            }
            return false;
        }

        private static bool SetFieldResultText(IEnumerable<OfficeXmlNode> runs, string value) {
            List<OfficeXmlNode> resultRuns = runs.ToList();
            var textElements = resultRuns
                .SelectMany(run => run.WElements("t"))
                .ToList();

            if (textElements.Count == 0) {
                if (resultRuns.Count == 0) return false;
                resultRuns[0].InsertBefore(CreateMergeText(resultRuns[0], value), TerminalExtension(resultRuns[0]));
                return true;
            }

            return SetFieldResultTextElements(textElements, value);
        }

        private static bool SetFieldResultTextElements(IReadOnlyList<OfficeXmlNode> textElements, string value) {
            textElements[0].SetInnerText(value);
            textElements[0].SetAttribute(Xml, "space", "preserve");
            for (int i = 1; i < textElements.Count; i++) textElements[i].SetInnerText(string.Empty);
            return true;
        }

        private static OfficeXmlNode CreateReplacementRun(OfficeXmlNode context, string value, OfficeXmlNode sourceRun = default) {
            OfficeXmlNode run = context.Parent.CreateElement(W, "r");
            OfficeXmlNode properties = sourceRun.WChild("rPr");
            if (properties.Exists) run.Append(properties.Clone());
            run.Append(CreateMergeText(run, value));
            return run;
        }

        private static OfficeXmlNode CreateMergeText(OfficeXmlNode parent, string value) {
            OfficeXmlNode text = parent.CreateElement(W, "t");
            text.SetAttribute(Xml, "space", "preserve");
            text.SetInnerText(value);
            return text;
        }

        private static OfficeXmlNode TerminalExtension(OfficeXmlNode parent) =>
            parent.LastChild.LocalName == "extLst" ? parent.LastChild : default;

        private static bool TryGetMergeValue(IDictionary<string, string> values, string name, out string value) {
            if (values.TryGetValue(name, out value!)) {
                return true;
            }

            foreach (KeyValuePair<string, string> entry in values) {
                if (string.Equals(entry.Key, name, StringComparison.OrdinalIgnoreCase)) {
                    value = entry.Value;
                    return true;
                }
            }

            value = string.Empty;
            return false;
        }

        private static string? GetMergeFieldName(string? fieldInstruction) {
            if (string.IsNullOrWhiteSpace(fieldInstruction)) {
                return null;
            }

            var parser = new WordFieldParser(fieldInstruction!);
            if (parser.WordFieldType != WordFieldType.MergeField || parser.Instructions.Count != 1) {
                return null;
            }

            return parser.Instructions[0].Trim().Trim('"');
        }

        private static IEnumerable<string> EnumerateMergeFieldNames(OfficeXmlNode root) {
            foreach (var simpleField in WordFieldInventory.EnumerateFieldContent(root).Where(child => child.Is(W, "fldSimple"))) {
                string? name = TryGetMergeFieldName(simpleField.WAttr("instr"));
                if (!string.IsNullOrWhiteSpace(name)) {
                    yield return name!;
                }
            }

            foreach (string instruction in EnumerateComplexFieldInstructions(root)) {
                string? name = TryGetMergeFieldName(instruction);
                if (!string.IsNullOrWhiteSpace(name)) {
                    yield return name!;
                }
            }
        }

        private static string? TryGetMergeFieldName(string? fieldInstruction) {
            try {
                return GetMergeFieldName(fieldInstruction);
            } catch (NotImplementedException) {
                return null;
            }
        }

        private static IEnumerable<WordMailMergeTemplateIssue> EnumerateMalformedMergeFieldIssues(OfficeXmlNode root) {
            foreach (MergeFieldOccurrence occurrence in DiscoverMergeFieldOccurrences(root)) {
                if (occurrence.MalformedMessage == null) continue;
                string instruction = occurrence.SimpleField.Exists
                    ? occurrence.SimpleField.WAttr("instr") ?? string.Empty
                    : occurrence.ComplexField!.Instruction.ToString();
                if (!MergeFieldTypePattern.IsMatch(instruction)) continue;

                string name = TryGetMergeFieldName(instruction) ?? string.Empty;
                yield return new WordMailMergeTemplateIssue(
                    WordMailMergeTemplateIssueKind.MalformedMergeField,
                    name,
                    occurrence.MalformedMessage);
            }
        }

        private static IEnumerable<WordMailMergeTemplateIssue> EnumerateUnsupportedMergeFieldFormattingIssues(OfficeXmlNode root) {
            foreach (MergeFieldOccurrence occurrence in DiscoverMergeFieldOccurrences(root)) {
                if (occurrence.MalformedMessage != null) continue;
                string instruction = occurrence.SimpleField.Exists
                    ? occurrence.SimpleField.WAttr("instr") ?? string.Empty
                    : occurrence.ComplexField!.Instruction.ToString();
                if (!MergeFieldTypePattern.IsMatch(instruction)) continue;

                string? name = TryGetMergeFieldName(instruction);
                if (string.IsNullOrWhiteSpace(name) ||
                    TryValidateMergeFieldFormattingProfile(instruction, out _, out string message)) {
                    continue;
                }

                yield return new WordMailMergeTemplateIssue(
                    WordMailMergeTemplateIssueKind.UnsupportedMergeFieldFormatting,
                    name!,
                    message);
            }
        }

        private static IEnumerable<string> EnumerateComplexFieldInstructions(OfficeXmlNode root) {
            foreach (OfficeXmlNode paragraph in EnumerateParagraphs(root)) {
                var activeFields = new List<StringBuilder>();
                foreach (OfficeXmlNode run in EnumerateParagraphOwnedRuns(paragraph)) {
                    if (activeFields.Count == 0 && run.WChild("fldChar").IsNone) continue;
                    foreach (OfficeXmlNode child in run.Children()) {
                        if (child.Is(W, "fldChar")) {
                            if (child.WAttr("fldCharType") == "begin") {
                                activeFields.Add(new StringBuilder());
                            } else if (child.WAttr("fldCharType") == "end" &&
                                       activeFields.Count > 0) {
                                StringBuilder completed = activeFields[activeFields.Count - 1];
                                activeFields.RemoveAt(activeFields.Count - 1);
                                yield return completed.ToString();
                            }
                        } else if (child.Is(W, "instrText") && activeFields.Count > 0) {
                            activeFields[activeFields.Count - 1].Append(child.InnerText);
                        }
                    }
                }
            }
        }

        private static bool TryGetControlKeyword(string? instruction, out string? keyword) {
            keyword = null;
            if (string.IsNullOrWhiteSpace(instruction)) {
                return false;
            }

            Match match = MailMergeControlFieldTypePattern.Match(instruction!);
            if (!match.Success) {
                return false;
            }

            keyword = match.Groups["field"].Value.ToUpperInvariant();
            return true;
        }

        private static string NormalizeFieldInstructionForMessage(string instruction) {
            return Regex.Replace(instruction.Trim(), @"\s+", " ");
        }

    }
}
