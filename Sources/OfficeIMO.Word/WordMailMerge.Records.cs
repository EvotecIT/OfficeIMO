using System.Globalization;
using System.Text;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    public static partial class WordMailMerge {
        /// <summary>
        /// Merges one output document from the records starting at the context's first record. Body fields run in
        /// document order, so <c>NEXT</c> and <c>NEXTIF</c> move later fields to the following record. Headers, footers
        /// and notes merge from the output's first record.
        /// </summary>
        private static void MergeOutput(WordDocument document, MergeRecordContext context, bool removeFields, List<WordMailMergeFieldResult>? results) {
            bool body = true;
            foreach (OfficeXmlNode root in WordTemplateStories.EditRoots(document)) {
                MergeRecordContext storyContext = body ? context : context.ForStory();
                ReplaceMergeFields(root, storyContext, removeFields, results);
                if (context.StopRequested) return;
                if (!body && storyContext.Skipped) context.Skip();
                body = false;
            }
        }

        private static void ExecuteControlField(MergeFieldOccurrence occurrence, MergeRecordContext context, bool removeFields,
            List<WordMailMergeFieldResult>? results, HashSet<ComplexFieldFrame> consumed) {
            ComplexFieldFrame? field = occurrence.ComplexField;
            string keyword = occurrence.ControlKeyword!;
            int resultsBefore = results?.Count ?? 0;
            string? nestedFailure = null;
            string instruction = field != null
                ? ResolveInstruction(field, context, removeFields ? results : null, ref nestedFailure)
                : occurrence.SimpleField.WAttr("instr") ?? string.Empty;
            if (nestedFailure != null) {
                // The field is left unchanged, so the failed IF and the other nested fields merge and report on their own.
                results?.RemoveRange(resultsBefore, results.Count - resultsBefore);
                AddMergeResult(results, keyword, instruction, WordMailMergeFieldStatus.MalformedField, null,
                    "A nested IF field could not be evaluated: " + nestedFailure);
                return;
            }

            string? value = null;
            switch (keyword) {
                case "IF":
                    if (!WordConditionalField.TryEvaluateIf(instruction, out string selected, out string message)) {
                        // The nested fields stay in the document and merge on their own, so they report there.
                        results?.RemoveRange(resultsBefore, results.Count - resultsBefore);
                        AddMergeResult(results, keyword, instruction, WordMailMergeFieldStatus.MalformedField, null, message);
                        return;
                    }
                    value = selected;
                    AddMergeResult(results, keyword, instruction, WordMailMergeFieldStatus.Merged, value, message);
                    break;
                case "MERGEREC":
                    value = context.RecordNumber.ToString(CultureInfo.InvariantCulture);
                    break;
                case "MERGESEQ":
                    value = context.SequenceNumber.ToString(CultureInfo.InvariantCulture);
                    break;
                case "NEXT":
                    context.MoveNext();
                    break;
                default:
                    if (!WordConditionalField.TryEvaluateCondition(instruction, keyword, out bool holds, out string conditionMessage)) {
                        results?.RemoveRange(resultsBefore, results.Count - resultsBefore);
                        AddMergeResult(results, keyword, instruction, WordMailMergeFieldStatus.MalformedField, null, conditionMessage);
                        return;
                    }
                    if (holds && keyword == "NEXTIF") context.MoveNext();
                    if (holds && keyword == "SKIPIF") context.Skip();
                    break;
            }

            if (value == null && !removeFields) return;
            if (field != null) {
                // The nested fields go with the outer field, so they are consumed only once it is replaced.
                if (removeFields) consumed.UnionWith(field.NestedFields);
                WriteComplexFieldValue(field, value ?? string.Empty, removeFields);
            } else {
                WriteSimpleFieldValue(occurrence.SimpleField, value ?? string.Empty, removeFields);
            }
        }

        /// <summary>
        /// Builds a field's instruction with the fields nested in it replaced by their merged results, which stay
        /// literal text (see <see cref="WordConditionalField.InstructionBuilder"/>). The first nested <c>IF</c> that
        /// cannot be evaluated is returned in <paramref name="nestedFailure"/>.
        /// </summary>
        private static string ResolveInstruction(ComplexFieldFrame field, MergeRecordContext context, List<WordMailMergeFieldResult>? results, ref string? nestedFailure) {
            var instruction = new WordConditionalField.InstructionBuilder();
            IReadOnlyList<object> parts = field.InstructionParts;
            for (int partIndex = 0; partIndex < parts.Count; partIndex++) {
                if (parts[partIndex] is ComplexFieldFrame nested) {
                    string value = ResolveNestedResult(nested, context, results, ref nestedFailure);
                    // An empty instruction run doesn't end a token, so the boundary is decided by the next part with text.
                    int following = partIndex + 1;
                    while (following < parts.Count && parts[following] is string { Length: 0 }) following++;
                    bool endsToken = following >= parts.Count ||
                        parts[following] is string next && WordConditionalField.InstructionBuilder.EndsToken(next);
                    instruction.AppendResult(value, endsToken);
                } else {
                    instruction.AppendLiteral((string)parts[partIndex]);
                }
            }
            return instruction.ToString();
        }

        private static string ResolveNestedResult(ComplexFieldFrame field, MergeRecordContext context, List<WordMailMergeFieldResult>? results, ref string? nestedFailure) {
            string instruction = ResolveInstruction(field, context, results, ref nestedFailure);
            if (MergeFieldTypePattern.IsMatch(instruction) && TryGetMergeFieldName(instruction) is { } name) {
                if (TryResolveMergeValue(context, name, instruction, results, out string formattedValue)) {
                    AddMergeResult(results, name, instruction, WordMailMergeFieldStatus.Merged, formattedValue, "Merge field '" + name + "' was updated.");
                    return formattedValue;
                }
            } else if (TryGetControlKeyword(instruction, out string? keyword)) {
                switch (keyword) {
                    case "IF":
                        if (WordConditionalField.TryEvaluateIf(instruction, out string selected, out string message)) return selected;
                        nestedFailure ??= message;
                        break;
                    case "MERGEREC":
                        return context.RecordNumber.ToString(CultureInfo.InvariantCulture);
                    case "MERGESEQ":
                        return context.SequenceNumber.ToString(CultureInfo.InvariantCulture);
                }
            }
            // Other fields keep the result they already show.
            return string.Concat(GetComplexFieldResultTextElements(field).Select(text => text.InnerText));
        }

        /// <summary>
        /// Reads records on demand, so a merge only asks for the records it reaches, and keeps only the records from
        /// the first one still in use.
        /// </summary>
        private sealed class MergeRecordSource : IDisposable {
            private readonly IEnumerator<IDictionary<string, string>?> _records;
            private readonly List<IDictionary<string, string>> _buffer = new List<IDictionary<string, string>>();
            private readonly string _parameterName;
            /// <summary>Index of the record in <c>_buffer[0]</c>.</summary>
            private int _offset;
            private bool _ended;

            internal MergeRecordSource(IEnumerable<IDictionary<string, string>?> records, string parameterName) {
                _records = records.GetEnumerator();
                _parameterName = parameterName;
            }

            internal bool TryGet(int index, out IDictionary<string, string> record) {
                if (index < _offset) throw new InvalidOperationException($"Record {index} was already released.");
                while (_offset + _buffer.Count <= index && !_ended) {
                    if (!_records.MoveNext()) {
                        Dispose();
                        break;
                    }
                    _buffer.Add(_records.Current ?? throw new ArgumentException("Records cannot contain null value dictionaries.", _parameterName));
                }
                int position = index - _offset;
                record = position < _buffer.Count ? _buffer[position] : EmptyRecord;
                return position < _buffer.Count;
            }

            /// <summary>Drops the records before <paramref name="index"/>, once no output reads them again.</summary>
            internal void ReleaseBefore(int index) {
                int count = Math.Min(index - _offset, _buffer.Count);
                if (count <= 0) return;
                _buffer.RemoveRange(0, count);
                _offset += count;
            }

            /// <summary>Releases the record enumerator, so a merge that stops early or fails still closes its source.</summary>
            public void Dispose() {
                if (_ended) return;
                _ended = true;
                _records.Dispose();
            }

            private static readonly IDictionary<string, string> EmptyRecord = new Dictionary<string, string>();
        }

        /// <summary>The record a merge output reads from, moved by <c>NEXT</c> and <c>NEXTIF</c>.</summary>
        private sealed class MergeRecordContext {
            private readonly MergeRecordSource _source;
            private readonly int _mergedBefore;
            private readonly bool _stopOnSkip;

            private MergeRecordContext(MergeRecordSource source, int startIndex, int mergedBefore, bool stopOnSkip) {
                _source = source;
                _mergedBefore = mergedBefore;
                _stopOnSkip = stopOnSkip;
                StartIndex = startIndex;
                Index = startIndex;
                Exhausted = !source.TryGet(startIndex, out IDictionary<string, string> record);
                Current = record;
            }

            internal static MergeRecordContext ForValues(IDictionary<string, string> values) =>
                new MergeRecordContext(new MergeRecordSource(new[] { values }, nameof(values)), 0, 0, stopOnSkip: false);

            internal static MergeRecordContext ForOutput(MergeRecordSource source, int startIndex, int mergedBefore) =>
                new MergeRecordContext(source, startIndex, mergedBefore, stopOnSkip: true);

            internal MergeRecordContext ForStory() => new MergeRecordContext(_source, StartIndex, _mergedBefore, stopOnSkip: false);

            internal int StartIndex { get; }
            internal int Index { get; private set; }
            internal IDictionary<string, string> Current { get; private set; }

            /// <summary>Whether <c>NEXT</c> moved past the last record; later fields of the output are left blank.</summary>
            internal bool Exhausted { get; private set; }

            internal bool Skipped { get; private set; }

            internal bool StopRequested => Skipped && _stopOnSkip;

            /// <summary>Records this output read: from its first record up to the current one.</summary>
            internal int RecordCount => Index - StartIndex + (Exhausted ? 0 : 1);

            internal int RecordNumber => Index + 1;

            internal int SequenceNumber => _mergedBefore + Index - StartIndex + 1;

            internal void MoveNext() {
                if (Exhausted) return;
                Index++;
                Exhausted = !_source.TryGet(Index, out IDictionary<string, string> record);
                Current = record;
            }

            internal void Skip() => Skipped = true;

            internal bool TryGetValue(string name, out string value) {
                if (Exhausted) {
                    value = string.Empty;
                    return true;
                }
                return TryGetMergeValue(Current, name, out value);
            }
        }
    }
}
