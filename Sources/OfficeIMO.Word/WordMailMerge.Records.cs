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
            string instruction = field != null
                ? ResolveInstruction(field, context, removeFields ? results : null)
                : occurrence.SimpleField.WAttr("instr") ?? string.Empty;
            if (field != null && removeFields) consumed.UnionWith(field.NestedFields);

            string? value = null;
            switch (keyword) {
                case "IF":
                    if (!WordConditionalField.TryEvaluateIf(instruction, out string selected, out string message)) {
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
                        AddMergeResult(results, keyword, instruction, WordMailMergeFieldStatus.MalformedField, null, conditionMessage);
                        return;
                    }
                    if (holds && keyword == "NEXTIF") context.MoveNext();
                    if (holds && keyword == "SKIPIF") context.Skip();
                    break;
            }

            if (value == null && !removeFields) return;
            if (field != null) {
                WriteComplexFieldValue(field, value ?? string.Empty, removeFields);
            } else {
                WriteSimpleFieldValue(occurrence.SimpleField, value ?? string.Empty, removeFields);
            }
        }

        /// <summary>Builds a field's instruction with the fields nested in it replaced by their merged results.</summary>
        private static string ResolveInstruction(ComplexFieldFrame field, MergeRecordContext context, List<WordMailMergeFieldResult>? results) {
            var instruction = new StringBuilder();
            foreach (object part in field.InstructionParts) {
                if (part is ComplexFieldFrame nested) {
                    instruction.Append(ResolveNestedResult(nested, context, results));
                } else {
                    instruction.Append((string)part);
                }
            }
            return instruction.ToString();
        }

        private static string ResolveNestedResult(ComplexFieldFrame field, MergeRecordContext context, List<WordMailMergeFieldResult>? results) {
            string instruction = ResolveInstruction(field, context, results);
            if (MergeFieldTypePattern.IsMatch(instruction) && TryGetMergeFieldName(instruction) is { } name) {
                if (TryResolveMergeValue(context, name, instruction, results, out string formattedValue)) {
                    AddMergeResult(results, name, instruction, WordMailMergeFieldStatus.Merged, formattedValue, "Merge field '" + name + "' was updated.");
                    return formattedValue;
                }
            } else if (TryGetControlKeyword(instruction, out string? keyword)) {
                switch (keyword) {
                    case "IF" when WordConditionalField.TryEvaluateIf(instruction, out string selected, out _):
                        return selected;
                    case "MERGEREC":
                        return context.RecordNumber.ToString(CultureInfo.InvariantCulture);
                    case "MERGESEQ":
                        return context.SequenceNumber.ToString(CultureInfo.InvariantCulture);
                }
            }
            // Other fields keep the result they already show.
            return string.Concat(GetComplexFieldResultTextElements(field).Select(text => text.InnerText));
        }

        /// <summary>Reads records on demand, so a merge only asks for the records it reaches.</summary>
        private sealed class MergeRecordSource {
            private readonly IEnumerator<IDictionary<string, string>?> _records;
            private readonly List<IDictionary<string, string>> _buffer = new List<IDictionary<string, string>>();
            private readonly string _parameterName;
            private bool _ended;

            internal MergeRecordSource(IEnumerable<IDictionary<string, string>?> records, string parameterName) {
                _records = records.GetEnumerator();
                _parameterName = parameterName;
            }

            internal bool TryGet(int index, out IDictionary<string, string> record) {
                while (_buffer.Count <= index && !_ended) {
                    if (!_records.MoveNext()) {
                        _ended = true;
                        _records.Dispose();
                        break;
                    }
                    _buffer.Add(_records.Current ?? throw new ArgumentException("Records cannot contain null value dictionaries.", _parameterName));
                }
                record = index < _buffer.Count ? _buffer[index] : EmptyRecord;
                return index < _buffer.Count;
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
