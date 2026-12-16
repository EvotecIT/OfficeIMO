using OfficeIMO.Rtf.Diagnostics;
using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    private sealed partial class Binder {
        private bool TryAppendField(RtfGroup group, CharacterState state, int depth) {
            RtfGroup? instruction = group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == "fldinst");
            RtfGroup? result = group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == "fldrslt");
            if (instruction == null || result == null) {
                return false;
            }

            string fieldInstruction = CollectPlainText(instruction, state.AnsiCodePage, state.UnicodeSkipCount).Trim();
            RtfParagraph resultParagraph = ReadInlineParagraph(result, state, depth);

            ApplyParagraphState(_currentParagraph, state);
            var field = new RtfField(fieldInstruction);
            RtfGroup? formFieldDataGroup = group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == "ffdata");
            if (formFieldDataGroup != null) {
                field.FormFieldData = ReadFormFieldData(formFieldDataGroup, state);
            }

            foreach (IRtfInline inline in resultParagraph.Inlines) {
                field.Result.AddInline(inline);
            }

            if (!IsHyperlinkAllowed(field)) {
                _diagnostics.Add(new RtfDiagnostic(OfficeDiagnosticSeverity.Warning, "RTF107", "Hyperlink field was flattened because its target was blocked by the configured read policy.", group.Position));
                foreach (IRtfInline inline in field.Result.Inlines.ToArray()) {
                    _currentParagraph.AddInline(inline);
                }
                return true;
            }

            _currentParagraph.AddField(field);
            return true;
        }

        private bool IsHyperlinkAllowed(RtfField field) {
            Uri? target = field.Hyperlink ?? field.HyperlinkField?.Target;
            string? subAddress = field.HyperlinkField?.SubAddress;
            if (target == null && string.IsNullOrWhiteSpace(subAddress)) return true;
            if (_options.HyperlinkPolicy == RtfHyperlinkReadPolicy.AllowAll) return true;
            if (_options.HyperlinkPolicy == RtfHyperlinkReadPolicy.BlockAll) return false;
            if (target == null) return !string.IsNullOrWhiteSpace(subAddress);
            if (!target.IsAbsoluteUri) return false;

            return target.Scheme.Equals(Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase)
                   || target.Scheme.Equals(Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)
                   || target.Scheme.Equals(Uri.UriSchemeMailto, StringComparison.OrdinalIgnoreCase);
        }

        private static RtfFormFieldData ReadFormFieldData(RtfGroup group, CharacterState state) {
            var formFieldData = new RtfFormFieldData();
            foreach (RtfNode node in group.Children) {
                switch (node) {
                    case RtfControlWord control when IsFormFieldControl(control.Name):
                        formFieldData.AddParsedControl(new RtfFormFieldDataControl(control.Name, control.Parameter, control.HasParameter));
                        break;
                    case RtfGroup childGroup:
                        ReadFormFieldTextDestination(childGroup, formFieldData, state);
                        break;
                }
            }

            return formFieldData;
        }

        private static bool IsFormFieldControl(string name) => name.StartsWith("ff", StringComparison.Ordinal) && name != "ffdata";

        private static void ReadFormFieldTextDestination(RtfGroup group, RtfFormFieldData formFieldData, CharacterState state) {
            string value = CollectPlainText(group, state.AnsiCodePage, state.UnicodeSkipCount);
            switch (group.Destination) {
                case "ffname":
                    formFieldData.Name = value;
                    break;
                case "ffdeftext":
                    formFieldData.DefaultText = value;
                    break;
                case "ffformat":
                    formFieldData.Format = value;
                    break;
                case "ffhelptext":
                    formFieldData.HelpText = value;
                    break;
                case "ffstattext":
                    formFieldData.StatusText = value;
                    break;
                case "ffentrymcr":
                    formFieldData.EntryMacro = value;
                    break;
                case "ffexitmcr":
                    formFieldData.ExitMacro = value;
                    break;
                case "ffl":
                    formFieldData.AddDropDownItem(value);
                    break;
            }
        }

        private RtfParagraph ReadInlineParagraph(RtfGroup group, CharacterState state, int depth) {
            RtfParagraph savedParagraph = _currentParagraph;
            RtfTable? savedTable = _currentTable;
            RtfTableRow? savedRow = _currentRow;
            RtfHeaderFooter? savedHeaderFooter = _currentHeaderFooter;
            RtfNote? savedNote = _currentNote;
            int savedCellIndex = _currentCellIndex;
            bool savedParagraphIsInTable = _currentParagraphIsInTable;

            _currentParagraph = new RtfParagraph();
            _currentTable = null;
            _currentRow = null;
            _currentHeaderFooter = null;
            _currentNote = null;
            _currentCellIndex = 0;
            _currentParagraphIsInTable = false;
            _inlineCaptureDepth++;

            try {
                WalkGroup(group, state.Clone(), depth + 1, allowDestinationSkip: false);
                return _currentParagraph;
            } finally {
                _inlineCaptureDepth--;
                _currentParagraph = savedParagraph;
                _currentTable = savedTable;
                _currentRow = savedRow;
                _currentHeaderFooter = savedHeaderFooter;
                _currentNote = savedNote;
                _currentCellIndex = savedCellIndex;
                _currentParagraphIsInTable = savedParagraphIsInTable;
            }
        }
    }
}
