using OfficeIMO.Rtf.Diagnostics;
using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    private sealed partial class Binder {
        private bool TryAppendField(RtfGroup group, CharacterState state, int depth) {
            RtfGroup? instruction = group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == "fldinst");
            RtfGroup? result = group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == "fldrslt");
            if (instruction == null) {
                return false;
            }

            // Word keeps the choices and settings of a form field inside its instruction.
            RtfGroup? formFieldDataGroup = group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == "ffdata") ?? FindFormField(instruction, 0);
            string fieldInstruction = (formFieldDataGroup == null
                ? CollectPlainText(instruction, state.AnsiCodePage, state.UnicodeSkipCount)
                : CollectInstruction(instruction, state)).Trim();
            RtfFormFieldData? formFieldData = formFieldDataGroup == null ? null : ReadFormFieldData(formFieldDataGroup, state);
            RtfParagraph resultParagraph = result == null ? new RtfParagraph() : ReadInlineParagraph(result, state, depth);
            bool isDeleted = IsDeletedField(group, instruction, state);
            string? implicitText = resultParagraph.Inlines.All(static inline => inline is RtfRun run && string.IsNullOrWhiteSpace(run.Text))
                ? GetImplicitResult(fieldInstruction, formFieldData) : null;
            if (result == null && string.IsNullOrEmpty(implicitText)) return false;
            if (!string.IsNullOrEmpty(implicitText)) {
                RtfParagraph savedParagraph = _currentParagraph;
                _currentParagraph = resultParagraph;
                CharacterState textState = state.Clone();
                // The instruction can end a deletion around the field as well as start one.
                if (isDeleted) textState.RevisionKind = RtfRevisionKind.Deleted;
                else if (textState.RevisionKind == RtfRevisionKind.Deleted) textState.RevisionKind = RtfRevisionKind.None;
                AppendText(implicitText!, textState);
                _currentParagraph = savedParagraph;
            }

            ApplyParagraphState(_currentParagraph, state);
            var field = new RtfField(fieldInstruction) { IsDeleted = isDeleted };
            field.FormFieldData = formFieldData;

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

        // The mark of a deleted field is around the field, in it before its instruction, or on the words of the instruction.
        private static bool IsDeletedField(RtfGroup field, RtfGroup instruction, CharacterState state) {
            bool deleted = state.RevisionKind == RtfRevisionKind.Deleted;
            foreach (RtfNode node in field.Children) {
                if (node == instruction) break;
                Observe(node, ref deleted);
            }
            return FirstWords(instruction, deleted, 0) ?? deleted;

            static void Observe(RtfNode node, ref bool deleted) {
                if (node is not RtfControlWord control) return;
                if (control.Name == "deleted") deleted = !control.HasParameter || control.Parameter != 0;
                else if (control.Name is "plain" or "revised") deleted = false;
            }

            // Whether the first words of the instruction are deleted, or null when a group has none.
            static bool? FirstWords(RtfGroup group, bool deleted, int depth) {
                foreach (RtfNode node in group.Children) {
                    Observe(node, ref deleted);
                    if (node is RtfText text && !string.IsNullOrWhiteSpace(text.Text)) return deleted;
                    if (node is RtfGroup child && child.Destination is not ("formfield" or "datafield") && depth <= 8 && FirstWords(child, deleted, depth + 1) is { } found) return found;
                }
                return null;
            }
        }

        /// <summary>The words Word shows for a field that the file stores without a result.</summary>
        private static string? GetImplicitResult(string instruction, RtfFormFieldData? formField) {
            string keyword = RtfFieldCodeSyntax.Parse(instruction).Keyword ?? string.Empty;
            if (keyword.Equals("EQ", StringComparison.OrdinalIgnoreCase)) return ReadEquationField(instruction);
            if (formField == null || !keyword.Equals("FORMDROPDOWN", StringComparison.OrdinalIgnoreCase)) return null;
            // 25 means that nothing was chosen, so the default entry shows.
            int choice = formField.Result is int chosen && chosen != 25 ? chosen : formField.DefaultResult ?? 0;
            return choice >= 0 && choice < formField.DropDownItems.Count ? formField.DropDownItems[choice] : null;
        }

        private static RtfGroup? FindFormField(RtfGroup group, int depth) {
            foreach (RtfGroup child in group.Children.OfType<RtfGroup>()) {
                if (child.Destination == "formfield") return child.Children.OfType<RtfGroup>().FirstOrDefault() ?? child;
                if (child.Destination != "field" && depth < 8 && FindFormField(child, depth + 1) is { } found) return found;
            }
            return null;
        }

        private static string CollectInstruction(RtfGroup instruction, CharacterState state) {
            var builder = new StringBuilder();
            AppendWithoutFormField(instruction, 0);
            return builder.ToString();

            void AppendWithoutFormField(RtfGroup group, int depth) {
                var textState = new PlainTextState { AnsiCodePage = state.AnsiCodePage, UnicodeSkipCount = state.UnicodeSkipCount };
                foreach (RtfNode node in group.Children) {
                    if (node is not RtfGroup child) CollectPlainText(node, builder, textState, state.AnsiCodePage);
                    else if (child.Destination is not ("formfield" or "datafield") && depth <= 8) AppendWithoutFormField(child, depth + 1);
                }
                FlushPendingSurrogate(builder, textState);
            }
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
