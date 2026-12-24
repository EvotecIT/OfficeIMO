using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

[assembly: InternalsVisibleTo("OfficeIMO.Word.Tests")]

namespace OfficeIMO.Word {
    /// <summary>
    /// Parses Word field codes and exposes their individual parts.
    /// </summary>
    internal class WordFieldParser {
        // Every field property read parses the field code, so build each pattern once.
        private static readonly Regex FormatSwitchPattern = new(@"(\\\*) *([A-Za-z-_]+ *)");
        private static readonly Regex NumericPictureSwitchPattern = new(@"(\\#)(?:\s*(""[^""]*""|[^\s\\]+))?");
        private static readonly Regex SwitchPattern = new(@"(\\[A-Za-z@](?:\s*(?:""[^""]*""|[^\s\\]+))?)");
        private static readonly Regex InstructionPattern = new(@" +([\w.-]+|""[^""]+"")");
        // A merge field name is one argument: quoted, or everything up to the next space or switch.
        private static readonly Regex MergeFieldNamePattern = new(@" +([^\s""\\]+|""[^""]+"")");
        private static readonly Regex FieldTypePattern = new("^[^ ]+");

        private WordFieldType? _wordFieldType;
        /// <summary>
        /// Gets the type of field represented by the parsed code.
        /// </summary>
        public WordFieldType? WordFieldType {
            get { return _wordFieldType; }
        }

        private readonly List<WordFieldFormat> _formatSwitches = new();
        /// <summary>
        /// Gets the collection of format switches found in the field code.
        /// </summary>
        public List<WordFieldFormat> FormatSwitches {
            get { return _formatSwitches; }
        }

        private readonly List<string> _diagnostics = new();
        /// <summary>
        /// Gets non-fatal parser diagnostics for unsupported switches that were still recognized structurally.
        /// </summary>
        public List<string> Diagnostics {
            get { return _diagnostics; }
        }

        private readonly List<String> _switches = new();
        /// <summary>
        /// Gets the list of general switches present in the field code.
        /// </summary>
        public List<String> Switches {
            get { return _switches; }
        }

        private readonly List<String> _instructions = new();
        /// <summary>
        /// Gets the positional instructions extracted from the field code.
        /// </summary>
        public List<String> Instructions {
            get { return _instructions; }
        }

        /// <summary>
        /// Fieldcodes consist of several components - similar to URLs - but OpenXML only handles the whole string.
        /// This class provides an type-based interpretation of those strings.
        /// The general syntax is:
        /// <code>FIELDCODE [Instructions] [switches] [format_switches]</code>
        ///
        /// The fieldcode is a string without whitespace
        ///
        /// The instructions are optionally, though some field codes (like ask) require them.
        /// Instructions are positional statements.
        ///
        /// Switches can be found alone (like <code>\h</code>) or with a
        /// parameter (like <code>\h 1223</code> or
        /// like <code>\t "what so ever"</code>)
        ///
        /// Format switches starts with <code>\*</code> or <code>\#</code>.
        /// The latter is not implemented yet. It appears only the last format
        /// switch will be interpreted by Word - apart from <code>MERGEFORMAT</code>.
        /// However, in the effort to keep all information, all switches will be exported.
        /// </summary>
        /// <see href="https://support.microsoft.com/en-us/office/list-of-field-codes-in-word-1ad6d91a-55a7-4a8d-b535-cf7888659a51"/>
        /// <see href="https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.fieldcode?view=openxml-2.8.1"/>
        /// <see href="https://office-watch.com/2022/all-named-format-switches-word-field-codes/"/>
        /// <see href="https://office-watch.com/2022/word-number-field-code-format-explained/"/>
        /// <param name="fieldCodeDeclaration"></param>
        public WordFieldParser(String fieldCodeDeclaration) {
            this.ParseFieldCodeDeclaration(fieldCodeDeclaration);
        }

        private void ParseFieldCodeDeclaration(String fieldCodeDeclaration) {

            fieldCodeDeclaration = fieldCodeDeclaration.Trim();
            var orgFieldCodeDeclaration = fieldCodeDeclaration.Clone();

            // get format switches
            var matches = FormatSwitchPattern.Matches(fieldCodeDeclaration);
            foreach (Match m in matches) {
                string formatSwitch = m.Groups[2].ToString().Trim();
                var success = WordFieldFormatCodec.TryParse(formatSwitch, out WordFieldFormat fieldFormat);
                if (success) {
                    this._formatSwitches.Add(fieldFormat);
                } else {
                    this._diagnostics.Add($"Field format switch \\* {formatSwitch} is not recognized by OfficeIMO.");
                }

                fieldCodeDeclaration = fieldCodeDeclaration.Replace(m.ToString(), "").Trim();
            }

            matches = NumericPictureSwitchPattern.Matches(fieldCodeDeclaration);
            foreach (Match m in matches) {
                string switchText = m.ToString().Trim();
                this._diagnostics.Add($"Field numeric picture switch {switchText} is not parsed by OfficeIMO for this field type.");
                fieldCodeDeclaration = fieldCodeDeclaration.Replace(switchText, "").Trim();
            }

            // get normal switches
            matches = SwitchPattern.Matches(fieldCodeDeclaration);
            foreach (Match m in matches) {
                var normalSwitch = m.ToString().Trim();
                this._switches.Add(normalSwitch);

                fieldCodeDeclaration = fieldCodeDeclaration.Replace(normalSwitch.ToString(), "").Trim();
            }

            // get instructions
            bool isMergeField = fieldCodeDeclaration.StartsWith("MERGEFIELD ", StringComparison.OrdinalIgnoreCase);
            matches = (isMergeField ? MergeFieldNamePattern : InstructionPattern).Matches(fieldCodeDeclaration);
            foreach (Match m in matches) {
                var instruction = m.ToString().Trim();
                this._instructions.Add(instruction);

                fieldCodeDeclaration = fieldCodeDeclaration.Replace(instruction.ToString(), "").Trim();
            }


            // get field type
            String match = FieldTypePattern.Match(fieldCodeDeclaration).ToString().Trim();


            var parsed = Enum.TryParse(match, true, out WordFieldType wordFieldType);
            if (parsed) {
                this._wordFieldType = wordFieldType;
                fieldCodeDeclaration = fieldCodeDeclaration.Replace(match.ToString(), "").Trim();
            } else if (match.Length > 0) {
                this._wordFieldType = null;
                this._diagnostics.Add($"The field type \"{match}\" couldn't be processed by the parser because it is not recognized by OfficeIMO.");
                fieldCodeDeclaration = fieldCodeDeclaration.Substring(match.Length).Trim();
            }

            // Preserve unrecognized content as a diagnostic. Field codes are user-authored input and
            // newer Word versions or third-party producers may add constructs OfficeIMO does not know.
            if (fieldCodeDeclaration.Length > 0) {
                this._diagnostics.Add("The parts \"" + fieldCodeDeclaration + "\" of the field code \"" + orgFieldCodeDeclaration + "\" were not recognized by OfficeIMO.");
            }
        }
    }
}
