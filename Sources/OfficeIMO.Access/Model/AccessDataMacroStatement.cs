using System.Xml;

namespace OfficeIMO.Access {
    /// <summary>Table events supported for offline definition editing.</summary>
    public enum AccessDataMacroEvent {
        /// <summary>After a record is inserted.</summary>
        AfterInsert,
        /// <summary>After a record is updated.</summary>
        AfterUpdate,
        /// <summary>After a record is deleted.</summary>
        AfterDelete,
        /// <summary>Before a record is inserted or updated.</summary>
        BeforeChange,
        /// <summary>Before a record is deleted.</summary>
        BeforeDelete
    }

    /// <summary>One inert statement in a table data macro.</summary>
    public abstract class AccessDataMacroStatement {
        internal const int MaximumStatements = 32;
        internal const int MaximumDepth = 8;
        internal AccessDataMacroStatement() { }

        internal static int CountStatements(IEnumerable<AccessDataMacroStatement> statements) =>
            statements.Sum(s => s is AccessDataMacroCondition condition ? condition.StatementCount : 1);

        /// <summary>Add a comment to the stored definition.</summary>
        public static AccessDataMacroComment Comment(string text) {
            if (string.IsNullOrWhiteSpace(text) || text.Length > 1024 || text.Contains("\r"))
                throw new ArgumentException("Supply 1 to 1024 characters using LF for line breaks.", nameof(text));
            return new AccessDataMacroComment(XmlConvert.VerifyXmlChars(text));
        }

        /// <summary>Describe an assignment of an integer constant to a local variable.</summary>
        public static AccessDataMacroAssignment SetLocalVariable(string name, int value) {
            AccessDesign.ValidateName(name);
            if (!char.IsLetter(name[0])) throw new ArgumentException("Start the variable name with a letter.", nameof(name));
            return new AccessDataMacroAssignment(name, value);
        }

        /// <summary>Store a validation error with an integer number and optional literal description.</summary>
        public static AccessDataMacroError RaiseError(int number, string? description = null) {
            if (description != null) {
                if (string.IsNullOrWhiteSpace(description) || description.Length > 1024 || description.Any(char.IsControl) ||
                    description.TrimStart().StartsWith("=", StringComparison.Ordinal))
                    throw new ArgumentException("Supply a single-line literal description of up to 1024 characters.", nameof(description));
                XmlConvert.VerifyXmlChars(description);
            }
            return new AccessDataMacroError(number, description);
        }

        /// <summary>Store a comparison of a local integer field with a constant and its true branch.</summary>
        public static AccessDataMacroCondition If(string fieldName, AccessComparison comparison, int value,
            params AccessDataMacroStatement[] statements) {
            AccessDesign.ValidateName(fieldName);
            AccessComparisonSyntax.Symbol(comparison);
            return new AccessDataMacroCondition(fieldName, comparison, value, AccessDataMacroCondition.Branch(statements),
                Array.Empty<AccessDataMacroStatement>());
        }
    }

    /// <summary>A table macro comment.</summary>
    public sealed class AccessDataMacroComment : AccessDataMacroStatement {
        internal AccessDataMacroComment(string text) => Text = text;
        /// <summary>Comment text.</summary>
        public string Text { get; }
    }

    /// <summary>A SetLocalVar action with a literal integer value.</summary>
    public sealed class AccessDataMacroAssignment : AccessDataMacroStatement {
        internal AccessDataMacroAssignment(string name, int value) { VariableName = name; Value = value; }
        /// <summary>Local variable name.</summary>
        public string VariableName { get; }
        /// <summary>Assigned integer.</summary>
        public int Value { get; }
    }

    /// <summary>A stored RaiseError action. OfficeIMO never raises the described error.</summary>
    public sealed class AccessDataMacroError : AccessDataMacroStatement {
        internal AccessDataMacroError(int number, string? description) { Number = number; Description = description; }
        /// <summary>Access error number.</summary>
        public int Number { get; }
        /// <summary>Optional literal description.</summary>
        public string? Description { get; }
    }

    /// <summary>A conditional block comparing a field to a literal integer.</summary>
    public sealed class AccessDataMacroCondition : AccessDataMacroStatement {
        internal int StatementCount { get; }
        private int Depth { get; }

        internal AccessDataMacroCondition(string fieldName, AccessComparison comparison, int value,
            IReadOnlyList<AccessDataMacroStatement> statements, IReadOnlyList<AccessDataMacroStatement> otherwise) {
            FieldName = fieldName;
            Comparison = comparison;
            Value = value;
            Statements = statements;
            ElseStatements = otherwise;
            // Cache both limits so sharing subtrees cannot cause unbounded traversal.
            StatementCount = 1 + CountStatements(statements) + CountStatements(otherwise);
            Depth = 1 + statements.Concat(otherwise).OfType<AccessDataMacroCondition>().Select(c => c.Depth).DefaultIfEmpty().Max();
            if (StatementCount > MaximumStatements || Depth > MaximumDepth)
                throw new ArgumentException("Use at most eight nested conditions and 32 statements across both branches.", nameof(statements));
        }

        internal static IReadOnlyList<AccessDataMacroStatement> Branch(AccessDataMacroStatement[] statements) {
            if (statements == null) throw new ArgumentNullException(nameof(statements));
            if (statements.Length is < 1 or >= MaximumStatements || statements.Any(s => s == null))
                throw new ArgumentException("Supply one to 31 statements for the branch.", nameof(statements));
            return Array.AsReadOnly(statements.ToArray());
        }

        /// <summary>Returns a new condition with a false branch, leaving this condition unchanged.</summary>
        public AccessDataMacroCondition Else(params AccessDataMacroStatement[] statements) {
            if (ElseStatements.Count != 0) throw new InvalidOperationException("The condition already has an Else branch.");
            return new AccessDataMacroCondition(FieldName, Comparison, Value, Statements, Branch(statements));
        }
        /// <summary>Local field name.</summary>
        public string FieldName { get; }
        /// <summary>Comparison applied to the field and the integer constant.</summary>
        public AccessComparison Comparison { get; }
        /// <summary>Integer on the right of the comparison.</summary>
        public int Value { get; }
        /// <summary>Ordered statements inside the If block.</summary>
        public IReadOnlyList<AccessDataMacroStatement> Statements { get; }
        /// <summary>Ordered statements in the Else branch, empty when absent.</summary>
        public IReadOnlyList<AccessDataMacroStatement> ElseStatements { get; }
    }
}
