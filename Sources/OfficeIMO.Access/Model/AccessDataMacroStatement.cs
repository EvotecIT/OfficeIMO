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
        public static AccessDataMacroAssignment<int> SetLocalVariable(string name, int value) => new(Variable(name), value);

        /// <summary>Assign a fixed-point literal in the Currency range with at most four decimal places.</summary>
        public static AccessDataMacroAssignment<decimal> SetLocalVariable(string name, decimal value) => new(Variable(name), Amount(value));

        private static decimal Amount(decimal value) {
            if (!AccessCurrency.IsValid(value))
                throw new ArgumentOutOfRangeException(nameof(value), "Supply a Currency amount with at most four decimal places.");
            return value;
        }

        /// <summary>Assign a Yes/No literal to a local variable.</summary>
        public static AccessDataMacroAssignment<bool> SetLocalVariable(string name, bool value) => new(Variable(name), value);

        /// <summary>Assign literal text, including an empty string. The value is never parsed as an expression.</summary>
        public static AccessDataMacroAssignment<string> SetLocalVariable(string name, string value) =>
            new(Variable(name), TextLiteral(value));

        /// <summary>Store a local field reference as the value of a variable in BeforeChange or BeforeDelete.</summary>
        public static AccessDataMacroFieldAssignment SetLocalVariableFromField(string name, string fieldName) {
            AccessDesign.ValidateName(fieldName);
            return new AccessDataMacroFieldAssignment(Variable(name), fieldName);
        }

        private static string Variable(string name) {
            AccessDesign.ValidateName(name);
            if (!char.IsLetter(name[0])) throw new ArgumentException("Start the variable name with a letter.", nameof(name));
            return name;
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
        public static AccessDataMacroComparison<int> If(string fieldName, AccessComparison comparison, int value,
            params AccessDataMacroStatement[] statements) {
            AccessDesign.ValidateName(fieldName);
            AccessComparisonSyntax.Symbol(comparison);
            return new AccessDataMacroComparison<int>(fieldName, comparison, value, AccessDataMacroCondition.Branch(statements));
        }

        /// <summary>Compare a stored Currency field with a fixed amount of up to four decimal places.</summary>
        public static AccessDataMacroComparison<decimal> If(string fieldName, AccessComparison comparison, decimal value,
            params AccessDataMacroStatement[] statements) {
            AccessDesign.ValidateName(fieldName);
            AccessComparisonSyntax.Symbol(comparison);
            return new AccessDataMacroComparison<decimal>(fieldName, comparison, Amount(value), AccessDataMacroCondition.Branch(statements));
        }

        /// <summary>Compare a local Short Text field with a literal using equality or inequality.</summary>
        public static AccessDataMacroComparison<string> If(string fieldName, AccessComparison comparison, string value,
            params AccessDataMacroStatement[] statements) {
            ValidateEquality(fieldName, comparison);
            return new AccessDataMacroComparison<string>(fieldName, comparison, TextLiteral(value),
                AccessDataMacroCondition.Branch(statements));
        }

        /// <summary>Compare local integer fields, matching Date/Time, Currency, Single or Double fields, or test matching Yes/No or Short Text fields for equality or inequality.</summary>
        public static AccessDataMacroFieldComparison IfFields(string fieldName, AccessComparison comparison,
            string otherFieldName, params AccessDataMacroStatement[] statements) {
            AccessDesign.ValidateName(fieldName);
            AccessDesign.ValidateName(otherFieldName);
            AccessComparisonSyntax.Symbol(comparison);
            return new AccessDataMacroFieldComparison(fieldName, comparison, otherFieldName,
                AccessDataMacroCondition.Branch(statements));
        }

        /// <summary>Compare a local Yes/No field with a Boolean literal using equality or inequality.</summary>
        public static AccessDataMacroComparison<bool> If(string fieldName, AccessComparison comparison, bool value,
            params AccessDataMacroStatement[] statements) {
            ValidateEquality(fieldName, comparison);
            return new AccessDataMacroComparison<bool>(fieldName, comparison, value, AccessDataMacroCondition.Branch(statements));
        }

        private static void ValidateEquality(string fieldName, AccessComparison comparison) {
            AccessDesign.ValidateName(fieldName);
            if (comparison is not (AccessComparison.Equal or AccessComparison.NotEqual))
                throw new ArgumentOutOfRangeException(nameof(comparison));
        }

        private static string TextLiteral(string value) {
            if (value == null) throw new ArgumentNullException(nameof(value));
            if (value.Length > 255 || value.Any(char.IsControl))
                throw new ArgumentException("Supply at most 255 characters on one line.", nameof(value));
            return XmlConvert.VerifyXmlChars(value);
        }

        /// <summary>Test whether a local field contains Null, distinct from an empty string.</summary>
        public static AccessDataMacroNullCheck IfNull(string fieldName, params AccessDataMacroStatement[] statements) {
            AccessDesign.ValidateName(fieldName);
            return new AccessDataMacroNullCheck(fieldName, AccessDataMacroCondition.Branch(statements));
        }
    }

    /// <summary>A table macro comment.</summary>
    public sealed class AccessDataMacroComment : AccessDataMacroStatement {
        internal AccessDataMacroComment(string text) => Text = text;
        /// <summary>Comment text.</summary>
        public string Text { get; }
    }

    /// <summary>A SetLocalVar action referencing a field of the event's table.</summary>
    public sealed class AccessDataMacroFieldAssignment : AccessDataMacroStatement {
        internal AccessDataMacroFieldAssignment(string name, string fieldName) {
            VariableName = name;
            FieldName = fieldName;
        }

        /// <summary>Local variable name.</summary>
        public string VariableName { get; }
        /// <summary>Local source field, without brackets.</summary>
        public string FieldName { get; }
    }

    /// <summary>A SetLocalVar action with a typed literal value.</summary>
    public sealed class AccessDataMacroAssignment<T> : AccessDataMacroStatement {
        internal AccessDataMacroAssignment(string name, T value) { VariableName = name; Value = value; }
        /// <summary>Local variable name.</summary>
        public string VariableName { get; }
        /// <summary>Assigned literal.</summary>
        public T Value { get; }
    }

    /// <summary>A stored RaiseError action. OfficeIMO never raises the described error.</summary>
    public sealed class AccessDataMacroError : AccessDataMacroStatement {
        internal AccessDataMacroError(int number, string? description) { Number = number; Description = description; }
        /// <summary>Access error number.</summary>
        public int Number { get; }
        /// <summary>Optional literal description.</summary>
        public string? Description { get; }
    }

    /// <summary>A conditional block testing a local field.</summary>
    public abstract class AccessDataMacroCondition : AccessDataMacroStatement {
        internal int StatementCount { get; }
        private int Depth { get; }

        internal AccessDataMacroCondition(string fieldName, IReadOnlyList<AccessDataMacroStatement> statements,
            IReadOnlyList<AccessDataMacroStatement>? otherwise) {
            otherwise ??= Array.Empty<AccessDataMacroStatement>();
            FieldName = fieldName;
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
            return WithElse(Branch(statements));
        }
        /// <summary>Local field name.</summary>
        public string FieldName { get; }
        internal abstract AccessDataMacroCondition WithElse(IReadOnlyList<AccessDataMacroStatement> otherwise);
        /// <summary>Ordered statements inside the If block.</summary>
        public IReadOnlyList<AccessDataMacroStatement> Statements { get; }
        /// <summary>Ordered statements in the Else branch, empty when absent.</summary>
        public IReadOnlyList<AccessDataMacroStatement> ElseStatements { get; }
    }

    /// <summary>A local field compared with an integer, Boolean or text literal.</summary>
    public sealed class AccessDataMacroComparison<T> : AccessDataMacroCondition {
        internal AccessDataMacroComparison(string fieldName, AccessComparison comparison, T value,
            IReadOnlyList<AccessDataMacroStatement> statements, IReadOnlyList<AccessDataMacroStatement>? otherwise = null)
            : base(fieldName, statements, otherwise) {
            Comparison = comparison;
            Value = value;
        }

        /// <summary>Operator applied to the field and literal.</summary>
        public AccessComparison Comparison { get; }
        /// <summary>Literal on the right of the comparison.</summary>
        public T Value { get; }

        internal override AccessDataMacroCondition WithElse(IReadOnlyList<AccessDataMacroStatement> otherwise) =>
            new AccessDataMacroComparison<T>(FieldName, Comparison, Value, Statements, otherwise);
    }

    /// <summary>A comparison of two local fields in a table event.</summary>
    public sealed class AccessDataMacroFieldComparison : AccessDataMacroCondition {
        internal AccessDataMacroFieldComparison(string fieldName, AccessComparison comparison, string otherFieldName,
            IReadOnlyList<AccessDataMacroStatement> statements, IReadOnlyList<AccessDataMacroStatement>? otherwise = null)
            : base(fieldName, statements, otherwise) {
            Comparison = comparison;
            OtherFieldName = otherFieldName;
        }

        /// <summary>Operator applied to the two fields in order.</summary>
        public AccessComparison Comparison { get; }
        /// <summary>Local field on the right of the comparison.</summary>
        public string OtherFieldName { get; }

        internal override AccessDataMacroCondition WithElse(IReadOnlyList<AccessDataMacroStatement> otherwise) =>
            new AccessDataMacroFieldComparison(FieldName, Comparison, OtherFieldName, Statements, otherwise);
    }

    /// <summary>An IsNull test on a local field.</summary>
    public sealed class AccessDataMacroNullCheck : AccessDataMacroCondition {
        internal AccessDataMacroNullCheck(string fieldName, IReadOnlyList<AccessDataMacroStatement> statements,
            IReadOnlyList<AccessDataMacroStatement>? otherwise = null) : base(fieldName, statements, otherwise) { }

        internal override AccessDataMacroCondition WithElse(IReadOnlyList<AccessDataMacroStatement> otherwise) =>
            new AccessDataMacroNullCheck(FieldName, Statements, otherwise);
    }
}
