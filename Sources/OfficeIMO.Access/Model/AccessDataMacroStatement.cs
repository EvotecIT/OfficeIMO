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
        internal AccessDataMacroStatement() { }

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

        /// <summary>Store a single-level comparison of a local integer field with a constant.</summary>
        public static AccessDataMacroCondition If(string fieldName, AccessComparison comparison, int value,
            params AccessDataMacroStatement[] statements) {
            AccessDesign.ValidateName(fieldName);
            AccessComparisonSyntax.Symbol(comparison);
            if (statements == null) throw new ArgumentNullException(nameof(statements));
            if (statements.Length is < 1 or > 31 || statements.Any(s => s is null or AccessDataMacroCondition))
                throw new ArgumentException("Supply one to 31 non-nested statements.", nameof(statements));
            return new AccessDataMacroCondition(fieldName, comparison, value, statements);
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
        internal AccessDataMacroCondition(string fieldName, AccessComparison comparison, int value, AccessDataMacroStatement[] statements) {
            FieldName = fieldName;
            Comparison = comparison;
            Value = value;
            Statements = Array.AsReadOnly(statements.ToArray());
        }
        /// <summary>Local field name.</summary>
        public string FieldName { get; }
        /// <summary>Comparison applied to the field and the integer constant.</summary>
        public AccessComparison Comparison { get; }
        /// <summary>Integer on the right of the comparison.</summary>
        public int Value { get; }
        /// <summary>Ordered statements inside the If block.</summary>
        public IReadOnlyList<AccessDataMacroStatement> Statements { get; }
    }
}
