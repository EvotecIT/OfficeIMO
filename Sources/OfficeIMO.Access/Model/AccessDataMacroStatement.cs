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
    public sealed class AccessDataMacroStatement {
        private AccessDataMacroStatement(string text, int? number) {
            if (number.HasValue) VariableName = text;
            else CommentText = text;
            Value = number;
        }

        /// <summary>Comment text, or null for a variable assignment.</summary>
        public string? CommentText { get; }
        /// <summary>Local variable name, or null for a comment.</summary>
        public string? VariableName { get; }
        /// <summary>Integer constant, or null for a comment.</summary>
        public int? Value { get; }

        /// <summary>Add a comment to the stored definition.</summary>
        public static AccessDataMacroStatement Comment(string text) {
            if (string.IsNullOrWhiteSpace(text) || text.Length > 1024 || text.Contains("\r"))
                throw new ArgumentException("Supply 1 to 1024 characters using LF for line breaks.", nameof(text));
            return new AccessDataMacroStatement(XmlConvert.VerifyXmlChars(text), null);
        }

        /// <summary>Describe an assignment of an integer constant to a local variable.</summary>
        public static AccessDataMacroStatement SetLocalVariable(string name, int value) {
            AccessDesign.ValidateName(name);
            if (!char.IsLetter(name[0])) throw new ArgumentException("Start the variable name with a letter.", nameof(name));
            return new AccessDataMacroStatement(name, value);
        }
    }
}
