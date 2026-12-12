namespace OfficeIMO.Access {
    /// <summary>Icon in a stored Access message box action.</summary>
    public enum AccessMessageIcon {
        /// <summary>No icon.</summary>
        None = 0,
        /// <summary>Critical message.</summary>
        Critical = 16,
        /// <summary>Question.</summary>
        Question = 32,
        /// <summary>Warning.</summary>
        Warning = 48,
        /// <summary>Information.</summary>
        Information = 64
    }

    /// <summary>Inert action in a standalone or embedded Access macro.</summary>
    public class AccessMacroAction {
        internal AccessMacroAction(string name) => Name = name;

        /// <summary>Action name used by native Access exports.</summary>
        public string Name { get; }

        /// <summary>Request an audible notification.</summary>
        public static AccessMacroAction Beep { get; } = new("Beep");
        /// <summary>Stop this macro.</summary>
        public static AccessMacroAction StopMacro { get; } = new("StopMacro");
        /// <summary>Stop all macros.</summary>
        public static AccessMacroAction StopAllMacros { get; } = new("StopAllMacros");

        /// <summary>Stores literal message box arguments. No dialog is displayed by OfficeIMO.</summary>
        public static AccessMessageBoxAction MessageBox(string message, string? title = null,
            AccessMessageIcon icon = AccessMessageIcon.None, bool beep = true) {
            ValidateLiteral(message, nameof(message));
            if (title != null) ValidateLiteral(title, nameof(title));
            if (!Enum.IsDefined(typeof(AccessMessageIcon), icon)) throw new ArgumentOutOfRangeException(nameof(icon));
            return new AccessMessageBoxAction(message, title, icon, beep);
        }

        private static void ValidateLiteral(string text, string parameter) {
            if (string.IsNullOrWhiteSpace(text) || text.Length > 255 || text.TrimStart()[0] == '=' || text.Any(char.IsControl))
                throw new ArgumentException("Supply 1 to 255 literal characters on one line without a leading equals sign.", parameter);
        }
    }

    /// <summary>Literal arguments of a native MsgBox action.</summary>
    public sealed class AccessMessageBoxAction : AccessMacroAction {
        internal AccessMessageBoxAction(string message, string? title, AccessMessageIcon icon, bool beep) : base("MsgBox") {
            Message = message;
            Title = title;
            Icon = icon;
            BeepEnabled = beep;
        }

        /// <summary>Literal message text.</summary>
        public string Message { get; }
        /// <summary>Optional title, absent when Access supplies its default.</summary>
        public string? Title { get; }
        /// <summary>Requested message icon.</summary>
        public AccessMessageIcon Icon { get; }
        /// <summary>Whether the native action requests an audible notification.</summary>
        public bool BeepEnabled { get; }
    }
}
