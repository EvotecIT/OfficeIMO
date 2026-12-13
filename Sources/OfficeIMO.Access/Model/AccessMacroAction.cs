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
        /// <summary>Continue the current find operation.</summary>
        public static AccessMacroAction FindNext { get; } = new("FindNext");
        /// <summary>Remove the current filter.</summary>
        public static AccessMacroAction ShowAllRecords { get; } = new("ShowAllRecords");

        /// <summary>Stores an explicit busy cursor setting.</summary>
        public static AccessHourglassAction Hourglass(bool enabled) => new(enabled);

        /// <summary>Stores a one-based form page and optional horizontal and vertical offsets in twips.</summary>
        public static AccessGoToPageAction GoToPage(int page, int? right = null, int? down = null) {
            if (page is < 1 or > short.MaxValue) throw new ArgumentOutOfRangeException(nameof(page));
            if (right is < 0 or > short.MaxValue) throw new ArgumentOutOfRangeException(nameof(right));
            if (down is < 0 or > short.MaxValue) throw new ArgumentOutOfRangeException(nameof(down));
            if (down.HasValue && !right.HasValue) throw new ArgumentException("Supply a horizontal offset before a vertical offset.", nameof(right));
            return new AccessGoToPageAction(page, right, down);
        }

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

    /// <summary>The stored state of a native Hourglass action.</summary>
    public sealed class AccessHourglassAction : AccessMacroAction {
        internal AccessHourglassAction(bool enabled) : base("Hourglass") => Enabled = enabled;

        /// <summary>Whether the action requests the busy cursor.</summary>
        public bool Enabled { get; }
    }

    /// <summary>The literal form page and offsets of a native GoToPage action.</summary>
    public sealed class AccessGoToPageAction : AccessMacroAction {
        internal AccessGoToPageAction(int page, int? right, int? down) : base("GoToPage") {
            Page = page;
            Right = right;
            Down = down;
        }

        /// <summary>One-based destination page.</summary>
        public int Page { get; }
        /// <summary>Horizontal offset in twips, or null if omitted.</summary>
        public int? Right { get; }
        /// <summary>Vertical offset in twips, or null if omitted.</summary>
        public int? Down { get; }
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
