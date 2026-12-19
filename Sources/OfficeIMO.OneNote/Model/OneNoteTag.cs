namespace OfficeIMO.OneNote;

/// <summary>
/// Built-in OneNote note-tag identity, derived from the native action-item type.
/// </summary>
/// <remarks>
/// OneNote keeps the action-item type when a user renames or restyles a built-in tag, so
/// <see cref="OneNoteTag.Label"/> remains the displayed name and <see cref="OneNoteTag.Shape"/> the displayed icon.
/// </remarks>
public enum OneNoteTagKind {
    /// <summary>A tag whose action-item type is not one of the built-in OneNote tags.</summary>
    Custom = 0,
    /// <summary>To Do (checkable).</summary>
    ToDo,
    /// <summary>Important.</summary>
    Important,
    /// <summary>Question.</summary>
    Question,
    /// <summary>Remember for later (highlight).</summary>
    RememberForLater,
    /// <summary>Definition (highlight).</summary>
    Definition,
    /// <summary>Highlight.</summary>
    Highlight,
    /// <summary>Contact.</summary>
    Contact,
    /// <summary>Address.</summary>
    Address,
    /// <summary>Phone number.</summary>
    PhoneNumber,
    /// <summary>Web site to visit.</summary>
    WebSiteToVisit,
    /// <summary>Idea.</summary>
    Idea,
    /// <summary>Password.</summary>
    Password,
    /// <summary>Critical.</summary>
    Critical,
    /// <summary>Project A.</summary>
    ProjectA,
    /// <summary>Project B.</summary>
    ProjectB,
    /// <summary>Movie to see.</summary>
    MovieToSee,
    /// <summary>Book to read.</summary>
    BookToRead,
    /// <summary>Music to listen to.</summary>
    MusicToListenTo,
    /// <summary>Source for article.</summary>
    SourceForArticle,
    /// <summary>Remember for blog.</summary>
    RememberForBlog,
    /// <summary>Discuss with person A.</summary>
    DiscussWithPersonA,
    /// <summary>Discuss with person B.</summary>
    DiscussWithPersonB,
    /// <summary>Discuss with manager.</summary>
    DiscussWithManager,
    /// <summary>Send in email.</summary>
    SendInEmail,
    /// <summary>Schedule meeting.</summary>
    ScheduleMeeting,
    /// <summary>Call back.</summary>
    CallBack,
    /// <summary>To Do priority 1 (checkable).</summary>
    ToDoPriority1,
    /// <summary>To Do priority 2 (checkable).</summary>
    ToDoPriority2,
    /// <summary>Client request.</summary>
    ClientRequest,
    /// <summary>An Outlook task flag (action-item types 100 through 105).</summary>
    OutlookTask
}

/// <summary>
/// A note tag or task marker associated with content.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteTag {
    /// <summary>Tag definition identity. Serialization assigns and retains it for a new non-task tag.</summary>
    public OneNoteExtendedGuid? DefinitionId { get; set; }

    /// <summary>MS-ONE action-item identity (0-99 for known normal tags, 100-105 for task tags; other native values are preserved).</summary>
    public uint? ActionItemType { get; set; }

    /// <summary>Tag label as stored in the tag definition. Task tags carry no label.</summary>
    public string? Label { get; set; }

    /// <summary>MS-ONE note-tag shape value (the icon OneNote draws).</summary>
    public uint? Shape { get; set; }

    /// <summary>Whether the tag is a task tag.</summary>
    public bool IsTask { get; set; }

    /// <summary>Whether the tag is checkable.</summary>
    public bool IsCheckable { get; set; }

    /// <summary>Whether a checkable tag is checked. Always false for tags that cannot be checked.</summary>
    public bool IsCompleted { get; set; }

    /// <summary>Whether the tag is disabled.</summary>
    public bool IsDisabled { get; set; }

    /// <summary>Whether a task tag has not yet synchronized.</summary>
    public bool IsUnsynchronized { get; set; }

    /// <summary>Whether the task associated with this tag was removed.</summary>
    public bool IsRemoved { get; set; }

    /// <summary>Optional task due date.</summary>
    public DateTime? DueUtc { get; set; }

    /// <summary>Creation timestamp.</summary>
    public DateTime? CreatedUtc { get; set; }

    /// <summary>Completion timestamp.</summary>
    public DateTime? CompletedUtc { get; set; }

    /// <summary>Optional tag text color encoded as ARGB.</summary>
    public OfficeColor? TextColor { get => _textColor; set => _textColor = value?.Resolve(OfficeTheme.Default); }
    private OfficeColor? _textColor;

    /// <summary>Optional tag highlight color encoded as ARGB.</summary>
    public OfficeColor? HighlightColor { get => _highlightColor; set => _highlightColor = value?.Resolve(OfficeTheme.Default); }
    private OfficeColor? _highlightColor;

    /// <summary>Built-in tag identity derived from <see cref="ActionItemType"/>.</summary>
    public OneNoteTagKind Kind {
        get {
            if (IsTask) return OneNoteTagKind.OutlookTask;
            uint? type = ActionItemType;
            if (!type.HasValue) return IsCheckable ? OneNoteTagKind.ToDo : OneNoteTagKind.Custom;
            if (type.Value >= 100 && type.Value <= 105) return OneNoteTagKind.OutlookTask;
            return type.Value <= 28 ? (OneNoteTagKind)(type.Value + 1) : OneNoteTagKind.Custom;
        }
    }

    /// <summary>Displayed tag name: the stored <see cref="Label"/>, or the built-in name when no label is stored.</summary>
    public string Name => !string.IsNullOrWhiteSpace(Label) ? Label! : DefaultName(Kind);

    /// <summary>
    /// A readable Unicode symbol for the tag icon: a ballot box (checked or empty) for checkable tags,
    /// otherwise a symbol for the shape or built-in kind. Null for tags that show only a highlight or text color.
    /// </summary>
    public string? Symbol {
        get {
            if (IsCheckable || IsTask) return IsCompleted ? "☑" : "☐";
            if (Shape.HasValue) {
                if (Shape.Value == 0) return HighlightColor.HasValue || TextColor.HasValue ? null : DefaultSymbol(Kind);
                string? shape = ShapeSymbol(Shape.Value);
                if (shape != null) return shape;
            }
            return DefaultSymbol(Kind);
        }
    }

    internal static string DefaultName(OneNoteTagKind kind) => kind switch {
        OneNoteTagKind.ToDo => "To Do",
        OneNoteTagKind.Important => "Important",
        OneNoteTagKind.Question => "Question",
        OneNoteTagKind.RememberForLater => "Remember for later",
        OneNoteTagKind.Definition => "Definition",
        OneNoteTagKind.Highlight => "Highlight",
        OneNoteTagKind.Contact => "Contact",
        OneNoteTagKind.Address => "Address",
        OneNoteTagKind.PhoneNumber => "Phone number",
        OneNoteTagKind.WebSiteToVisit => "Web site to visit",
        OneNoteTagKind.Idea => "Idea",
        OneNoteTagKind.Password => "Password",
        OneNoteTagKind.Critical => "Critical",
        OneNoteTagKind.ProjectA => "Project A",
        OneNoteTagKind.ProjectB => "Project B",
        OneNoteTagKind.MovieToSee => "Movie to see",
        OneNoteTagKind.BookToRead => "Book to read",
        OneNoteTagKind.MusicToListenTo => "Music to listen to",
        OneNoteTagKind.SourceForArticle => "Source for article",
        OneNoteTagKind.RememberForBlog => "Remember for blog",
        OneNoteTagKind.DiscussWithPersonA => "Discuss with Person A",
        OneNoteTagKind.DiscussWithPersonB => "Discuss with Person B",
        OneNoteTagKind.DiscussWithManager => "Discuss with manager",
        OneNoteTagKind.SendInEmail => "Send in email",
        OneNoteTagKind.ScheduleMeeting => "Schedule meeting",
        OneNoteTagKind.CallBack => "Call back",
        OneNoteTagKind.ToDoPriority1 => "To Do priority 1",
        OneNoteTagKind.ToDoPriority2 => "To Do priority 2",
        OneNoteTagKind.ClientRequest => "Client request",
        OneNoteTagKind.OutlookTask => "Outlook task",
        _ => "Tag"
    };

    private static string? ShapeSymbol(uint shape) => shape switch {
        13 => "⭐",
        15 => "❓",
        17 => "❗",
        18 => "\U0001F4DE",
        21 => "\U0001F4A1",
        23 => "\U0001F3E0",
        100 => "\U0001F7E5",
        106 => "✉️",
        118 => "\U0001F464",
        122 => "\U0001F3AC",
        125 => "\U0001F517",
        131 => "\U0001F512",
        132 => "\U0001F4D6",
        136 => "\U0001F58D️",
        _ => null
    };

    private static string? DefaultSymbol(OneNoteTagKind kind) => kind switch {
        OneNoteTagKind.Important => "⭐",
        OneNoteTagKind.Question => "❓",
        OneNoteTagKind.RememberForLater => null,
        OneNoteTagKind.Definition => null,
        OneNoteTagKind.Highlight => "\U0001F58D️",
        OneNoteTagKind.Contact => "\U0001F464",
        OneNoteTagKind.Address => "\U0001F3E0",
        OneNoteTagKind.PhoneNumber => "\U0001F4DE",
        OneNoteTagKind.WebSiteToVisit => "\U0001F517",
        OneNoteTagKind.Idea => "\U0001F4A1",
        OneNoteTagKind.Password => "\U0001F512",
        OneNoteTagKind.Critical => "❗",
        OneNoteTagKind.ProjectA => "\U0001F7E5",
        OneNoteTagKind.ProjectB => "\U0001F7E8",
        OneNoteTagKind.MovieToSee => "\U0001F3AC",
        OneNoteTagKind.BookToRead => "\U0001F4D6",
        OneNoteTagKind.MusicToListenTo => "\U0001F3B5",
        OneNoteTagKind.SourceForArticle => "\U0001F517",
        OneNoteTagKind.RememberForBlog => "\U0001F4DD",
        OneNoteTagKind.DiscussWithPersonA => "\U0001F4AC",
        OneNoteTagKind.DiscussWithPersonB => "\U0001F4AC",
        OneNoteTagKind.DiscussWithManager => "\U0001F4AC",
        OneNoteTagKind.SendInEmail => "✉️",
        OneNoteTagKind.ScheduleMeeting => "\U0001F4C5",
        OneNoteTagKind.CallBack => "\U0001F4DE",
        OneNoteTagKind.ClientRequest => "\U0001F4CB",
        _ => "\U0001F3F7️"
    };
}
