namespace OfficeIMO.Email;

/// <summary>How a value is written, which depends on the place its field is in.</summary>
internal enum MailMergeContext {
    /// <summary>Plain text, written as it is.</summary>
    Text,
    /// <summary>A subject or display name: control characters and line breaks become spaces.</summary>
    SingleLine,
    /// <summary>A mailbox address, checked as a whole after the merge.</summary>
    Address,
    /// <summary>An attachment name without path separators.</summary>
    FileName,
    /// <summary>Another header. Values inside angle brackets are parts of a URL.</summary>
    HeaderValue,
    /// <summary>Text between HTML tags.</summary>
    Html,
    /// <summary>An HTML attribute, title or text area, which is encoded as a whole.</summary>
    HtmlPlain,
    /// <summary>An HTML attribute that holds a URL.</summary>
    Url,
    /// <summary>An HTML attribute that holds several URLs, such as srcset.</summary>
    UrlList,
    /// <summary>A style sheet or style attribute.</summary>
    Css
}

internal abstract class MailMergeNode { }

internal sealed class MailMergeLiteral : MailMergeNode {
    internal MailMergeLiteral(string text) => Text = text;
    internal string Text { get; }
}

internal sealed class MailMergeField : MailMergeNode {
    internal MailMergeField(MailMergeMarker marker) => Marker = marker;
    internal MailMergeMarker Marker { get; }
}

/// <summary>Braces that are not a field. They are written like a literal and reported.</summary>
internal sealed class MailMergeMalformed : MailMergeNode {
    internal MailMergeMalformed(string text) => Text = text;
    internal string Text { get; }
}

internal sealed class MailMergeSection : MailMergeNode {
    internal MailMergeSection(MailMergeMarker marker, IReadOnlyList<MailMergeNode> children) {
        Marker = marker;
        Children = children;
    }
    internal MailMergeMarker Marker { get; }
    internal IReadOnlyList<MailMergeNode> Children { get; }
}

/// <summary>An attribute value or element text with its own encoding rules inside an HTML body.</summary>
internal sealed class MailMergeEmbedded : MailMergeNode {
    internal MailMergeEmbedded(IReadOnlyList<MailMergeNode> children, MailMergeContext context, bool quoted) {
        Children = children;
        Context = context;
        Quoted = quoted;
    }
    internal IReadOnlyList<MailMergeNode> Children { get; }
    internal MailMergeContext Context { get; }
    /// <summary>Whether the text is an attribute value, written with its quotation marks.</summary>
    internal bool Quoted { get; }
}

/// <summary>Collects the problems and names found while a template is read.</summary>
internal sealed class MailMergeTemplateFindings {
    internal List<EmailDiagnostic> Issues { get; } = new List<EmailDiagnostic>();
    internal HashSet<string> FieldNames { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    internal HashSet<string> SectionNames { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    internal HashSet<string> EachNames { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    /// <summary>Names used outside repeated sections, which only the record itself can supply.</summary>
    internal Dictionary<string, EmailMailMergePart> RecordNames { get; } = new Dictionary<string, EmailMailMergePart>(StringComparer.OrdinalIgnoreCase);

    internal void Add(string code, EmailMailMergePart? part, string name, string message, bool preventsMerge = true) =>
        Issues.Add(new EmailDiagnostic(code, message, preventsMerge ? OfficeDiagnosticSeverity.Error : OfficeDiagnosticSeverity.Warning,
            part == null ? null : name.Length == 0 ? part.ToString() : part + "/" + name, OfficeConversionLossKind.None, "mail-merge"));

    internal void AddNames(IEnumerable<MailMergeNode> nodes, EmailMailMergePart part, bool insideEach = false) {
        foreach (MailMergeNode node in nodes) {
            switch (node) {
                case MailMergeField field:
                    FieldNames.Add(field.Marker.Name);
                    AddRecordName(field.Marker.Name);
                    break;
                case MailMergeSection section:
                    (section.Marker.IsEach ? EachNames : SectionNames).Add(section.Marker.Name);
                    AddRecordName(section.Marker.Name);
                    AddNames(section.Children, part, insideEach || section.Marker.IsEach);
                    break;
                case MailMergeEmbedded embedded:
                    AddNames(embedded.Children, part, insideEach);
                    break;
                case MailMergeMalformed malformed:
                    Add(EmailDiagnosticCodes.MergeMalformedField, part, malformed.Text, MalformedMessage(malformed.Text), preventsMerge: false);
                    break;
            }
        }

        void AddRecordName(string name) {
            if (!insideEach && !RecordNames.ContainsKey(name)) RecordNames.Add(name, part);
        }
    }

    /// <summary>Whether the template mentions a value of the record, directly or as <c>Name.Child</c>.</summary>
    internal bool Uses(string valueName) {
        return Mentions(FieldNames) || Mentions(SectionNames) || Mentions(EachNames);

        bool Mentions(HashSet<string> names) => names.Contains(valueName) || names.Any(name => IsWithin(name) || IsWithin(WithoutThis(name)));

        bool IsWithin(string name) => name.StartsWith(valueName, StringComparison.OrdinalIgnoreCase) &&
            (name.Length == valueName.Length || name[valueName.Length] == '.');
    }

    /// <summary>Turns <c>this.Name</c> into <c>Name</c>. Both read the same value.</summary>
    internal static string WithoutThis(string name) {
        while (name.StartsWith("this.", StringComparison.OrdinalIgnoreCase)) name = name.Substring(5);
        return name;
    }

    internal static string MalformedMessage(string text) =>
        "'" + text + "' is not a merge field, so it was left in the message. The braces may be split by a line break or another element.";
}
