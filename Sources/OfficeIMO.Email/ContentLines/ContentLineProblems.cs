namespace OfficeIMO.Email;

/// <summary>What is wrong with a line that does not follow the content-line format.</summary>
internal enum ContentLineProblem {
    NoDelimiter,
    Unreadable,
    OutsideComponent,
    MismatchedEnd,
    ComponentName,
    DelimiterParameters
}

/// <summary>The physical line on which the current logical line starts, counted from 1.</summary>
internal sealed class LinePosition {
    internal int Line { get; set; }
}

/// <summary>
/// Collects the lines that do not follow the format. Strict parsing refuses the document at the first one. Otherwise each run of
/// such lines becomes one diagnostic, and only the first runs are listed, so a hostile source cannot fill the report.
/// </summary>
internal sealed class ContentLineProblems {
    private const int MaxListed = 100;
    // An unreadable line costs an exception, so a document that consists of them is refused.
    private const int MaxUnreadable = 10000;

    private readonly LinePosition _position;
    private readonly ICollection<EmailDiagnostic>? _diagnostics;
    private ContentLineProblem _problem;
    private int _first;
    private int _last;
    private int _listed;
    private int _unlisted;
    private int _unreadable;

    internal ContentLineProblems(bool strict, LinePosition position, ICollection<EmailDiagnostic>? diagnostics) {
        IsStrict = strict;
        _position = position;
        _diagnostics = diagnostics;
    }

    internal bool IsStrict { get; }

    internal void Add(ContentLineProblem problem) {
        if (IsStrict) throw new InvalidDataException(StrictMessage(problem));
        int line = _position.Line;
        if (_first != 0 && _problem == problem && line == _last + 1) {
            _last = line;
            return;
        }
        Flush();
        _problem = problem;
        _first = _last = line;
    }

    internal void AddUnreadable(Exception exception) {
        if (++_unreadable > MaxUnreadable)
            throw new InvalidDataException("The content-line document has too many lines that cannot be read.", exception);
        Add(ContentLineProblem.Unreadable);
    }

    internal void AddUnterminated(string component, int line) {
        if (IsStrict) throw new InvalidDataException("The content-line document contains an unterminated component.");
        Flush();
        Report("EMAIL_CONTENT_LINE_COMPONENT_UNTERMINATED", string.Concat("The ", component, " component that starts on line ", Number(line),
            " has no END line. It was read up to the end of the component around it."), Location(line), OfficeConversionLossKind.Approximation);
    }

    internal void Complete() {
        Flush();
        if (_unlisted == 0) return;
        _diagnostics?.Add(new EmailDiagnostic("EMAIL_CONTENT_LINE_PROBLEMS_NOT_LISTED",
            string.Concat("The source has ", Number(_unlisted), " more problems like these. Only the first ", Number(MaxListed), " are listed."),
            OfficeDiagnosticSeverity.Warning, null, OfficeConversionLossKind.Omission));
    }

    private void Flush() {
        if (_first == 0) return;
        bool one = _first == _last;
        string lines = one ? "Line " + Number(_first) : string.Concat("Lines ", Number(_first), " to ", Number(_last));
        bool omitted = _problem != ContentLineProblem.DelimiterParameters;
        Report(omitted ? "EMAIL_CONTENT_LINE_SKIPPED" : "EMAIL_CONTENT_LINE_PARAMETERS_IGNORED", _problem switch {
            ContentLineProblem.NoDelimiter => lines + (one ? " has no colon between a name and a value and was left out." : " have no colon between a name and a value and were left out."),
            ContentLineProblem.OutsideComponent => lines + (one ? " stands outside a component and was left out." : " stand outside a component and were left out."),
            ContentLineProblem.MismatchedEnd => lines + (one ? " ends a component that was not open and was left out." : " end components that were not open and were left out."),
            ContentLineProblem.ComponentName => lines + (one ? " starts a component" : " start components") + " without a valid name. The content was left out.",
            ContentLineProblem.DelimiterParameters => lines + (one ? " has" : " have") + " parameters after BEGIN or END, which were ignored.",
            _ => lines + (one ? " has an invalid name or parameter and was left out." : " have an invalid name or parameter and were left out.")
        }, Location(_first), omitted ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.None);
        _first = _last = 0;
    }

    private void Report(string code, string message, string location, OfficeConversionLossKind lossKind) {
        if (_listed == MaxListed) {
            _unlisted++;
            return;
        }
        _listed++;
        _diagnostics?.Add(new EmailDiagnostic(code, message, OfficeDiagnosticSeverity.Warning, location, lossKind));
    }

    private static string Location(int line) => "line " + Number(line);

    private static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);

    private static string StrictMessage(ContentLineProblem problem) => problem switch {
        ContentLineProblem.NoDelimiter => "A content line does not contain a property/value delimiter.",
        ContentLineProblem.OutsideComponent => "A property was found outside a BEGIN/END component.",
        ContentLineProblem.MismatchedEnd => "The content-line document contains a mismatched END component.",
        ContentLineProblem.DelimiterParameters => "BEGIN and END component delimiters cannot contain parameters.",
        _ => "The content-line document contains an invalid token."
    };
}
