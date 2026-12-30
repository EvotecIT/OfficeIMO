namespace OfficeIMO.Rtf;

/// <summary>
/// RTF field with instruction text and rich inline result content.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfField : IRtfInline {
    private string _instruction = string.Empty;

    /// <summary>Creates an RTF field.</summary>
    public RtfField(string instruction) {
        Instruction = instruction;
    }

    /// <summary>Raw field instruction text, for example <c>PAGE \* MERGEFORMAT</c>.</summary>
    public string Instruction {
        get => _instruction;
        set {
            _instruction = value ?? throw new ArgumentNullException(nameof(Instruction));
            FieldCode = RtfFieldCodeSyntax.Parse(_instruction);
            HyperlinkField = RtfHyperlinkField.Parse(FieldCode);
        }
    }

    /// <summary>Lossless typed syntax for <see cref="Instruction"/>.</summary>
    public RtfFieldCodeSyntax FieldCode { get; private set; } = RtfFieldCodeSyntax.Parse(string.Empty);

    /// <summary>Visible field result content.</summary>
    public RtfParagraph Result { get; private set; } = new RtfParagraph();

    /// <summary>Parsed metadata for <c>HYPERLINK</c> fields. The raw <see cref="Instruction"/> remains authoritative.</summary>
    public RtfHyperlinkField? HyperlinkField { get; set; }

    /// <summary>Gets whether this is a Word <c>EQ</c> mathematical equation field.</summary>
    public bool IsEquation {
        get {
            return string.Equals(FieldCode.Keyword, "EQ", StringComparison.OrdinalIgnoreCase);
        }
    }

    /// <summary>Parsed hyperlink target for <c>HYPERLINK</c> fields.</summary>
    public Uri? Hyperlink {
        get => HyperlinkField?.Target;
        set {
            if (value == null) {
                if (HyperlinkField != null) {
                    HyperlinkField.Target = null;
                }

                return;
            }

            HyperlinkField ??= new RtfHyperlinkField();
            HyperlinkField.Target = value;
        }
    }

    /// <summary>Creates hyperlink field metadata if it does not already exist and returns it.</summary>
    public RtfHyperlinkField GetOrCreateHyperlinkField() {
        HyperlinkField ??= new RtfHyperlinkField();
        return HyperlinkField;
    }

    /// <summary>Optional Word form-field metadata from an RTF <c>\ffdata</c> destination.</summary>
    [PowerForge.Fluent.NoFluent]
    public RtfFormFieldData? FormFieldData { get; set; }

    /// <summary>Whether a tracked change deleted the whole field when it was read. The runs of the result carry their own state.</summary>
    internal bool IsDeleted { get; set; }

    /// <summary>Creates form-field metadata if it does not already exist and returns it.</summary>
    public RtfFormFieldData GetOrCreateFormFieldData() {
        FormFieldData ??= new RtfFormFieldData();
        return FormFieldData;
    }

    /// <summary>Configures Word form-field metadata for this field.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfField SetFormFieldData(Action<RtfFormFieldData> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(GetOrCreateFormFieldData());
        return this;
    }

    /// <summary>Adds visible result text.</summary>
    public RtfRun AddText(string text) {
        return Result.AddText(text);
    }

    /// <summary>Returns visible field result text.</summary>
    public string ToPlainText() {
        return Result.ToPlainText();
    }

}
