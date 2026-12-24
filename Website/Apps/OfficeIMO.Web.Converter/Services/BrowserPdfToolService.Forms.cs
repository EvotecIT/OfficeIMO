using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Web.Converter.Models;

namespace OfficeIMO.Web.Converter.Services;

internal sealed partial class BrowserPdfToolService {
    /// <summary>Reads the fields of a form and where each one sits on its page as displayed.</summary>
    internal static PdfFormView ReadForm(SelectedDocument file) {
        using PdfDocument document = Open(file);
        PdfFormInteractionInfo info = document.Forms.GetForInteraction();
        var places = new Dictionary<int, PdfPagePlacement>();
        foreach (int page in info.Fields.SelectMany(static field => field.Widgets).Select(static widget => widget.PageNumber).OfType<int>().Distinct().Order()) {
            PdfPageInteractionMap map = document.GetEditingInteractions(page);
            foreach (PdfPageInteractionRegion region in map.Regions) {
                if (region.Kind != PdfInteractionKind.FormWidget || region.ObjectNumber is not int number) continue;
                places[number] = new PdfPagePlacement(page, region.Quad.Left / map.Width, region.Quad.Top / map.Height, region.Quad.Width / map.Width, region.Quad.Height / map.Height);
            }
        }

        var fields = new List<PdfFormFieldView>();
        foreach (PdfFormField field in info.Fields) {
            if (string.IsNullOrEmpty(field.Name)) continue;
            PdfFormWidgetView[] widgets = field.Widgets
                .Where(widget => !widget.IsHidden && !widget.IsNoView && widget.ObjectNumber is int number && places.ContainsKey(number))
                .Select(widget => new PdfFormWidgetView(places[widget.ObjectNumber!.Value],
                    field.IsCheckBox || field.IsRadioButton ? widget.NormalAppearanceStates.FirstOrDefault(static state => state != "Off")
                        // A checkbox without a drawing of its own gets one when it is filled in, for the state "Yes".
                        ?? (field.IsCheckBox && field.Widgets.All(static other => other.NormalAppearanceStates.All(static state => state == "Off")) ? "Yes" : null) : null))
                .ToArray();
            if (widgets.Length == 0) continue;
            fields.Add(new PdfFormFieldView(
                field.Name,
                string.IsNullOrWhiteSpace(field.AlternateName) ? field.Name : field.AlternateName,
                KindOf(field),
                field.Values.ToArray(),
                field.Options.Select(static option => new PdfFormOptionView(option.ExportValue, option.DisplayText)).ToArray(),
                field.IsReadOnly,
                field.IsRequired,
                field.IsMultiline,
                field.IsPassword,
                field.MaxLength,
                field.AllowsMultipleSelection,
                field.IsEditableChoice,
                widgets));
        }
        PdfDocumentPreflight preflight = document.PlanMutation(PdfMutationOperation.FillFormFields).Preflight;
        return new PdfFormView(fields, document.Inspect().PageCount, info.HasXfa, preflight.Probe.HasSignatures);
    }

    private static PdfToolExecution FillForm(PdfToolRequest request, PdfFormFillSettings settings) {
        SelectedDocument file = request.Files[0];
        using PdfDocument document = Open(file);
        PdfFormInteractionInfo info = document.Forms.GetForInteraction();
        Dictionary<string, PdfFormField> fields = info.Fields.Where(static field => !string.IsNullOrEmpty(field.Name))
            .GroupBy(static field => field.Name!, StringComparer.Ordinal).ToDictionary(static group => group.Key, static group => group.First(), StringComparer.Ordinal);
        if (settings.Values.Count == 0 && !settings.Flatten) throw new InvalidOperationException("Fill in at least one field first.");
        var values = new Dictionary<string, PdfFormFieldValue>(StringComparer.Ordinal);
        foreach ((string name, string[] value) in settings.Values) {
            if (!fields.TryGetValue(name, out PdfFormField? field)) throw new ArgumentException($"The form has no field “{name}”.", nameof(settings));
            if (field.IsReadOnly || field.IsSignatureField || field.IsPushButton) throw new ArgumentException($"The field “{name}” can't be filled in.", nameof(settings));
            if (field.IsTextField && field.MaxLength is int longest && value.Any(text => text.EnumerateRunes().Count() > longest)) {
                throw new ArgumentException($"“{field.AlternateName ?? name}” takes up to {longest} characters.", nameof(settings));
            }
            // A list with nothing selected is stored as an empty value.
            values[name] = PdfFormFieldValue.FromValues(value.Length == 0 ? [string.Empty] : value);
        }

        PdfMutationPlan plan = document.PlanMutation(
            values.Count == 0 ? PdfMutationOperation.FlattenFormFields
            : settings.Flatten ? PdfMutationOperation.FillAndFlattenFormFields
            : PdfMutationOperation.FillFormFields, values.Keys);
        bool signed = plan.Preflight.Probe.HasSignatures;
        if (signed && settings.Flatten) {
            throw new NotSupportedException("This PDF has a digital signature. Turn off “Lock the answers”, because that would rewrite its pages and break the signature.");
        }
        if (!plan.CanExecute) {
            throw new NotSupportedException(signed
                ? "This PDF has a digital signature that doesn't allow the form to change, so nothing was changed."
                : settings.Flatten
                    ? "The answers in this PDF can't be locked. Turn off “Lock the answers” to save a copy that stays editable."
                    : "This PDF doesn't allow its form to be filled in. " + plan.Summary);
        }

        var messages = new List<PdfToolMessage>();
        // The form's own font writes ordinary text. Characters outside Latin-1 need an embedded one.
        bool needsFont = WrittenText(info, settings).Any(static text => text.Any(static character => character > 0xFF));
        PdfEmbeddedFontFamily? font = needsFont ? BrowserPortablePdfProfile.DefaultPdfFontFamily : null;
        PdfEmbeddedFontFallbackSet? fallbacks = needsFont ? BrowserPortablePdfProfile.PdfFontFallbacks : null;
        var filler = new PdfFormFillerOptions { Flatten = settings.Flatten, AppearanceFontFamily = font, AppearanceFontFallbacks = fallbacks };
        // An added revision keeps a signature valid. It is also how the old Adobe copy of the answers is dropped.
        if (!settings.Flatten && (plan.ExecutionMode == PdfMutationExecutionMode.AppendOnly || info.HasXfa && plan.AppendOnlyAvailable)) {
            document.Forms.AppendRevision(values, new PdfIncrementalFormFieldUpdateOptions {
                GenerateAppearanceStreams = true,
                KeepNeedAppearances = false,
                AppearanceFontFamily = font,
                AppearanceFontFallbacks = fallbacks,
                XfaHandling = signed ? PdfFormXfaHandling.Preserve : PdfFormXfaHandling.Remove
            });
            if (info.HasXfa && signed) messages.Add(new("Adobe form data kept", "This form also carries Adobe XFA data, which still holds the old answers. Adobe Reader may show those.", "ocx-dot--warn"));
        } else if (values.Count == 0) {
            document.Forms.Flatten(filler);
        } else {
            document.Forms.Fill(values, filler);
        }
        byte[] bytes = document.ToBytes();
        int pages = document.Inspect().PageCount;
        string count = values.Count == 1 ? "1 field changed. " : values.Count == 0 ? "" : $"{values.Count} fields changed. ";
        return new PdfToolExecution(
            PdfArtifact(bytes, OutputName(file, "filled")),
            settings.Flatten
                ? $"{count}The answers are now part of the page and can't be edited."
                : $"{count}The form can still be edited in a PDF app.",
            pages,
            messages,
            new Dictionary<string, string>(StringComparer.Ordinal) {
                ["changedFields"] = values.Count.ToString(CultureInfo.InvariantCulture),
                ["flattened"] = settings.Flatten.ToString(),
                ["signaturesKept"] = signed.ToString()
            });
    }

    /// <summary>Text that saving the form can draw, to choose the fonts for it.</summary>
    internal static string[] WrittenText(SelectedDocument file, PdfFormFillSettings settings) {
        using PdfDocument document = Open(file);
        return WrittenText(document.Forms.GetForInteraction(), settings).ToArray();
    }

    private static IEnumerable<string> WrittenText(PdfFormInteractionInfo info, PdfFormFillSettings settings) {
        foreach (PdfFormField field in info.Fields) {
            string[]? answer = field.Name is { } name && settings.Values.TryGetValue(name, out string[]? given) ? given : null;
            // Locking the answers can redraw those already in the form too.
            if (answer is null && !settings.Flatten) continue;
            string[] values = answer ?? field.Values.ToArray();
            foreach (string value in values) yield return value;
            // A list shows all its choices, a dropdown the label of the chosen one.
            foreach (PdfFormFieldOption option in field.IsChoiceField ? field.Options : []) {
                if (!field.IsCombo || values.Contains(option.ExportValue, StringComparer.Ordinal)) yield return option.DisplayText ?? string.Empty;
            }
        }
    }

    private static string KindOf(PdfFormField field) =>
        field.IsTextField ? "text" : field.IsCheckBox ? "checkbox" : field.IsRadioButton ? "radio" : field.IsPushButton ? "button"
        : field.IsChoiceField ? (field.IsCombo ? "combo" : "list") : field.IsSignatureField ? "signature" : "other";
}
