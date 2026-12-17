using System.Reflection;
using System.Runtime.CompilerServices;
using OfficeIMO.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Rtf;
using OfficeIMO.MarkdownRenderer.IntelligenceX;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class AuthoringParityTests {
    [Fact]
    public void ImageOptimizationCopiesEverySupportedResamplingMode() {
        foreach (var mode in Enum.GetValues<OfficeRasterResamplingMode>()) {
            Assert.Equal(mode, new Word.WordImageOptimizationOptions { ResamplingMode = mode }.Clone().ResamplingMode);
            Assert.Equal(mode, new PdfImageOptimizationOptions { ResamplingMode = mode }.Clone().ResamplingMode);
        }
        var invalid = (OfficeRasterResamplingMode)int.MaxValue;
        Assert.Throws<ArgumentOutOfRangeException>(() => new Word.WordImageOptimizationOptions { ResamplingMode = invalid }.Clone());
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfImageOptimizationOptions { ResamplingMode = invalid }.Clone());
    }

    [Fact]
    public void PdfWhitespaceSurvivesReassignmentAndCloningWithOneSetting() {
        var settings = new PdfCreateOptions();
        Assert.DoesNotContain(typeof(PdfCreateOptions).GetProperties(), p => p.Name == "PreserveTextWhitespace");
        foreach (var mode in Enum.GetValues<PdfTextWhitespaceMode>()) {
            settings.TextWhitespaceMode(mode);
            var copy = settings.Clone();
            copy.TextWhitespaceMode = settings.TextWhitespaceMode;
            Assert.Equal(mode, copy.TextWhitespaceMode);
        }
    }

    [Fact]
    public void NullClearsRtfColorsWithoutChoosingAnIndexOverload() {
        var paragraph = new RtfParagraph();
        var run = paragraph.AddText("A");
        var row = new RtfTable().AddRow();
        var cell = row.AddCell();
        paragraph.BackgroundColor(OfficeColor.Black).BackgroundColor(null);
        run.CharacterBackgroundColor(OfficeColor.Black).CharacterBackgroundColor(null);
        row.BackgroundColor(OfficeColor.Black).BackgroundColor(null);
        cell.BackgroundColor(OfficeColor.Black).BackgroundColor(null);
        Assert.Null(paragraph.BackgroundColor);
        Assert.Null(run.CharacterBackgroundColor);
        Assert.Null(row.BackgroundColor);
        Assert.Null(cell.BackgroundColor);
    }

    [Fact]
    public void WordListAcceptsEmptyTextAndNamedInsertionPoint() {
        using var document = Word.WordDocument.Create();
        var list = document.AddList(Word.WordListStyle.Numbered);
        var anchor = document.AddParagraph("Anchor");
        document.AddParagraph("Last");
        var empty = list.AddItem(wordParagraph: anchor);
        list.AddItem("Middle", wordParagraph: anchor);
        var other = document.AddList(Word.WordListStyle.Bulleted);
        Assert.True(string.IsNullOrEmpty(other.AddItem(null).Text));
        Assert.True(string.IsNullOrEmpty(empty.Text));
        Assert.Equal(new[] { "Anchor", "Middle", "Last" }, document.Paragraphs.Select(p => p.Text).Where(s => !string.IsNullOrEmpty(s)));
    }

    [Fact]
    public void MarkdownNullInputsBindWithoutCallerCasts() {
        Assert.Empty(IntelligenceXVisualFenceOptions.Parse(null).Language);
        Assert.Empty(IntelligenceXVisualFenceOptions.FromFenceInfo(null).Language);
        var visitor = new CountingVisitor();
        visitor.Visit(null);
        visitor.VisitMany(null);
        visitor.VisitMany([Markdown.MarkdownDocument.Create()]);
        Assert.Equal(1, visitor.Documents);
    }

    private sealed class CountingVisitor : Markdown.MarkdownVisitor {
        public int Documents { get; private set; }
        protected override void VisitDocument(Markdown.MarkdownDocument document) => Documents++;
    }

    [Fact]
    public void CancellationCanBeSuppliedByTheSameNamedArgument() {
        var offenders = OptionsContractTests.PublicMethods()
            .Where(m => m.DeclaringType!.BaseType != typeof(MulticastDelegate))
            .Where(m => m.GetParameters().Any(p => p.ParameterType == typeof(CancellationToken)
                && (p.Name != "cancellationToken" || p.Position != m.GetParameters().Length - 1)))
            .Select(OptionsContractTests.Describe);
        Assert.Empty(offenders);
    }

    [Fact]
    public void SwitchingOneArgumentTypePreservesSharedOptionalDefaults() {
        var groups = OptionsContractTests.PublicMethods()
            .Where(m => m.GetParameters().Any(p => p.HasDefaultValue))
            .GroupBy(m => (m.DeclaringType, m.Name, m.IsStatic, Arity: m.GetGenericArguments().Length, Count: m.GetParameters().Length));
        var failures = new List<string>();
        foreach (var group in groups) {
            var methods = group.ToArray();
            for (int i = 0; i < methods.Length; i++) {
                foreach (var other in methods.Skip(i + 1)) {
                    var pairs = methods[i].GetParameters().Zip(other.GetParameters()).ToArray();
                    if (pairs.Count(p => p.First.ParameterType != p.Second.ParameterType) != 1) continue;
                    foreach (var (a, b) in pairs) {
                        if (a.ParameterType == b.ParameterType && a.Name == b.Name && a.HasDefaultValue &&
                            b.HasDefaultValue && !Equals(a.DefaultValue, b.DefaultValue))
                            failures.Add($"{methods[i]} and {other} disagree on the default for {a.Name}");
                    }
                }
            }
        }
        Assert.Empty(failures);
    }

    [Fact]
    public void VariadicOverloadsDoNotCompeteForTheSameEmptyCall() {
        var candidates = OptionsContractTests.PublicMethods()
            .Where(m => m.GetParameters().LastOrDefault()?.IsDefined(typeof(ParamArrayAttribute)) == true);
        var conflicts = candidates.GroupBy(m => (m.DeclaringType, m.Name, m.IsStatic, Arity: m.GetGenericArguments().Length,
            Required: string.Join(",", m.GetParameters().SkipLast(1).Where(p => !p.IsOptional).Select(p => p.ParameterType.ToString()))))
            .Where(g => g.Count() > 1).SelectMany(g => g.Select(OptionsContractTests.Describe));
        Assert.Empty(conflicts);
    }

    [Fact]
    public void FluentBooleanAndEnumValuesAgreeWithAssignmentOnFreshOptions() {
        var failures = new List<string>();
        foreach (MethodInfo method in OptionsContractTests.PublicMethods()) {
            if (!method.IsDefined(typeof(ExtensionAttribute)) || method.ContainsGenericParameters ||
                method.GetParameters() is not [var receiver, var argument]) continue;
            Type owner = receiver.ParameterType;
            if (owner != method.ReturnType || owner.IsAbstract || !owner.Name.EndsWith("Options", StringComparison.Ordinal)
                || owner.GetConstructor(Type.EmptyTypes) == null) continue;
            Type type = Nullable.GetUnderlyingType(argument.ParameterType) ?? argument.ParameterType;
            if (type != typeof(bool) && !type.IsEnum) continue;
            PropertyInfo? property = owner.GetProperty(method.Name);
            if (property?.PropertyType != argument.ParameterType || property.SetMethod?.IsPublic != true
                || property.GetMethod?.IsPublic != true) continue;

            foreach (object value in type.IsEnum ? Enum.GetValues(type) : new[] { false, true }) {
                object direct = Activator.CreateInstance(owner)!;
                try {
                    property.SetValue(direct, value);
                } catch (TargetInvocationException e) when (e.InnerException is ArgumentException) {
                    // A read-side sentinel (for example an unknown PDF field alignment) may be invalid for writing.
                    continue;
                }

                object fluent = Activator.CreateInstance(owner)!;
                object? result = method.Invoke(null, [fluent, value]);
                if (!ReferenceEquals(fluent, result) || !Equals(property.GetValue(direct), property.GetValue(fluent)))
                    failures.Add($"{owner}.{method.Name}({value}) returned {property.GetValue(fluent)} instead of {property.GetValue(direct)}");
            }
        }
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
    }

    [Fact]
    public void PdfFallbackSelectionCanBeResetAfterTheInitialAssignment() {
        var options = new PdfCreateOptions { TextFallbacks = PdfTextFallbackFeatures.None };
        options.TextFallbacks(PdfTextFallbackFeatures.DocumentFont);
        Assert.Equal(PdfTextFallbackFeatures.DocumentFont, options.TextFallbacks);
        options.TextFallbacks(PdfTextFallbackFeatures.None);
        Assert.Equal(PdfTextFallbackFeatures.None, options.TextFallbacks);
    }
}
