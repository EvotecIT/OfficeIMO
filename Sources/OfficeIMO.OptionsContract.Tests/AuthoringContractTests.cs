using System.Reflection;
using System.Runtime.CompilerServices;
using OfficeIMO.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class AuthoringContractTests {
    [Fact]
    public void DocumentInputsCanBeSuppliedByTheirCommonArgumentName() {
        foreach (MethodInfo method in OptionsContractTests.PublicMethods()) {
            if (!method.IsStatic || method.ReturnType != method.DeclaringType ||
                !method.ReturnType.Name.EndsWith("Document", StringComparison.Ordinal) &&
                !method.ReturnType.Name.EndsWith("Mailbox", StringComparison.Ordinal)) continue;
            if (method.GetParameters() is not [var input, ..]) continue;
            if (method.Name == "Parse" && input.ParameterType == typeof(string))
                Assert.True(input.Name == "text", $"{method} should accept text:");
            if (method.Name == "Load" && input.ParameterType == typeof(ReadOnlyMemory<byte>))
                Assert.True(input.Name == "bytes", $"{method} should accept bytes:");
        }
    }

    [Theory]
    [InlineData(typeof(Visio.Diagrams.VisioGraphDiagramBuilder))]
    [InlineData(typeof(Visio.Diagrams.VisioNetworkTopologyDiagramBuilder))]
    public void GroupingDiagramNodesHasOneSharedVerb(Type builder) {
        MethodInfo group = Assert.Single(builder.GetMethods(), method => method.ReturnType == builder
            && method.GetParameters() is [{ ParameterType: var id }, { ParameterType: var text }, { ParameterType: var nodes }]
            && id == typeof(string) && text == typeof(string) && nodes == typeof(string[]));
        Assert.Equal("Zone", group.Name);
    }

    [Fact]
    public void BatchImageConsumptionStaysInsideTheWriters() {
        var callbacks = OptionsContractTests.ShippedTypes().Where(type => type.BaseType == typeof(MulticastDelegate)
            && type.GetMethod("Invoke")!.GetParameters().Any(p => p.ParameterType == typeof(OfficeImageExportResult)));
        Assert.Empty(callbacks);
    }

    [Fact]
    public void RtfParagraphsAndTablesSharePositioningAndBorderValues() {
        foreach (string name in new[] { "HorizontalAnchor", "VerticalAnchor", "HorizontalPosition", "VerticalPosition" }) {
            Type frameType = typeof(Rtf.RtfParagraphFrame).GetProperty(name)!.PropertyType;
            Assert.Equal(frameType, typeof(Rtf.RtfTableRow).GetProperty(name)!.PropertyType);
        }
        foreach (Type border in new[] { typeof(Rtf.RtfParagraphBorder), typeof(Rtf.RtfCharacterBorder),
            typeof(Rtf.RtfTableRowBorder), typeof(Rtf.RtfTableCellBorder) })
            Assert.Equal(typeof(Rtf.RtfBorderStyle), border.GetProperty("Style")!.PropertyType);
    }

    private static IEnumerable<MethodInfo> FluentSetters() => OptionsContractTests.PublicMethods()
        .Where(m => m.IsDefined(typeof(ExtensionAttribute)) && !m.ContainsGenericParameters
            && m.GetParameters() is [var receiver, _] && receiver.ParameterType == m.ReturnType);

    [Fact]
    public void FluentSettersDoNotCompeteWithTheirNullableCounterpart() {
        var scopes = OptionsContractTests.PublicMethods().Where(m => !m.IsStatic && m.ReturnType == m.DeclaringType
            && m.ReturnType.Name.EndsWith("Scope", StringComparison.Ordinal) && m.GetParameters().Length == 1);
        foreach (var group in FluentSetters().Concat(scopes).GroupBy(m => (m.ReturnType, m.Name))) {
            var parameters = group.Select(m => m.GetParameters()[^1].ParameterType).ToHashSet();
            foreach (Type parameter in parameters)
                if (Nullable.GetUnderlyingType(parameter) is Type value)
                    Assert.False(parameters.Contains(value), $"{group.Key} has setters for both {value} and {parameter}");
        }
    }

    [Fact]
    public void ChildConfigurationWorksOnNewOptionsWithoutSeedingTheProperty() {
        var failures = new List<string>();
        foreach (MethodInfo setter in FluentSetters()) {
            Type owner = setter.ReturnType;
            Type parameter = setter.GetParameters()[1].ParameterType;
            if (!owner.Name.EndsWith("Options", StringComparison.Ordinal) || owner.IsAbstract ||
                owner.GetConstructor(Type.EmptyTypes) == null || !parameter.IsGenericType ||
                parameter.GetGenericTypeDefinition() != typeof(Action<>)) continue;
            Type child = parameter.GetGenericArguments()[0];
            if (owner.GetProperty(setter.Name) is not { CanRead: true } property || property.PropertyType != child) continue;
            object instance = Activator.CreateInstance(owner)!;
            int calls = 0;
            Action<object> observe = value => {
                Assert.NotNull(value);
                calls++;
            };
            try {
                setter.Invoke(null, [instance, Delegate.CreateDelegate(parameter, observe.Target, observe.Method)]);
                if (calls != 1 || property.GetValue(instance) == null)
                    failures.Add($"{owner}.{setter.Name} must configure one child and retain it");
            } catch (TargetInvocationException e) {
                failures.Add($"{owner}.{setter.Name} failed on fresh options: {e.GetBaseException().Message}");
            }
        }
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
    }

    [Fact]
    public void UntypedNullClearsTheOutputCultureAndDocumentStyles() {
        var options = new WordSaveOptions().Culture(System.Globalization.CultureInfo.InvariantCulture);
        Assert.Same(options, options.Culture(null));
        Assert.Null(options.Culture);
        using var word = WordDocument.Create();
        var paragraph = word.AddParagraph("Heading").Style(WordParagraphStyle.Heading1).CharacterStyle(WordCharacterStyle.Heading1Char);
        Assert.Equal(WordParagraphStyle.Heading1, paragraph.Style);
        Assert.Equal(WordCharacterStyle.Heading1Char, paragraph.CharacterStyle);
        paragraph.Style(null).CharacterStyle(null);
        Assert.Null(paragraph.Style);
        Assert.Null(paragraph.CharacterStyle);
        using var buffer = new MemoryStream();
        word.Save(buffer);
        buffer.Position = 0;
        using var reopened = WordDocument.Load(buffer);
        var saved = Assert.Single(reopened.Paragraphs);
        Assert.Null(saved.StyleId);
        Assert.Null(saved.CharacterStyleId);
    }

    [Fact]
    public void TableStyleConfigurationCommitsAChangedSnapshot() {
        var options = new PdfCreateOptions();
        OfficeLength width = OfficeLength.Points(4);
        options.DefaultTableStyle(style => style.BorderWidth = width);
        Assert.Equal(width, options.DefaultTableStyle!.BorderWidth);
    }

    [Fact]
    public void TableColumnAlignmentIsIndependentOfPlacement() {
        var table = new PdfTableOptions().Alignment(OfficeAlignment.Center)
            .ColumnAlignment(null).ColumnAlignment(OfficeAlignment.Right);
        Assert.Equal(OfficeAlignment.Center, table.Alignment);
        Assert.Equal(new OfficeAlignment?[] { null, OfficeAlignment.Right }, table.Alignments);
    }
}
