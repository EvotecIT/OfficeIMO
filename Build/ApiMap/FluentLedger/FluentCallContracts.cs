using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace OfficeIMO.Build.ApiMap.Fluent;

/// <summary>Bind calls as consumers do, including inherited generic extensions and overload resolution.</summary>
internal static class FluentCallContracts {
    internal static int Verify(MetadataCatalog catalog, IReadOnlyList<LedgerRow> rows, string framework) {
        var proposals = rows.Where(row => row is { Kind: "property", PowerForge: "generated", Proposed: not null })
            .ToDictionary(row => row.Id, row => row.Proposed!.Split('(')[0], StringComparer.Ordinal);
        var calls = new List<(SyntaxTree Tree, string Call, ITypeSymbol Receiver)>();
        foreach (var type in catalog.Types) {
            bool marked = type.GetAttributes().Any(attr => attr.AttributeClass?.ToString() == "PowerForge.Fluent.FluentAttribute");
            if (type.IsGenericType || type.IsStatic || type.TypeKind != TypeKind.Class ||
                !(marked || type.Name.EndsWith("Options", StringComparison.Ordinal) || type.Name.EndsWith("Request", StringComparison.Ordinal) ||
                  type.Name.EndsWith("Limits", StringComparison.Ordinal) || type.Name.EndsWith("Settings", StringComparison.Ordinal))) continue;

            foreach (var property in type.GetMembers().OfType<IPropertySymbol>()) {
                if (property.GetAttributes().Any(attr => attr.AttributeClass?.ToString() == "PowerForge.Fluent.NoFluentAttribute")) continue;
                if (property.IsStatic || property.SetMethod is not { DeclaredAccessibility: Accessibility.Public, IsInitOnly: false } ||
                    !proposals.TryGetValue(property.GetDocumentationCommentId()!, out string? name)) continue;

                string receiver = type.ToDisplayString(SymbolDisplayFormat.FullyQualifiedFormat);
                string argument = property.Type.ToDisplayString(SymbolDisplayFormat.FullyQualifiedFormat);
                string call = $"target.@{name}(value)";
                string source = $"using {type.ContainingNamespace}; internal class Call{calls.Count} {{ void Check({receiver} target, {argument} value) {{ {call}; }} }}";
                calls.Add((CSharpSyntaxTree.ParseText(source), $"{receiver}.{name}({argument})", type));
            }
        }

        if (calls.Count == 0) throw new InvalidOperationException($"No fluent authoring calls were found for {framework}.");
        var compilation = catalog.Compilation.AddSyntaxTrees(calls.Select(call => call.Tree));
        var errors = compilation.GetDiagnostics()
            .Where(diagnostic => diagnostic.Severity == DiagnosticSeverity.Error)
            .Select(diagnostic => $"{framework} {diagnostic}")
            .ToList();
        foreach (var (tree, call, receiver) in calls) {
            var invocation = tree.GetRoot().DescendantNodes().OfType<InvocationExpressionSyntax>().Single();
            var model = compilation.GetSemanticModel(tree);
            var method = model.GetSymbolInfo(invocation).Symbol as IMethodSymbol;
            if (method == null || !SymbolEqualityComparer.Default.Equals(method.ReturnType, receiver)) {
                errors.Add($"{framework} {call} resolved to {method?.ToString() ?? "no unique method"}");
            }
        }
        if (errors.Count != 0) throw new InvalidOperationException(string.Join(Environment.NewLine, errors));
        return calls.Count;
    }
}
