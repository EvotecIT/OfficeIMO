using System.Reflection;
using System.Reflection.Emit;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>
/// Every call gives its report exactly once: as its result, or through OnReport. This checks the second half from the compiled
/// methods, so a new conversion that returns a plain value and forgets the callback fails here.
/// </summary>
public sealed class ReportDeliveryContractTests {
    private const BindingFlags Declared = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly;

    // Methods that convert, load or write in one call. Writers, readers and checks such as CreateWriter or Inspect are not
    // conversions, and a print request gives its report when the job is prepared.
    private static readonly Regex ConversionName = new("^(To(?!PrintRequest$)[A-Z]|Load|Parse$|Export|Write$|Serialize$|Add(Html|Markdown|VisualArtifact)$)", RegexOptions.CultureInvariant);

    private static readonly Dictionary<short, OpCode> OpCodesByValue = typeof(OpCodes).GetFields(BindingFlags.Public | BindingFlags.Static)
        .Select(field => (OpCode)field.GetValue(null)!).ToDictionary(code => code.Value);

    [Fact]
    public void DocumentLoadOptionsAcceptReportCallbacks() {
        var loadOptions = OptionsContractTests.PublicMethods()
            .Where(method => method.Name is "Load" or "LoadAsync" or "Parse")
            .SelectMany(method => method.GetParameters())
            .Select(parameter => parameter.ParameterType)
            .Where(type => type.Name.EndsWith("LoadOptions", StringComparison.Ordinal))
            .Distinct().ToArray();
        Assert.NotEmpty(loadOptions);
        Assert.All(loadOptions, type => Assert.True(TakesOutput(type), type.FullName));
    }

    [Fact]
    public void CallsWithoutAReportInTheirResultDeliverIt() {
        MethodInfo[] methods = OptionsContractTests.PublicMethods().Where(ReturnsAPlainValue).ToArray();
        string[] offenders = methods.Where(method => !Delivers(method, new HashSet<MethodBase>())).Select(OptionsContractTests.Describe).ToArray();

        Assert.True(methods.Length > 50, "The conversions were not found.");
        Assert.True(offenders.Length == 0,
            "Return the value through OfficeReportDelivery, so the caller's OnReport receives the report:\n" + string.Join("\n", offenders));
    }

    private static bool ReturnsAPlainValue(MethodInfo method) {
        Type result = method.ReturnType;
        if (result.IsGenericType && result.GetGenericTypeDefinition() == typeof(Task<>)) result = result.GetGenericArguments()[0];
        // A fluent property assignment such as LoadOptions(value) only stores configuration.
        // Match the actual setter call so a conversion with a similar name still needs a report.
        if (method.IsDefined(typeof(ExtensionAttribute), false) && method.GetParameters() is [var receiver, var value]
            && receiver.ParameterType == method.ReturnType && method.ReturnType.GetProperty(method.Name) is { SetMethod: { } setter } property
            && property.PropertyType == value.ParameterType && Calls(method).Contains(setter)) return false;
        return ConversionName.IsMatch(method.Name) && !typeof(Delegate).IsAssignableFrom(method.DeclaringType) && !method.IsAbstract
            && !method.IsSpecialName && !CarriesAReport(result) && !TakesOutput(result)
            && (method.GetParameters().Any(parameter => TakesOutput(parameter.ParameterType)) || ConfiguredByConstructor(method));
    }

    // A writer that receives its options through the constructor delivers from its instance calls. A request only carries
    // the options to the run that uses them, so returning its captured input is not a conversion.
    private static bool ConfiguredByConstructor(MethodInfo method) => !method.IsStatic
        && !method.DeclaringType!.Name.EndsWith("Request", StringComparison.Ordinal)
        && method.DeclaringType!.GetConstructors().Any(constructor => constructor.GetParameters().Any(parameter => TakesOutput(parameter.ParameterType)));

    private static bool CarriesAReport(Type type) => typeof(OfficeConversionReport).IsAssignableFrom(type)
        || type.GetProperties().Any(property => typeof(OfficeConversionReport).IsAssignableFrom(property.PropertyType)
            || (property.PropertyType.Name.EndsWith("Result", StringComparison.Ordinal) && property.PropertyType != type && CarriesAReport(property.PropertyType)));

    private static bool TakesOutput(Type type) => type.GetProperty(nameof(OfficeOutputOptions.OnReport))?.PropertyType == typeof(Action<OfficeConversionReport>);

    /// <summary>Follows the calls that carry the options, and the closures that hold them, until one hands the report over.</summary>
    private static bool Delivers(MethodBase method, HashSet<MethodBase> visited) {
        if (!visited.Add(method)) return false;
        return Calls(method).Any(called =>
            called.DeclaringType?.Name == "OfficeReportDelivery"
            || (called.DeclaringType == typeof(Action<OfficeConversionReport>) && called.Name == nameof(Action.Invoke))
            || (called.DeclaringType?.Assembly.GetName().Name?.StartsWith("OfficeIMO", StringComparison.Ordinal) == true
                && (called.GetParameters().Any(parameter => TakesOutput(parameter.ParameterType)) || IsGenerated(called))
                && Delivers(called, visited)));
    }

    private static bool IsGenerated(MethodBase method) => method.Name.StartsWith('<')
        || method.DeclaringType!.IsDefined(typeof(CompilerGeneratedAttribute), false);

    private static IEnumerable<MethodBase> Calls(MethodBase method) {
        byte[]? body = method.GetMethodBody()?.GetILAsByteArray();
        if (body == null) yield break;
        // An iterator or async method only starts its state machine.
        if (method.GetCustomAttribute<StateMachineAttribute>() is { } machine) yield return machine.StateMachineType.GetMethod("MoveNext", Declared)!;
        Type[]? typeArguments = method.DeclaringType!.IsGenericType ? method.DeclaringType.GetGenericArguments() : null;
        Type[]? methodArguments = method.IsGenericMethod ? method.GetGenericArguments() : null;
        for (int index = 0; index < body.Length;) {
            OpCode code = OpCodesByValue[body[index] == 0xFE ? unchecked((short)(0xFE00 | body[++index])) : body[index]];
            index++;
            if (code.OperandType == OperandType.InlineMethod) {
                yield return method.Module.ResolveMethod(BitConverter.ToInt32(body, index), typeArguments, methodArguments)!;
            }
            index += code.OperandType switch {
                OperandType.InlineNone => 0,
                OperandType.ShortInlineBrTarget or OperandType.ShortInlineI or OperandType.ShortInlineVar => 1,
                OperandType.InlineVar => 2,
                OperandType.InlineI8 or OperandType.InlineR => 8,
                OperandType.InlineSwitch => 4 + 4 * BitConverter.ToInt32(body, index),
                _ => 4
            };
        }
    }
}
