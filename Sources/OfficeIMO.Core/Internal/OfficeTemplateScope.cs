using System.Collections;
using System.Collections.Concurrent;
using System.Collections.ObjectModel;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;

namespace OfficeIMO.Core.Internal;

/// <summary>
/// Resolves template names such as <c>Customer.Name</c> and <c>this</c> against nested dictionaries, starting at the
/// innermost repeated row. Word templates and email mail merge share it, so a name means the same in both.
/// </summary>
internal sealed class OfficeTemplateScope {
    private static readonly ConcurrentDictionary<Type, IReadOnlyDictionary<string, PropertyInfo>> PropertyCache =
        new ConcurrentDictionary<Type, IReadOnlyDictionary<string, PropertyInfo>>();

    internal OfficeTemplateScope(object? value, OfficeTemplateScope? parent, bool allowReflection) {
        Value = value;
        Parent = parent;
        AllowReflection = allowReflection;
    }

    internal object? Value { get; }
    internal OfficeTemplateScope? Parent { get; }
    internal bool AllowReflection { get; }

    internal bool TryResolve(string path, out object? value) {
        for (OfficeTemplateScope? scope = this; scope != null; scope = scope.Parent) {
            if (TryResolveWithin(scope.Value, path, scope.AllowReflection, out value)) return true;
        }
        value = null;
        return false;
    }

    /// <summary>Reads a repeated block's rows. Text and bytes are single values, not rows.</summary>
    internal static bool TryGetEnumerable(object? value, out IEnumerable? enumerable) {
        if (value is IEnumerable items && value is not string && value is not byte[]) {
            enumerable = items;
            return true;
        }
        enumerable = null;
        return false;
    }

    /// <summary>Whether a value has one text form a placeholder can show.</summary>
    internal static bool IsScalar(object? value) {
        if (value == null) return true;
        Type type = value.GetType();
        return type.IsPrimitive || type.IsEnum || value is string || value is decimal || value is DateTime
            || value is DateTimeOffset || value is TimeSpan || value is Guid || value is Uri;
    }

    private static bool TryResolveWithin(object? source, string path, bool allowReflection, out object? value) {
        if (TryGetValue(source, path, allowReflection, out value)) return true;

        string[] segments = path.Split('.');
        if (segments.Length < 2 || !TryGetValue(source, segments[0], allowReflection, out value)) return false;
        for (int index = 1; index < segments.Length; index++) {
            if (!TryGetValue(value, segments[index], allowReflection, out value)) return false;
        }
        return true;
    }

    [UnconditionalSuppressMessage(
        "Trimming",
        "IL2070",
        Justification = "Reflection is enabled only by RequiresUnreferencedCode entry points; dictionary binding never enters this branch.")]
    private static bool TryGetValue(object? source, string name, bool allowReflection, out object? value) {
        if (source == null) {
            value = null;
            return false;
        }
        if (string.Equals(name, "this", StringComparison.OrdinalIgnoreCase)) {
            value = source;
            return true;
        }
        if (source is IReadOnlyDictionary<string, object?> readOnly && TryGetDictionaryValue(readOnly, name, out value)) return true;
        if (source is IDictionary<string, object?> dictionary && TryGetDictionaryValue(dictionary, name, out value)) return true;
        if (source is IDictionary legacy) {
            foreach (DictionaryEntry entry in legacy) {
                if (entry.Key is string key && string.Equals(key, name, StringComparison.OrdinalIgnoreCase)) {
                    value = entry.Value;
                    return true;
                }
            }
        }
        if (allowReflection) {
            IReadOnlyDictionary<string, PropertyInfo> properties = PropertyCache.GetOrAdd(source.GetType(), static type =>
                new ReadOnlyDictionary<string, PropertyInfo>(type.GetProperties(BindingFlags.Instance | BindingFlags.Public)
                    .Where(static property => property.CanRead && property.GetIndexParameters().Length == 0)
                    .ToDictionary(static property => property.Name, StringComparer.OrdinalIgnoreCase)));
            if (properties.TryGetValue(name, out PropertyInfo? property)) {
                value = property.GetValue(source);
                return true;
            }
        }
        value = null;
        return false;
    }

    private static bool TryGetDictionaryValue<TDictionary>(TDictionary dictionary, string name, out object? value)
        where TDictionary : IEnumerable<KeyValuePair<string, object?>> {
        foreach (KeyValuePair<string, object?> pair in dictionary) {
            if (string.Equals(pair.Key, name, StringComparison.OrdinalIgnoreCase)) {
                value = pair.Value;
                return true;
            }
        }
        value = null;
        return false;
    }
}
