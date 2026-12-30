using System.Collections;
using System.Management.Automation;
using System.Reflection;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

namespace PSWriteOffice.Foundation;

/// <summary>Binds typed read options, common option hashtables, or a format-keyed ReaderAllOptions hashtable.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field)]
public sealed class OfficeReadOptionsTransformationAttribute : ArgumentTransformationAttribute {
    /// <inheritdoc />
    public override object Transform(EngineIntrinsics engineIntrinsics, object inputData) {
        object? input = OfficeArgumentValue.Unwrap(inputData);
        object[] values = input is object[] array ? array : new[] { input! };
        return values.Select(item => {
            object? value = OfficeArgumentValue.Unwrap(item);
            if (value is not IDictionary dictionary) return value!;
            bool common = dictionary.Keys.Cast<object>().All(key => key is string name &&
                typeof(ReaderOptions).GetProperty(name, BindingFlags.IgnoreCase | BindingFlags.Public | BindingFlags.Instance) != null);
            object options = new OfficeOptionsTransformationAttribute(common ? typeof(ReaderOptions) : typeof(ReaderAllOptions)).Transform(engineIntrinsics, value);
            // A folder policy that names no file limit keeps the 500 files of the reading cmdlets.
            if (options is ReaderOptions { FolderOptions: { } folder }
                && Find(dictionary, nameof(ReaderOptions.FolderOptions)) is { } policy && OfficeArgumentValue.Unwrap(policy.Value) is IDictionary limits
                && Find(limits, nameof(ReaderFolderOptions.MaxFiles)) == null)
                folder.MaxFiles = 500;
            return options;
        }).ToArray();
    }

    // Option names are matched as the options binder matches them, without regard to case.
    private static DictionaryEntry? Find(IDictionary values, string name) =>
        values.Cast<DictionaryEntry>().Where(entry => string.Equals(entry.Key as string, name, StringComparison.OrdinalIgnoreCase))
            .Select(static entry => (DictionaryEntry?)entry).LastOrDefault();
}
