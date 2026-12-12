using System.Management.Automation;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Binds a Zstandard dictionary from New-OfficeZstandardDictionary, a saved dictionary file or its bytes.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field)]
public sealed class ZstandardDictionaryTransformationAttribute : ArgumentTransformationAttribute {
    /// <inheritdoc />
    public override object? Transform(EngineIntrinsics engineIntrinsics, object inputData) {
        object? value = OfficeArgumentValue.Unwrap(inputData);
        try {
            return value switch {
                null or ZstandardDictionary => value,
                byte[] bytes => ZstandardDictionary.Load(bytes),
                FileInfo file => ZstandardDictionary.Load(File.ReadAllBytes(file.FullName)),
                string path => ZstandardDictionary.Load(File.ReadAllBytes(
                    engineIntrinsics.SessionState.Path.GetUnresolvedProviderPathFromPSPath(path))),
                _ => throw new ArgumentTransformationMetadataException(
                    "Expected a dictionary from New-OfficeZstandardDictionary, a dictionary file path or its bytes.")
            };
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException or ArgumentException or InvalidDataException) {
            throw new ArgumentTransformationMetadataException(error.Message, error);
        }
    }
}
