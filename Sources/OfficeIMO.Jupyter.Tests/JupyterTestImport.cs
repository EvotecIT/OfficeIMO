using OfficeIMO.Jupyter.Import;

namespace OfficeIMO.Jupyter.Tests;

/// <summary>Imports a notebook and pairs it with the report delivered through <see cref="JupyterImportOptions.OnReport"/>.</summary>
internal static class JupyterTestImport {
    internal static OfficeConversionResult<JupyterDocument> Load(string path, JupyterImportFormat format, JupyterImportOptions? options = null) =>
        Capture(options, effective => JupyterImporter.Load(path, format, effective));

    internal static OfficeConversionResult<JupyterDocument> Load(Stream stream, JupyterImportFormat format, JupyterImportOptions? options = null) =>
        Capture(options, effective => JupyterImporter.Load(stream, format, effective));

    internal static OfficeConversionResult<JupyterDocument> Load(ReadOnlyMemory<byte> bytes, JupyterImportFormat format, JupyterImportOptions? options = null) =>
        Capture(options, effective => JupyterImporter.Load(bytes, format, effective));

    internal static OfficeConversionResult<JupyterDocument> Load(byte[] bytes, JupyterImportFormat format, JupyterImportOptions? options = null) =>
        Load(bytes.AsMemory(), format, options);

    private static OfficeConversionResult<JupyterDocument> Capture(JupyterImportOptions? options, Func<JupyterImportOptions, JupyterDocument> load) {
        OfficeConversionReport? report = null;
        options ??= new JupyterImportOptions();
        options.OnReport = delivered => report = delivered;
        JupyterDocument document = load(options);
        return new OfficeConversionResult<JupyterDocument>(document, report!);
    }
}
