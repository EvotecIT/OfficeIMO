namespace OfficeIMO.Drawing;

/// <summary>Consumes one result from a streaming batch export.</summary>
internal delegate void OfficeImageExportConsumer(OfficeImageExportResult result);

/// <summary>Asynchronously consumes one result from a streaming batch export.</summary>
internal delegate Task OfficeImageExportAsyncConsumer(
    OfficeImageExportResult result,
    CancellationToken cancellationToken);
