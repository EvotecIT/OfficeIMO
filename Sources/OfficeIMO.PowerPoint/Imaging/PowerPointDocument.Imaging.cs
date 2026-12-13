using OfficeIMO.Core.Internal;
#pragma warning disable RS0026 // The required consumer selects the streaming ToImages overload.
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Streams the selected slide images to a consumer without retaining earlier payloads.</summary>
        /// <param name="consumer">Receives each image in selector order.</param>
        /// <param name="options">Format, slide selection and rendering settings; null exports every visible slide as PNG.</param>
        /// <param name="cancellationToken">Token used to cancel rendering.</param>
        public void ToImages(
            OfficeImageExportConsumer consumer,
            PowerPointImageExportOptions? options = null,
            CancellationToken cancellationToken = default) =>
            OfficeImageReportDelivery.Images(options, "PowerPoint", consumer, each => {
                ArgumentNullException.ThrowIfNull(consumer);
                ThrowIfDisposed();
                CreateImageExportBatchOperation(options).ExportEach(each, cancellationToken);
            });
    }
}
