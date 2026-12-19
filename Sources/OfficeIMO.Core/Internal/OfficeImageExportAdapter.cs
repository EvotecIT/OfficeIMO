using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace OfficeIMO.Drawing;

/// <summary>Connects existing fixed-surface renderers to shared ordered selection, execution and persistence.</summary>
/// <remarks>Render callbacks may run concurrently when <see cref="OfficeImageExportOptions.MaxDegreeOfParallelism"/> is above one,
/// so they must only read the source document.</remarks>
internal static class OfficeImageExportAdapter {
    internal static OfficeImageExportBatchOperation<TOptions> CreateOperation<TSurface, TOptions>(
        IReadOnlyList<TSurface> surfaces, TOptions options,
        Func<TSurface, int, TOptions, CancellationToken, OfficeImageExportResult> render)
        where TOptions : OfficeImageExportOptions {
        void RenderEach(TOptions effective, OfficeImageExportConsumer consumer, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            IReadOnlyList<int> selected = effective.PageSelector?.ResolveOutputs(surfaces.Count, effective.MaxOutputs)
                ?? Enumerable.Range(1, surfaces.Count).ToArray();
            if (selected.Count > effective.MaxOutputs) throw new OfficeLimitExceededException(OfficeLimitOwners.ImageExportBatch, "MaxOutputs", effective.MaxOutputs, message: "Surface selection exceeds the configured output limit.");
            // Surfaces render concurrently up to MaxDegreeOfParallelism; results still reach the consumer in selector order.
            OfficeImageExportBatchProcessor.ForEachOrdered(selected, effective.MaxDegreeOfParallelism,
                (number, index, renderToken) => render(surfaces[number - 1], number, effective, renderToken).WithSequence(index, selected.Count),
                consumer, token);
        }
        return new OfficeImageExportBatchOperation<TOptions>(options, options.Format, options.FileConflict,
            (_, effective) => {
                var results = new List<OfficeImageExportResult>();
                RenderEach(effective, results.Add, default);
                return results.AsReadOnly();
            }, exportEach: (_, effective, consumer, token) => RenderEach(effective, consumer, token));
    }
}
