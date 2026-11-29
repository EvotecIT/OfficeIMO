namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    /// <summary>Adds slides in source order using one layout, with one presentation-list save for the batch.</summary>
    /// <param name="count">The number of slides to add.</param>
    /// <param name="masterIndex">Index of the slide master.</param>
    /// <param name="layoutIndex">Index of the slide layout.</param>
    /// <param name="cancellationToken">Cancels between completed slide additions.</param>
    /// <remarks>Completed slides remain in the presentation if cancellation interrupts the batch. Each invocation observes the current presentation relationships.</remarks>
    public IReadOnlyList<PowerPointSlide> AddSlides(int count, int masterIndex = 0, int layoutIndex = 0,
        CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        cancellationToken.ThrowIfCancellationRequested();
        if (count == 0) return Array.Empty<PowerPointSlide>();
        EnsureWritableForSave();
        List<PowerPointSlide> added = TryAddPackageSlides(count, masterIndex, layoutIndex, useBatchRelationshipIds: true, cancellationToken)
            ?? throw new InvalidDataException("The presentation's slide list or layout relationships could not be read.");
        return added.AsReadOnly();
    }
}
