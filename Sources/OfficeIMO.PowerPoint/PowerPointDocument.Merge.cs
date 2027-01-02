using System.Threading;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>
        /// Compares this presentation with a newer version of it: slides and shapes added, removed, moved and changed.
        /// Slides and shapes are matched by the identifiers PowerPoint keeps, so a renamed or moved one is still the same.
        /// </summary>
        /// <param name="other">The newer version.</param>
        /// <param name="cancellationToken">Cancels the comparison.</param>
        public PowerPointComparisonResult ComparePresentation(PowerPointDocument other, CancellationToken cancellationToken = default) {
            if (other == null) throw new ArgumentNullException(nameof(other));
            return PowerPointPresentationComparer.Compare(PlainBytes(cancellationToken), other.PlainBytes(cancellationToken), cancellationToken);
        }

        /// <summary>
        /// Combines this presentation with changes someone else made to a copy of it. Changes to different slides, or to
        /// different shapes of one slide, are put together in a new presentation, which the caller owns. None of the three
        /// presentations is changed.
        /// </summary>
        /// <param name="ancestor">The version both started from.</param>
        /// <param name="incoming">The other changed version.</param>
        /// <param name="cancellationToken">Cancels the merge.</param>
        /// <exception cref="OfficeMergeConflictException">Both versions changed the same content; the exception lists every place.</exception>
        public PowerPointDocument MergeChanges(PowerPointDocument ancestor, PowerPointDocument incoming, CancellationToken cancellationToken = default) {
            if (ancestor == null) throw new ArgumentNullException(nameof(ancestor));
            if (incoming == null) throw new ArgumentNullException(nameof(incoming));
            byte[] merged = OfficePackageMerge.Run(new PowerPointMergeFormat(), ancestor.PlainBytes(cancellationToken), PlainBytes(cancellationToken),
                incoming.PlainBytes(cancellationToken), cancellationToken);
            return Load(new MemoryStream(merged));
        }

        private byte[] PlainBytes(CancellationToken cancellationToken) => ToBytes(new PowerPointSaveOptions { Password = null }, cancellationToken);
    }
}
