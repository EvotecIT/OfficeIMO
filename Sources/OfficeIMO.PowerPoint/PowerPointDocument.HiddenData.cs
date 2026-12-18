using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Finds metadata, personal information and hidden data, the way Office's Document Inspector does, without changing the presentation.</summary>
        public OfficeHiddenDataReport InspectHiddenData() {
            ThrowIfDisposed();
            return CollectHiddenData(null);
        }

        /// <summary>Removes the selected categories of metadata and hidden data, then reports what was found and what happened to each item. Save the presentation to keep the result.</summary>
        /// <param name="options">Categories to remove; defaults to <see cref="OfficeHiddenDataKinds.Default"/>, which keeps hidden slides and off-slide content.</param>
        public OfficeHiddenDataReport RemoveHiddenData(OfficeHiddenDataOptions? options = null) {
            ThrowIfDisposed();
            return CollectHiddenData(options ?? new OfficeHiddenDataOptions());
        }

        private OfficeHiddenDataReport CollectHiddenData(OfficeHiddenDataOptions? removal) {
            if (removal != null) EnsureWritableForSave();
            OfficeOpcEditablePackage package = ReadablePackage
                ?? throw new InvalidDataException("The presentation package could not be read for hidden data inspection.");
            package.AssembleInterleavedParts(default);

            var collector = new OfficeHiddenDataCollector("PowerPoint", removal);
            CollectPowerPointComments(collector);
            CollectPowerPointHiddenContent(collector);
            CollectPowerPointSpeakerNotes(collector);
            CollectPowerPointIdentities(collector);
            CollectPackageHiddenData(package, collector);
            return collector.Build();
        }

        private void CollectPowerPointComments(OfficeHiddenDataCollector collector) {
            foreach (PowerPointSlide slide in Slides.ToList()) {
                string location = SlideLocation(slide);
                foreach (PowerPointClassicComment comment in GetClassicComments(slide)) {
                    collector.Add(OfficeHiddenDataKinds.Comments, location, "Comment by " + comment.Author.Name, comment.Text, comment.Remove);
                }
                foreach (PowerPointModernComment comment in GetModernComments(slide)) {
                    collector.Add(OfficeHiddenDataKinds.Comments, location, "Comment by " + comment.Author.Name, comment.Text, comment.Remove);
                }
            }
        }

        private void CollectPowerPointHiddenContent(OfficeHiddenDataCollector collector) {
            double slideWidth = SlideSize.Width.ToPoints();
            double slideHeight = SlideSize.Height.ToPoints();
            foreach (PowerPointSlide slide in Slides.ToList()) {
                string location = SlideLocation(slide);
                if (slide.Hidden) {
                    collector.Add(OfficeHiddenDataKinds.HiddenContent, location, "Hidden slide", null, () => RemoveSlide(SlideIndexOf(slide)));
                    if (collector.Removes(OfficeHiddenDataKinds.HiddenContent)) continue;
                }

                foreach (PowerPointShape shape in slide.Shapes.ToList()) {
                    string shapeLocation = location + ", shape '" + shape.Name + "'";
                    if (shape.Hidden) {
                        collector.Add(OfficeHiddenDataKinds.HiddenContent, shapeLocation, "Hidden shape", null, shape.Remove);
                        continue;
                    }
                    // Placeholders without their own transform take their bounds from the layout; a shape whose
                    // bounds can't be resolved isn't known to be off the slide, so it stays out of the report.
                    if (!shape.TryGetExportBoundsPoints(out double left, out double top, out double width, out double height)) continue;
                    bool offSlide = left + width < 0D || top + height < 0D || left > slideWidth || top > slideHeight;
                    if (offSlide) {
                        collector.Add(OfficeHiddenDataKinds.HiddenContent, shapeLocation, "Shape placed off the slide", null, shape.Remove);
                    }
                }
            }
        }

        private void CollectPowerPointSpeakerNotes(OfficeHiddenDataCollector collector) {
            foreach (PowerPointSlide slide in Slides) {
                PowerPointPartRef owner = slide.PartRef;
                PowerPointPartRef notes = owner.RelatedPart(NotesSlideRelationshipType);
                if (notes.IsNone) continue;
                slide.Notes.TryGetExistingText(out string text);
                string? id = owner.RelationshipIdOf(notes, NotesSlideRelationshipType);
                collector.Add(OfficeHiddenDataKinds.SpeakerNotes, SlideLocation(slide), "Speaker notes", text,
                    () => { if (id != null) owner.RemoveRelationshipIfUnused(id, owner, deleteDetachedGraph: true); });
            }
        }

        private void CollectPowerPointIdentities(OfficeHiddenDataCollector collector) {
            var authored = new List<(string Name, string Location, Action<PowerPointCommentAuthor> SetAuthor)>();
            foreach (PowerPointSlide slide in Slides) {
                string location = SlideLocation(slide);
                foreach (PowerPointClassicComment comment in GetClassicComments(slide)) authored.Add((comment.Author.Name, location, comment.SetAuthor));
                foreach (PowerPointModernComment comment in GetModernComments(slide)) {
                    authored.Add((comment.Author.Name, location, comment.SetAuthor));
                    foreach (PowerPointModernCommentReply reply in comment.Replies) authored.Add((reply.Author.Name, location, reply.SetAuthor));
                }
            }

            foreach (IGrouping<string, (string Name, string Location, Action<PowerPointCommentAuthor> SetAuthor)> group in authored.GroupBy(item => item.Name, StringComparer.Ordinal)) {
                if (collector.Removal != null && group.Key == collector.Removal.AnonymousAuthor) continue;
                string locations = string.Join(", ", group.Select(item => item.Location).Distinct());
                collector.Add(OfficeHiddenDataKinds.PersonalIdentities, locations,
                    "Comment author on " + group.Count().ToString(CultureInfo.InvariantCulture) + " comments", group.Key, () => {
                        var anonymous = new PowerPointCommentAuthor(collector.Removal!.AnonymousAuthor, collector.Removal.AnonymousInitials);
                        foreach ((_, _, Action<PowerPointCommentAuthor> setAuthor) in group) setAuthor(anonymous);
                    }, removedOutcome: OfficeHiddenDataOutcome.Anonymized);
            }

            CollectOwnedUnreferencedCommentAuthors(collector);
        }

        private string SlideLocation(PowerPointSlide slide) =>
            "Slide " + (SlideIndexOf(slide) + 1).ToString(CultureInfo.InvariantCulture);

        private int SlideIndexOf(PowerPointSlide slide) {
            IReadOnlyList<PowerPointSlide> slides = Slides;
            for (int index = 0; index < slides.Count; index++) {
                if (ReferenceEquals(slides[index], slide)) return index;
            }
            return -1;
        }
    }
}
