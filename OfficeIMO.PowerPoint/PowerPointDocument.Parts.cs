using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Finds the internal target of a package-level relationship.</summary>
        internal OpenXml.PowerPointPartRef RootRelatedPart(string relationshipType) {
            if (_sdkDocument is { } document) {
                return OpenXml.PowerPointPartRef.FromSdk(document.Parts.FirstOrDefault(pair =>
                    pair.OpenXmlPart.RelationshipType == relationshipType).OpenXmlPart);
            }
            return ReadablePackage is { } package && FirstRelated(package, null, relationshipType, out _) is { } name
                ? OpenXml.PowerPointPartRef.Package(this, name)
                : default;
        }

        private const int MaxPartCloneDepth = 128;

        private void LoadExistingSlides() {
            if (PresentationRoot.SlideIdList != null) {
                foreach (SlideId slideId in PresentationRoot.SlideIdList.Elements<SlideId>()) {
                    string? relId = PowerPointUtils.GetRelationshipIdValue(slideId);
                    if (!string.IsNullOrEmpty(relId)) {
                        SlidePart slidePart = (SlidePart)SdkPresentationPart.GetPartById(relId!);
                        PowerPointSlide slide = TakePackageSlide(slidePart) ?? new PowerPointSlide(slidePart, this);
                        slide.RememberSlideId(OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(slideId));
                        LoadedSlides.Add(slide);
                    }
                }
            }
        }

        private static string ReserveSlideRelationshipId(HashSet<string> existingRelationships, ref long nextId) {
            string slideRelId;
            do {
                slideRelId = "rId" + nextId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                nextId = checked(nextId + 1);
            } while (!existingRelationships.Add(slideRelId));

            return slideRelId;
        }

        private string GetNextSlideMasterRelationshipId() {
            var existingRelationships = new HashSet<string>(
                SdkPresentationPart.Parts
                    .Select(p => p.RelationshipId)
                    .Union(SdkPresentationPart.ExternalRelationships.Select(r => r.Id))
                    .Union(SdkPresentationPart.HyperlinkRelationships.Select(r => r.Id))
                    .Where(id => !string.IsNullOrEmpty(id))
                    .Select(id => id!)
            );

            if (PresentationRoot.SlideMasterIdList != null) {
                foreach (SlideMasterId existingMasterId in PresentationRoot.SlideMasterIdList.Elements<SlideMasterId>()) {
                    string? existingRelId = PowerPointUtils.GetRelationshipIdValue(existingMasterId);
                    if (!string.IsNullOrEmpty(existingRelId)) {
                        existingRelationships.Add(existingRelId!);
                    }
                }
            }

            int nextId = 1;
            string masterRelId;
            do {
                masterRelId = "rId" + nextId;
                nextId++;
            } while (existingRelationships.Contains(masterRelId));

            return masterRelId;
        }

        private uint GetNextSlideMasterId() => NextMasterOrLayoutId();

        private static string GetNextRelationshipId(OpenXmlPartContainer container) {
            var existingRelationships = new HashSet<string>(
                container.Parts.Select(p => p.RelationshipId)
                    .Concat(container.DataPartReferenceRelationships
                        .Select(r => r.Id))
                    .Concat(container.ExternalRelationships.Select(r => r.Id))
                    .Concat(container.HyperlinkRelationships.Select(r => r.Id))
                    .Where(id => !string.IsNullOrEmpty(id)),
                StringComparer.Ordinal);

            int nextId = 1;
            string relId;
            do {
                relId = "rId" + nextId;
                nextId++;
            } while (!existingRelationships.Add(relId));

            return relId;
        }

        private SlideMasterPart CloneSlideMasterPart(SlideMasterPart sourceMasterPart) {
            if (sourceMasterPart.SlideMaster == null) {
                throw new InvalidOperationException("Source slide master is missing.");
            }

            string masterRelId = GetNextSlideMasterRelationshipId();
            SlideMasterPart targetMasterPart = SdkPresentationPart.AddNewPart<SlideMasterPart>(masterRelId);
            targetMasterPart.SlideMaster = (SlideMaster)sourceMasterPart.SlideMaster.CloneNode(true);

            foreach (var partPair in sourceMasterPart.Parts) {
                if (partPair.OpenXmlPart is SlideLayoutPart sourceLayoutPart) {
                    CloneSlideLayoutPart(sourceLayoutPart, targetMasterPart, partPair.RelationshipId);
                } else {
                    ClonePartRecursive(partPair.OpenXmlPart, targetMasterPart, partPair.RelationshipId,
                        new HashSet<OpenXmlPart>(), 0);
                }
            }

            CloneReferenceRelationships(sourceMasterPart, targetMasterPart);

            SlideMasterIdList slideMasterIdList = PresentationRoot.SlideMasterIdList ??= new SlideMasterIdList();
            SlideMasterId slideMasterId = new SlideMasterId { Id = GetNextSlideMasterId() };
            PowerPointUtils.SetRelationshipIdValue(slideMasterId, masterRelId);
            slideMasterIdList.Append(slideMasterId);
            // Copied layout ids come from the source and can collide with this presentation's masters and layouts.
            List<SlideLayoutId> layoutIds = targetMasterPart.SlideMaster.SlideLayoutIdList?.Elements<SlideLayoutId>().ToList()
                ?? new List<SlideLayoutId>();
            foreach (SlideLayoutId layoutId in layoutIds) layoutId.Id = null;
            foreach (SlideLayoutId layoutId in layoutIds) layoutId.Id = NextMasterOrLayoutId();
            PresentationRoot.Save();

            return targetMasterPart;
        }

        private static SlideLayoutPart CloneSlideLayoutPart(
            SlideLayoutPart sourceLayoutPart,
            SlideMasterPart targetMasterPart,
            string relationshipId) {
            if (sourceLayoutPart.SlideLayout == null) {
                throw new InvalidOperationException("Source slide layout is missing.");
            }

            SlideLayoutPart targetLayoutPart = targetMasterPart.AddNewPart<SlideLayoutPart>(relationshipId);
            targetLayoutPart.SlideLayout = (SlideLayout)sourceLayoutPart.SlideLayout.CloneNode(true);
            foreach (var child in sourceLayoutPart.Parts) {
                if (child.OpenXmlPart is SlideMasterPart) continue;
                ClonePartRecursive(child.OpenXmlPart, targetLayoutPart, child.RelationshipId,
                    new HashSet<OpenXmlPart>(), 0);
            }
            CloneReferenceRelationships(sourceLayoutPart, targetLayoutPart);
            targetLayoutPart.AddPart(targetMasterPart);
            return targetLayoutPart;
        }

        private static void ClonePartRecursive(
            OpenXmlPart sourcePart,
            OpenXmlPartContainer targetContainer,
            string relationshipId,
            HashSet<OpenXmlPart> activeParts,
            int depth) {
            if (depth >= MaxPartCloneDepth) {
                throw new InvalidDataException(
                    $"PowerPoint part relationships exceed the supported clone depth of {MaxPartCloneDepth}.");
            }
            if (!activeParts.Add(sourcePart)) {
                throw new InvalidDataException(
                    "PowerPoint part relationships contain a cycle and cannot be cloned safely.");
            }

            OpenXmlPart? clonedPart = null;
            try {
                clonedPart = sourcePart is ExtendedPart extendedPart
                    ? targetContainer.AddExtendedPart(extendedPart.RelationshipType, extendedPart.ContentType, relationshipId)
                    : PowerPointPartFactory.AddNewPartLike(targetContainer, sourcePart, relationshipId);

                CopyPartData(sourcePart, clonedPart);
                CloneReferenceRelationships(sourcePart, clonedPart);

                foreach (var childPair in sourcePart.Parts) {
                    ClonePartRecursive(childPair.OpenXmlPart, clonedPart, childPair.RelationshipId, activeParts, depth + 1);
                }
            } catch {
                if (clonedPart != null) {
                    try {
                        targetContainer.DeletePart(clonedPart);
                    } catch {
                        // Preserve the original clone failure; the owning
                        // operation performs its own top-level rollback too.
                    }
                }
                throw;
            } finally {
                activeParts.Remove(sourcePart);
            }
        }

        private static void CopyPartData(OpenXmlPart sourcePart, OpenXmlPart targetPart) {
            using Stream targetStream = targetPart.GetStream(FileMode.Create, FileAccess.Write);
            if (sourcePart.IsRootElementLoaded) {
                OpenXmlPartRootElement? sourceRoot = sourcePart.RootElement;
                if (sourceRoot != null) {
                    sourceRoot.Save(targetStream);
                    return;
                }
            }

            using Stream sourceStream = sourcePart.GetStream(FileMode.Open, FileAccess.Read);
            sourceStream.CopyTo(targetStream);
        }

        private static void CloneReferenceRelationships(OpenXmlPart source, OpenXmlPart target) {
            foreach (ExternalRelationship rel in source.ExternalRelationships) {
                target.AddExternalRelationship(rel.RelationshipType, rel.Uri, rel.Id);
            }

            foreach (HyperlinkRelationship rel in source.HyperlinkRelationships) {
                target.AddHyperlinkRelationship(rel.Uri, rel.IsExternal, rel.Id);
            }

            foreach (DataPartReferenceRelationship relationship in source.DataPartReferenceRelationships) {
                if (relationship.DataPart is MediaDataPart mediaPart) {
                    TryAddMediaReferenceRelationship(target, relationship, mediaPart);
                }
            }
        }

        private static bool TryAddMediaReferenceRelationship(
            OpenXmlPartContainer target,
            DataPartReferenceRelationship sourceRelationship,
            MediaDataPart mediaPart) {
            string relationshipId = sourceRelationship.Id;
            if (sourceRelationship is AudioReferenceRelationship) {
                return TryAddAudioReferenceRelationship(target, mediaPart, relationshipId);
            }

            if (sourceRelationship is VideoReferenceRelationship) {
                switch (target) {
                    case SlidePart part: part.AddVideoReferenceRelationship(mediaPart, relationshipId); return true;
                    case SlideLayoutPart part: part.AddVideoReferenceRelationship(mediaPart, relationshipId); return true;
                    case SlideMasterPart part: part.AddVideoReferenceRelationship(mediaPart, relationshipId); return true;
                    case NotesSlidePart part: part.AddVideoReferenceRelationship(mediaPart, relationshipId); return true;
                    case NotesMasterPart part: part.AddVideoReferenceRelationship(mediaPart, relationshipId); return true;
                    case HandoutMasterPart part: part.AddVideoReferenceRelationship(mediaPart, relationshipId); return true;
                    default: return false;
                }
            }

            switch (target) {
                case SlidePart part: part.AddMediaReferenceRelationship(mediaPart, relationshipId); return true;
                case SlideLayoutPart part: part.AddMediaReferenceRelationship(mediaPart, relationshipId); return true;
                case SlideMasterPart part: part.AddMediaReferenceRelationship(mediaPart, relationshipId); return true;
                default: return false;
            }
        }

        private static bool TryAddAudioReferenceRelationship(
            OpenXmlPartContainer target,
            MediaDataPart mediaPart,
            string relationshipId) {
            switch (target) {
                case SlidePart part: part.AddAudioReferenceRelationship(mediaPart, relationshipId); return true;
                case SlideLayoutPart part: part.AddAudioReferenceRelationship(mediaPart, relationshipId); return true;
                case SlideMasterPart part: part.AddAudioReferenceRelationship(mediaPart, relationshipId); return true;
                case NotesSlidePart part: part.AddAudioReferenceRelationship(mediaPart, relationshipId); return true;
                case NotesMasterPart part: part.AddAudioReferenceRelationship(mediaPart, relationshipId); return true;
                case HandoutMasterPart part: part.AddAudioReferenceRelationship(mediaPart, relationshipId); return true;
                default: return false;
            }
        }
    }
}
