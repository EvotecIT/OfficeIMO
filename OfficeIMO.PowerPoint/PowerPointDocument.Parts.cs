using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal;
using A = DocumentFormat.OpenXml.Drawing;
using P14 = DocumentFormat.OpenXml.Office2010.PowerPoint;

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

        private OpenXml.PowerPointPartRef EnsureSdkViewPart() {
            ViewPropertiesPart part = SdkPresentationPart.ViewPropertiesPart ?? SdkPresentationPart.AddNewPart<ViewPropertiesPart>();
            part.ViewProperties ??= new ViewProperties();
            return OpenXml.PowerPointPartRef.FromSdk(part);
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

        private string GetNextSlideRelationshipId() {
            // Each candidate is checked against the live relationships, so changes made through the Open XML
            // document are respected. The search resumes after the last reserved number instead of rebuilding
            // the whole relationship set for every added slide; removing a slide restarts it at rId1.
            long nextId = _slideRelationshipSearchStart;
            while (true) {
                string candidate = "rId" + nextId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                nextId = checked(nextId + 1);
                if (IsPresentationRelationshipIdInUse(candidate)) continue;
                _slideRelationshipSearchStart = nextId;
                return candidate;
            }
        }

        private bool IsPresentationRelationshipIdInUse(string relationshipId) {
            if (SdkPresentationPart.TryGetPartById(relationshipId, out _)) return true;
            foreach (ExternalRelationship relationship in SdkPresentationPart.ExternalRelationships) {
                if (relationship.Id == relationshipId) return true;
            }
            foreach (HyperlinkRelationship relationship in SdkPresentationPart.HyperlinkRelationships) {
                if (relationship.Id == relationshipId) return true;
            }
            foreach (DataPartReferenceRelationship relationship in SdkPresentationPart.DataPartReferenceRelationships) {
                if (relationship.Id == relationshipId) return true;
            }
            SlideIdList? slideIdList = PresentationRoot.SlideIdList;
            if (slideIdList != null) {
                foreach (SlideId existingSlideId in slideIdList.Elements<SlideId>()) {
                    if (existingSlideId.RelationshipId?.Value == relationshipId) return true;
                }
            }
            return false;
        }

        private HashSet<string> GetPresentationRelationships() {
            var existingRelationships = new HashSet<string>(
                SdkPresentationPart.Parts
                    .Select(p => p.RelationshipId)
                    .Union(SdkPresentationPart.ExternalRelationships.Select(r => r.Id))
                    .Union(SdkPresentationPart.HyperlinkRelationships.Select(r => r.Id))
                    .Union(SdkPresentationPart.DataPartReferenceRelationships.Select(r => r.Id))
                    .Where(id => !string.IsNullOrEmpty(id))
                    .Select(id => id!)
            );

            if (PresentationRoot.SlideIdList != null) {
                foreach (SlideId existingSlideId in PresentationRoot.SlideIdList.Elements<SlideId>()) {
                    string? relId = PowerPointUtils.GetRelationshipIdValue(existingSlideId);
                    if (!string.IsNullOrEmpty(relId)) {
                        existingRelationships.Add(relId!);
                    }
                }
            }

            return existingRelationships;
        }

        private static string ReserveSlideRelationshipId(HashSet<string> existingRelationships, ref long nextId) {
            string slideRelId;
            do {
                slideRelId = "rId" + nextId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                nextId = checked(nextId + 1);
            } while (!existingRelationships.Add(slideRelId));

            return slideRelId;
        }

        private uint GetNextSlideId(int requiredCount = 1) {
            uint maxId = 255;
            SlideIdList? slideIdList = PresentationRoot.SlideIdList;
            if (slideIdList != null && slideIdList.Elements<SlideId>().Any()) {
                maxId = slideIdList.Elements<SlideId>().Max(s => s.Id?.Value ?? 255);
            }

            if (maxId >= 2147483647U) {
                throw new InvalidOperationException("The presentation has exhausted the supported slide ID range.");
            }
            uint nextId = maxId >= 255 ? maxId + 1 : 256;
            if ((ulong)nextId + (ulong)requiredCount - 1 > 2147483647U) {
                throw new InvalidOperationException("The requested slides exceed the supported slide ID range.");
            }
            return nextId;
        }

        private SlideMasterPart GetSlideMasterPart(int masterIndex) {
            SlideMasterPart[] masters = SdkPresentationPart.SlideMasterParts.ToArray();
            ArgumentOutOfRangeException.ThrowIfNegative(masterIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(masterIndex, masters.Length);
            return masters[masterIndex];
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

        private static void InsertSlideId(SlideIdList slideIdList, SlideId slideId, int index) {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            int position = 0;
            SlideId? last = null;
            foreach (SlideId existing in slideIdList.Elements<SlideId>()) {
                if (position == index) {
                    slideIdList.InsertBefore(slideId, existing);
                    return;
                }
                last = existing;
                position++;
            }
            ArgumentOutOfRangeException.ThrowIfGreaterThan(index, position);
            if (last != null) {
                slideIdList.InsertAfter(slideId, last);
            } else {
                slideIdList.Append(slideId);
            }
        }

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

        private SlideMasterPart CloneSlideMasterPart(
            SlideMasterPart sourceMasterPart,
            out Dictionary<SlideLayoutPart, SlideLayoutPart> layoutMap,
            Func<SlidePart, SlidePart?>? slideResolver = null,
            bool skipUnresolvedSlideTargets = false,
            Dictionary<DataPart, MediaDataPart>? dataPartMap = null,
            ICollection<ImportedPartRoot>? importedPartRoots = null,
            Func<OpenXmlPart, string, bool>?
                shouldSkipPartRelationship = null) {
            layoutMap = new Dictionary<SlideLayoutPart, SlideLayoutPart>();

            if (sourceMasterPart.SlideMaster == null) {
                throw new InvalidOperationException("Source slide master is missing.");
            }

            string masterRelId = GetNextSlideMasterRelationshipId();
            SlideMasterPart targetMasterPart = SdkPresentationPart.AddNewPart<SlideMasterPart>(masterRelId);
            targetMasterPart.SlideMaster = (SlideMaster)sourceMasterPart.SlideMaster.CloneNode(true);
            importedPartRoots?.Add(new ImportedPartRoot(sourceMasterPart,
                targetMasterPart));

            foreach (var partPair in sourceMasterPart.Parts) {
                OpenXmlPart part = partPair.OpenXmlPart;
                string relId = partPair.RelationshipId;
                if (shouldSkipPartRelationship?.Invoke(sourceMasterPart,
                        relId) == true) {
                    continue;
                }

                if (part is SlideLayoutPart sourceLayoutPart) {
                    SlideLayoutPart clonedLayout = CloneSlideLayoutPart(
                        sourceLayoutPart, targetMasterPart, relId,
                        slideResolver, skipUnresolvedSlideTargets,
                        dataPartMap, importedPartRoots,
                        shouldSkipPartRelationship);
                    layoutMap[sourceLayoutPart] = clonedLayout;
                    continue;
                }

                ClonePartRecursive(part, targetMasterPart, relId,
                    _ => false, includeDataParts: true,
                    dataPartMap: dataPartMap,
                    slideResolver: slideResolver,
                    skipUnresolvedSlideTargets:
                        skipUnresolvedSlideTargets,
                    importedPartRoots: importedPartRoots,
                    shouldSkipPartRelationship:
                        shouldSkipPartRelationship);
            }

            CloneReferenceRelationships(sourceMasterPart, targetMasterPart,
                includeDataParts: true, dataPartMap);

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
            string relationshipId,
            Func<SlidePart, SlidePart?>? slideResolver = null,
            bool skipUnresolvedSlideTargets = false,
            Dictionary<DataPart, MediaDataPart>? dataPartMap = null,
            ICollection<ImportedPartRoot>? importedPartRoots = null,
            Func<OpenXmlPart, string, bool>?
                shouldSkipPartRelationship = null) {
            if (sourceLayoutPart.SlideLayout == null) {
                throw new InvalidOperationException("Source slide layout is missing.");
            }

            SlideLayoutPart targetLayoutPart = targetMasterPart.AddNewPart<SlideLayoutPart>(relationshipId);
            targetLayoutPart.SlideLayout = (SlideLayout)sourceLayoutPart.SlideLayout.CloneNode(true);
            importedPartRoots?.Add(new ImportedPartRoot(sourceLayoutPart,
                targetLayoutPart));

            CloneChildParts(
                sourceLayoutPart,
                targetLayoutPart,
                shouldSkip: part => part is SlideMasterPart,
                includeDataParts: true,
                dataPartMap: dataPartMap,
                slideResolver: slideResolver,
                skipUnresolvedSlideTargets:
                    skipUnresolvedSlideTargets,
                importedPartRoots: importedPartRoots,
                shouldSkipPartRelationship:
                    shouldSkipPartRelationship);

            targetLayoutPart.AddPart(targetMasterPart);
            return targetLayoutPart;
        }

        private static void CloneChildParts(
            OpenXmlPart sourcePart,
            OpenXmlPart targetPart,
            Func<OpenXmlPart, bool> shouldSkip,
            bool includeDataParts,
            Dictionary<DataPart, MediaDataPart>? dataPartMap = null,
            Func<SlidePart, SlidePart?>? slideResolver = null,
            bool skipUnresolvedSlideTargets = false,
            ICollection<ImportedPartRoot>? importedPartRoots = null,
            Func<OpenXmlPart, string, bool>?
                shouldSkipPartRelationship = null) {
            foreach (var childPair in sourcePart.Parts) {
                if (shouldSkip(childPair.OpenXmlPart)) {
                    continue;
                }
                if (shouldSkipPartRelationship?.Invoke(sourcePart,
                        childPair.RelationshipId) == true) {
                    continue;
                }

                ClonePartRecursive(childPair.OpenXmlPart, targetPart,
                    childPair.RelationshipId, _ => false, includeDataParts,
                    dataPartMap, slideResolver,
                    skipUnresolvedSlideTargets, importedPartRoots,
                    shouldSkipPartRelationship);
            }

            CloneReferenceRelationships(sourcePart, targetPart, includeDataParts, dataPartMap);
        }

        private static void CloneSlidePartRelationships(
            SlidePart source,
            SlidePart target,
            Func<OpenXmlPart, bool> shouldShare,
            bool includeDataParts,
            Func<OpenXmlPart, bool>? shouldSkip = null,
            Dictionary<DataPart, MediaDataPart>? dataPartMap = null,
            Func<SlidePart, SlidePart?>? slideResolver = null,
            bool skipUnresolvedSlideTargets = false,
            ICollection<ImportedPartRoot>? importedPartRoots = null,
            Func<OpenXmlPart, string, bool>?
                shouldSkipPartRelationship = null) {
            foreach (var partPair in source.Parts) {
                if (shouldSkip != null && shouldSkip(partPair.OpenXmlPart)) {
                    continue;
                }
                if (shouldSkipPartRelationship?.Invoke(source,
                        partPair.RelationshipId) == true) {
                    continue;
                }

                ClonePartRecursive(partPair.OpenXmlPart, target,
                    partPair.RelationshipId, shouldShare, includeDataParts,
                    dataPartMap, slideResolver,
                    skipUnresolvedSlideTargets, importedPartRoots,
                    shouldSkipPartRelationship);
            }

            CloneReferenceRelationships(source, target, includeDataParts, dataPartMap);
        }

        private static void ClonePartRecursive(
            OpenXmlPart sourcePart,
            OpenXmlPartContainer targetContainer,
            string relationshipId,
            Func<OpenXmlPart, bool> shouldShare,
            bool includeDataParts,
            Dictionary<DataPart, MediaDataPart>? dataPartMap = null,
            Func<SlidePart, SlidePart?>? slideResolver = null,
            bool skipUnresolvedSlideTargets = false,
            ICollection<ImportedPartRoot>? importedPartRoots = null,
            Func<OpenXmlPart, string, bool>?
                shouldSkipPartRelationship = null) {
            ClonePartRecursive(sourcePart, targetContainer, relationshipId,
                shouldShare, includeDataParts, dataPartMap, slideResolver,
                skipUnresolvedSlideTargets, importedPartRoots,
                shouldSkipPartRelationship, new HashSet<OpenXmlPart>(), 0);
        }

        private static void ClonePartRecursive(
            OpenXmlPart sourcePart,
            OpenXmlPartContainer targetContainer,
            string relationshipId,
            Func<OpenXmlPart, bool> shouldShare,
            bool includeDataParts,
            Dictionary<DataPart, MediaDataPart>? dataPartMap,
            Func<SlidePart, SlidePart?>? slideResolver,
            bool skipUnresolvedSlideTargets,
            ICollection<ImportedPartRoot>? importedPartRoots,
            Func<OpenXmlPart, string, bool>?
                shouldSkipPartRelationship,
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
                if (sourcePart is SlidePart sourceSlide
                    && slideResolver != null) {
                    SlidePart? targetSlide = slideResolver(sourceSlide);
                    if (targetSlide == null) {
                        if (skipUnresolvedSlideTargets) {
                            RemoveInternalSlideLinkMarkup(targetContainer,
                                relationshipId);
                            return;
                        }
                        throw new InvalidDataException(
                            "An imported internal slide target is not present in the import closure.");
                    }
                    AddExistingPart(targetContainer, targetSlide, relationshipId);
                    return;
                }
                if (shouldShare(sourcePart)) {
                    AddExistingPart(targetContainer, sourcePart, relationshipId);
                    return;
                }

                clonedPart = sourcePart is ExtendedPart extendedPart
                    ? targetContainer.AddExtendedPart(extendedPart.RelationshipType, extendedPart.ContentType, relationshipId)
                    : AddNewPartWithContentType(targetContainer, sourcePart, relationshipId);

                CopyPartData(sourcePart, clonedPart);
                importedPartRoots?.Add(new ImportedPartRoot(sourcePart,
                    clonedPart));
                CloneReferenceRelationships(sourcePart, clonedPart, includeDataParts, dataPartMap);

                foreach (var childPair in sourcePart.Parts) {
                    if (shouldSkipPartRelationship?.Invoke(sourcePart,
                            childPair.RelationshipId) == true) {
                        continue;
                    }
                    ClonePartRecursive(childPair.OpenXmlPart, clonedPart,
                        childPair.RelationshipId, shouldShare,
                        includeDataParts, dataPartMap, slideResolver,
                        skipUnresolvedSlideTargets, importedPartRoots,
                        shouldSkipPartRelationship, activeParts, depth + 1);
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

        private static void RemoveInternalSlideLinkMarkup(
            OpenXmlPartContainer targetContainer,
            string relationshipId) {
            if (targetContainer is not OpenXmlPart targetPart
                || targetPart.RootElement == null) return;
            A.HyperlinkType[] links = targetPart.RootElement
                .Descendants<A.HyperlinkType>()
                .Where(link => string.Equals(link.Id?.Value,
                    relationshipId, StringComparison.Ordinal))
                .ToArray();
            foreach (A.HyperlinkType link in links) link.Remove();
            if (links.Length > 0) targetPart.RootElement.Save();
        }

        private static OpenXmlPart AddNewPartWithContentType(OpenXmlPartContainer container, OpenXmlPart sourcePart, string relationshipId) {
            return PowerPointPartFactory.AddNewPartLike(container, sourcePart, relationshipId);
        }

        private static OpenXmlPart AddExistingPart(OpenXmlPartContainer container, OpenXmlPart sourcePart, string relationshipId) {
            return container.AddPart(sourcePart, relationshipId);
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

        private static void CopyPartData(DataPart sourcePart, DataPart targetPart) {
            using Stream sourceStream = sourcePart.GetStream(FileMode.Open, FileAccess.Read);
            using Stream targetStream = targetPart.GetStream(FileMode.Create, FileAccess.Write);
            sourceStream.CopyTo(targetStream);
        }

        private static void CloneReferenceRelationships(
            OpenXmlPartContainer source,
            OpenXmlPartContainer target,
            bool includeDataParts,
            Dictionary<DataPart, MediaDataPart>? dataPartMap = null) {
            foreach (ExternalRelationship rel in source.ExternalRelationships) {
                target.AddExternalRelationship(rel.RelationshipType, rel.Uri, rel.Id);
            }

            foreach (HyperlinkRelationship rel in source.HyperlinkRelationships) {
                target.AddHyperlinkRelationship(rel.Uri, rel.IsExternal, rel.Id);
            }

            if (includeDataParts) {
                CloneDataPartReferenceRelationships(source, target, dataPartMap);
            }
        }

        private static void CloneDataPartReferenceRelationships(
            OpenXmlPartContainer source,
            OpenXmlPartContainer target,
            Dictionary<DataPart, MediaDataPart>? dataPartMap) {
            OpenXmlPackage? sourcePackage = GetPackage(source);
            OpenXmlPackage? targetPackage = GetPackage(target);
            bool samePackage = sourcePackage != null && targetPackage != null && ReferenceEquals(sourcePackage, targetPackage);

            foreach (DataPartReferenceRelationship rel in source.DataPartReferenceRelationships) {
                if (rel.DataPart is not MediaDataPart mediaPart) {
                    continue;
                }

                MediaDataPart targetMediaPart = mediaPart;
                if (!samePackage) {
                    if (targetPackage == null) {
                        throw new InvalidOperationException("Unable to resolve target package for media import.");
                    }

                    if (dataPartMap != null && dataPartMap.TryGetValue(mediaPart, out MediaDataPart? existing)) {
                        targetMediaPart = existing;
                    } else {
                        targetMediaPart = CreateMediaDataPart(targetPackage, mediaPart.ContentType);
                        CopyPartData(mediaPart, targetMediaPart);
                        dataPartMap?.Add(mediaPart, targetMediaPart);
                    }
                }

                if (TryAddMediaReferenceRelationship(target, rel, targetMediaPart)) {
                    continue;
                }

                if (!samePackage) {
                    throw new InvalidOperationException("Unable to add media reference relationship to the imported slide.");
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

        private static OpenXmlPackage? GetPackage(OpenXmlPartContainer container) {
            if (container is OpenXmlPackage package) {
                return package;
            }

            if (container is OpenXmlPart part) {
                return part.OpenXmlPackage;
            }

            return null;
        }

        private static MediaDataPart CreateMediaDataPart(OpenXmlPackage targetPackage, string contentType) {
            return targetPackage.CreateMediaDataPart(contentType);
        }

        private static bool ShouldSharePart(OpenXmlPart part) {
            return part is SlideLayoutPart || part is NotesMasterPart
                || part is SlidePart;
        }

        // Within one package, image payloads are immutable for OfficeIMO: replacing a picture or background
        // writes a new part. Duplicates therefore reference the source media, as PowerPoint does.
        private static bool ShouldShareDuplicatedSlidePart(OpenXmlPart part) =>
            ShouldSharePart(part) || part is ImagePart;

        private static void RemapDuplicatedNotesSlideBacklink(
            SlidePart sourceSlidePart, SlidePart targetSlidePart) {
            NotesSlidePart? sourceNotesPart = sourceSlidePart.NotesSlidePart;
            NotesSlidePart? targetNotesPart = targetSlidePart.NotesSlidePart;
            if (sourceNotesPart == null || targetNotesPart == null) return;

            var referencedRelationshipIds = new HashSet<string>(
                (sourceNotesPart.NotesSlide == null
                    ? Enumerable.Empty<OpenXmlElement>()
                    : new OpenXmlElement[] { sourceNotesPart.NotesSlide }
                        .Concat(sourceNotesPart.NotesSlide.Descendants()))
                    .SelectMany(element => element.GetAttributes())
                    .Where(attribute => string.Equals(
                        attribute.NamespaceUri,
                        PowerPointUtils.RelationshipIdNamespace,
                        StringComparison.Ordinal))
                    .Select(attribute => attribute.Value)
                    .OfType<string>()
                    .Where(value => value.Length > 0),
                StringComparer.Ordinal);
            string? backlinkId = sourceNotesPart.Parts
                .Where(pair => ReferenceEquals(pair.OpenXmlPart,
                    sourceSlidePart))
                .Select(pair => pair.RelationshipId)
                .FirstOrDefault(id => !referencedRelationshipIds.Contains(id));
            if (string.IsNullOrEmpty(backlinkId)
                || !targetNotesPart.TryGetPartById(backlinkId,
                    out OpenXmlPart? clonedBacklink)
                || clonedBacklink is not SlidePart) {
                return;
            }

            targetNotesPart.DeletePart(backlinkId);
            targetNotesPart.AddPart(targetSlidePart, backlinkId);
        }

        private void CloneImportedNotesSlidePart(
            SlidePart sourceSlidePart,
            SlidePart targetSlidePart,
            Dictionary<DataPart, MediaDataPart> mediaPartMap,
            Func<SlidePart, SlidePart?>? slideResolver = null,
            bool skipUnresolvedSlideTargets = false,
            ICollection<ImportedPartRoot>? importedPartRoots = null,
            Func<OpenXmlPart, string, bool>?
                shouldSkipPartRelationship = null) {
            NotesSlidePart? sourceNotesPart = sourceSlidePart.NotesSlidePart;
            if (sourceNotesPart == null) {
                return;
            }

            NotesSlidePart targetNotesPart = targetSlidePart.AddNewPart<NotesSlidePart>(GetNextRelationshipId(targetSlidePart));
            if (sourceNotesPart.NotesSlide != null) {
                targetNotesPart.NotesSlide = (NotesSlide)sourceNotesPart.NotesSlide.CloneNode(true);
            }
            importedPartRoots?.Add(new ImportedPartRoot(sourceNotesPart,
                targetNotesPart));

            CloneChildParts(
                sourceNotesPart,
                targetNotesPart,
                shouldSkip: part => part is NotesMasterPart,
                includeDataParts: true,
                dataPartMap: mediaPartMap,
                slideResolver: slideResolver,
                skipUnresolvedSlideTargets:
                    skipUnresolvedSlideTargets,
                importedPartRoots: importedPartRoots,
                shouldSkipPartRelationship:
                    shouldSkipPartRelationship);

            NotesMasterPart targetNotesMasterPart = PowerPointUtils.EnsureNotesMasterPart(SdkPresentationPart);
            if (!targetNotesPart.Parts.Any(pair => ReferenceEquals(pair.OpenXmlPart, targetNotesMasterPart))) {
                targetNotesPart.AddPart(targetNotesMasterPart);
            }
        }

    }
}
