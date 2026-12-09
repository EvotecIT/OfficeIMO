using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public abstract partial class PowerPointShape {
        /// <summary>Sets an external or internal-slide click hyperlink on this shape.</summary>
        /// <param name="uri">Absolute hyperlink target or a valid <c>#slide-N</c> fragment; <see langword="null"/> removes the hyperlink.</param>
        /// <param name="tooltip">Optional screen tip.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetHyperlink(Uri? uri, string? tooltip = null) {
            if (uri == null) {
                ClearHyperlink();
                return;
            }
            if (!uri.IsAbsoluteUri && OwnerSlide?.OwnerDocument is { } document
                && PowerPointHyperlinkResolver.ResolveSlideFragment(document, uri) is { IsNone: false } target) {
                SetInternalHyperlink(target, tooltip);
                return;
            }
            if (!uri.IsAbsoluteUri) {
                throw new ArgumentException(
                    "Shape hyperlinks require an absolute URI or a valid #slide-N fragment.",
                    nameof(uri));
            }
            if (OwnerSlide == null) {
                throw new InvalidOperationException("Hyperlinks require a shape attached to a slide.");
            }
            RequireNonVisualDrawing();

            string relationshipId = HyperlinkOwnerPart.AddExternalHyperlink(uri);
            ReplaceShapeHyperlink(ClickElement, relationshipId, action: null, tooltip, remove: false);
        }

        /// <summary>Sets an internal click hyperlink to another slide in the same presentation.</summary>
        /// <param name="targetSlide">Target slide.</param>
        /// <param name="tooltip">Optional screen tip.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetHyperlink(PowerPointSlide targetSlide,
            string? tooltip = null) {
            ArgumentNullException.ThrowIfNull(targetSlide);
            SetInternalHyperlink(targetSlide.PartRef, tooltip);
        }

        private const string ClickElement = "hlinkClick";
        private const string HoverElement = "hlinkHover";
        private static readonly OfficeXmlChildOrder NonVisualDrawingOrder = new(
            new[] { OfficeXmlNamespaces.DrawingML, OfficeXmlNamespaces.DrawingML, OfficeXmlNamespaces.DrawingML },
            new[] { ClickElement, HoverElement, "extLst" });

        /// <summary>
        ///     What clicking the shape does in a slide show: a hyperlink, a slide jump, next, previous, first or last slide,
        ///     end show, a program or a macro; null when it does nothing. Setting null removes it.
        /// </summary>
        public PowerPointAction? ClickAction {
            get => ReadAction(ClickElement);
            set => WriteAction(ClickElement, value);
        }

        /// <summary>What pointing at the shape does in a slide show (Mouse Over); null when it does nothing.</summary>
        public PowerPointAction? HoverAction {
            get => ReadAction(HoverElement);
            set => WriteAction(HoverElement, value);
        }

        private PowerPointAction? ReadAction(string element) {
            if (OwnerSlide == null) return null;
            OfficeXmlNode link = NonVisualDrawingElement(create: false).Child(OfficeXmlNamespaces.DrawingML, element);
            if (link.IsNone) return null;
            string? action = link.Attribute("action");
            string? target = null;
            PowerPointSlide? targetSlide = null;
            if (string.Equals(action, PowerPointHyperlinkResolver.SlideJumpAction, StringComparison.OrdinalIgnoreCase)
                || string.IsNullOrEmpty(action) || action!.StartsWith(PowerPointAction.ProgramAction, StringComparison.OrdinalIgnoreCase)
                || action.StartsWith("ppaction://hlink", StringComparison.OrdinalIgnoreCase)) {
                Uri? resolved = PowerPointHyperlinkResolver.Resolve(HyperlinkOwnerPart, OwnerSlide.PartRef, link);
                target = resolved == null ? null : PowerPointHyperlinkResolver.TargetText(resolved);
                // A slide jump keeps the slide itself, so the action still goes there after slides move.
                if (resolved != null && !resolved.IsAbsoluteUri && OwnerSlide.OwnerDocument is { } document) {
                    PowerPointPartRef slidePart = PowerPointHyperlinkResolver.ResolveSlideFragment(document, resolved);
                    if (!slidePart.IsNone) targetSlide = document.Slides.FirstOrDefault(slide => slide.PartRef.Equals(slidePart));
                }
                if (target == null && link.Attribute(OfficeXmlNamespaces.Relationships, "id") is { Length: > 0 } id
                    && HyperlinkOwnerPart.TryGetRelationship(id, out PowerPointRelationship relationship) && relationship.IsExternal) {
                    target = relationship.Target;
                }
            }
            return PowerPointAction.Read(action, target, link.Attribute("tooltip"), link.BooleanAttribute("endSnd"), targetSlide);
        }

        private void WriteAction(string element, PowerPointAction? action) {
            if (action == null) {
                ReplaceShapeHyperlink(element, relationshipId: null, action: null, tooltip: null, remove: true);
                return;
            }
            if (OwnerSlide == null) throw new InvalidOperationException("Actions require a shape attached to a slide.");
            RequireNonVisualDrawing();
            string? relationshipId = null;
            switch (action.Kind) {
                case PowerPointActionKind.Slide:
                    PowerPointPartRef target = action.TargetSlide?.PartRef
                        ?? (action.Target != null && OwnerSlide.OwnerDocument is { } document
                            ? PowerPointHyperlinkResolver.ResolveSlideFragment(document, new Uri(action.Target, UriKind.RelativeOrAbsolute)) : default);
                    if (target.IsNone) throw new ArgumentException("The slide the action goes to isn't in this presentation.", nameof(action));
                    relationshipId = SlideRelationship(target);
                    break;
                case PowerPointActionKind.Hyperlink when action.Target == null:
                    // An interaction that only plays a sound has no address to link to.
                    break;
                case PowerPointActionKind.Hyperlink:
                case PowerPointActionKind.RunProgram:
                    relationshipId = HyperlinkOwnerPart.AddExternalHyperlink(PowerPointHyperlinkResolver.FromTargetText(action.Target!));
                    break;
                case PowerPointActionKind.CustomShow:
                case PowerPointActionKind.Other:
                    throw new NotSupportedException("A " + action.Kind + " action can't be copied to another shape; it reads back unchanged on its own shape.");
            }
            ReplaceShapeHyperlink(element, relationshipId, action.ActionUri, action.Tooltip, remove: false, action.StopPreviousSound);
        }

        // The part the shape's hyperlink relationships belong to: the part that holds it, or its slide's part.
        private PowerPointPartRef HyperlinkOwnerPart {
            get {
                PowerPointPartRef owner = OwnerPartRef;
                return owner.IsNone ? OwnerSlide!.PartRef : owner;
            }
        }

        private void SetInternalHyperlink(PowerPointPartRef targetSlidePart, string? tooltip) =>
            ReplaceShapeHyperlink(ClickElement, SlideRelationship(targetSlidePart), PowerPointHyperlinkResolver.SlideJumpAction, tooltip, remove: false);

        private string SlideRelationship(PowerPointPartRef targetSlidePart) {
            if (OwnerSlide == null) {
                throw new InvalidOperationException(
                    "Hyperlinks require a shape attached to a slide.");
            }
            RequireNonVisualDrawing();
            if (OwnerSlide.OwnerDocument is null || !ReferenceEquals(OwnerSlide.OwnerDocument, targetSlidePart.Document)) {
                throw new ArgumentException(
                    "The hyperlink target must belong to the same presentation.",
                    "targetSlide");
            }

            PowerPointPartRef owner = HyperlinkOwnerPart;
            return owner.Kind != PowerPointPartKind.Slide
                ? owner.GetOrAddRelativeHyperlink(targetSlidePart)
                : owner.GetOrAddSlideRelationship(targetSlidePart);
        }

        /// <summary>Removes the click hyperlink from this shape.</summary>
        public void ClearHyperlink() => ReplaceShapeHyperlink(ClickElement, relationshipId: null, action: null, tooltip: null, remove: true);

        // Replaces the shape's click hyperlinks with one to the relationship, keeping the previous one's sound, and
        // removes relationships nothing uses any more.
        private void ReplaceShapeHyperlink(string element, string? relationshipId, string? action, string? tooltip, bool remove, bool? stopSound = null) {
            OfficeXmlNode properties = NonVisualDrawingElement(create: !remove);
            if (properties.IsNone && remove) return;
            if (properties.IsNone) {
                throw new NotSupportedException(
                    "This shape type does not expose non-visual drawing properties.");
            }
            List<OfficeXmlNode> previous = properties.Children(OfficeXmlNamespaces.DrawingML, element).ToList();
            OfficeXmlNode sound = default;
            bool? endSound = null;
            var relationshipIds = new List<string>();
            var soundIds = new List<string>();
            foreach (OfficeXmlNode link in previous) {
                foreach (OfficeXmlNode linkSound in link.Children(OfficeXmlNamespaces.DrawingML, "snd")) {
                    if (sound.IsNone) sound = linkSound.Clone();
                    if (linkSound.Attribute(OfficeXmlNamespaces.Relationships, "embed") is { Length: > 0 } embed && !soundIds.Contains(embed)) soundIds.Add(embed);
                }
                endSound ??= link.BooleanAttribute("endSnd");
                if (link.Attribute(OfficeXmlNamespaces.Relationships, "id") is { Length: > 0 } id && !relationshipIds.Contains(id)) relationshipIds.Add(id);
            }
            foreach (OfficeXmlNode link in previous) link.Remove();
            if (!remove) {
                OfficeXmlNode replacement = properties.CreateElement(OfficeXmlNamespaces.DrawingML, element);
                replacement.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId ?? string.Empty);
                if (action != null) replacement.SetAttribute("action", action);
                if (!string.IsNullOrWhiteSpace(tooltip)) replacement.SetAttribute("tooltip", tooltip);
                endSound = stopSound ?? endSound;
                if (endSound.HasValue) replacement.SetBooleanAttribute("endSnd", endSound.Value);
                replacement = properties.InsertOrdered(replacement, NonVisualDrawingOrder);
                if (!sound.IsNone) replacement.Append(sound);
            }
            OwnerPartRef.MarkEdited();
            if (OwnerSlide == null) return;

            PowerPointPartRef owner = HyperlinkOwnerPart;
            foreach (string id in relationshipIds) owner.RemoveRelationshipIfUnused(id, SlidePartRef);
            foreach (string id in soundIds) owner.RemoveRelationshipIfUnused(id, SlidePartRef);
        }
    }
}
