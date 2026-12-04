using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public abstract partial class PowerPointShape {
        /// <summary>Gets the sound name played when this shape is clicked.</summary>
        public string? ClickSoundName => GetInteractionSound(mouseOver: false).Attribute("name");

        /// <summary>Gets the sound name played when the pointer enters this shape.</summary>
        public string? MouseOverSoundName => GetInteractionSound(mouseOver: true).Attribute("name");

        /// <summary>Sets an embedded WAV or AIFF sound played when this shape is clicked.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetClickSound(Stream audio, string name,
            string contentType = "audio/wav", string extension = ".wav") =>
            SetInteractionSound(mouseOver: false, audio, name, contentType,
                extension);

        /// <summary>Sets an embedded WAV or AIFF sound played when the pointer enters this shape.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetMouseOverSound(Stream audio, string name,
            string contentType = "audio/wav", string extension = ".wav") =>
            SetInteractionSound(mouseOver: true, audio, name, contentType,
                extension);

        /// <summary>Controls whether clicking this shape stops the currently playing sound.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetClickStopsSound(bool value) =>
            SetInteractionStopsSound(mouseOver: false, value);

        /// <summary>Controls whether entering this shape stops the currently playing sound.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetMouseOverStopsSound(bool value) =>
            SetInteractionStopsSound(mouseOver: true, value);

        /// <summary>Removes the sound played when this shape is clicked.</summary>
        public void ClearClickSound() => ClearInteractionSound(mouseOver: false);

        /// <summary>Removes the sound played when the pointer enters this shape.</summary>
        public void ClearMouseOverSound() => ClearInteractionSound(mouseOver: true);

        /// <summary>Returns the exact embedded click-sound bytes, when present.</summary>
        public byte[]? GetClickSoundBytes() => GetInteractionSoundBytes(
            mouseOver: false);

        /// <summary>Returns the exact embedded mouse-over-sound bytes, when present.</summary>
        public byte[]? GetMouseOverSoundBytes() => GetInteractionSoundBytes(
            mouseOver: true);

        private void SetInteractionSound(bool mouseOver, Stream audio,
            string name, string contentType, string extension) {
            if (OwnerSlide == null) {
                throw new InvalidOperationException(
                    "Action sounds require a shape attached to a slide.");
            }
            if (string.IsNullOrWhiteSpace(name)) {
                throw new ArgumentException("An action sound name is required.",
                    nameof(name));
            }
            PowerPointPartRef part = HyperlinkOwnerPart;
            string? previous = GetInteractionSound(mouseOver).Attribute(OfficeXmlNamespaces.Relationships, "embed");
            string relationship = PowerPointEmbeddedSound.AddToPackage(part, audio, contentType, extension);
            OfficeXmlNode interaction = GetInteraction(mouseOver, create: true);
            PowerPointEmbeddedSound.WriteInteractionSound(interaction, relationship, name);
            part.MarkEdited();
            if (previous != null) part.RemoveRelationshipIfUnused(previous, SlidePartRef);
        }

        private void SetInteractionStopsSound(bool mouseOver, bool value) {
            OfficeXmlNode interaction = GetInteraction(mouseOver, create: value);
            if (interaction.IsNone) return;
            interaction.SetBooleanAttribute("endSnd", value ? true : null);
            OwnerPartRef.MarkEdited();
        }

        private void ClearInteractionSound(bool mouseOver) {
            if (OwnerSlide == null) return;
            OfficeXmlNode interaction = GetInteraction(mouseOver);
            if (interaction.IsNone) return;
            string? oldId = interaction.Child(OfficeXmlNamespaces.DrawingML, "snd").Attribute(OfficeXmlNamespaces.Relationships, "embed");
            PowerPointEmbeddedSound.WriteInteractionSound(interaction, null, null);
            PowerPointPartRef part = HyperlinkOwnerPart;
            part.MarkEdited();
            if (oldId != null) part.RemoveRelationshipIfUnused(oldId, SlidePartRef);
        }

        private byte[]? GetInteractionSoundBytes(bool mouseOver) =>
            OwnerSlide == null ? null : PowerPointEmbeddedSound.ReadFromPart(HyperlinkOwnerPart,
                GetInteractionSound(mouseOver).Attribute(OfficeXmlNamespaces.Relationships, "embed"));

        private OfficeXmlNode GetInteractionSound(bool mouseOver) =>
            GetInteraction(mouseOver).Child(OfficeXmlNamespaces.DrawingML, "snd");

        private OfficeXmlNode GetInteraction(bool mouseOver, bool create = false) {
            const int drawing = OfficeXmlNamespaces.DrawingML;
            string name = mouseOver ? "hlinkHover" : "hlinkClick";
            OfficeXmlNode properties = NonVisualDrawingElement(create);
            OfficeXmlNode existing = properties.Child(drawing, name);
            if (!create || existing.Exists) return existing;
            if (properties.IsNone) throw new NotSupportedException("This shape type does not expose interactive drawing properties.");
            OfficeXmlNode node = properties.AddOrdered(drawing, name, ANonVisualDrawingPropsView.Order);
            node.SetAttribute(OfficeXmlNamespaces.Relationships, "id", string.Empty);
            return node;
        }
    }
}
