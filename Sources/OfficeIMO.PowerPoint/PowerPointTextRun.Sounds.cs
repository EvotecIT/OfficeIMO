using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointTextRun {
        /// <summary>Whether this run has click interaction markup, including hyperlinks, actions, or sounds.</summary>
        public bool HasClickInteraction => GetInteraction(mouseOver: false).Exists;

        /// <summary>Whether this run has mouse-over interaction markup, including hyperlinks, actions, or sounds.</summary>
        public bool HasMouseOverInteraction => GetInteraction(mouseOver: true).Exists;

        /// <summary>Gets the DrawingML click action URI, when one is authored.</summary>
        public string? ClickAction => GetInteraction(mouseOver: false).Attribute("action");

        /// <summary>Gets the DrawingML mouse-over action URI, when one is authored.</summary>
        public string? MouseOverAction => GetInteraction(mouseOver: true).Attribute("action");

        /// <summary>Whether clicking this run stops the currently playing sound.</summary>
        public bool ClickStopsSound => GetInteraction(mouseOver: false).BooleanAttribute("endSnd") == true;

        /// <summary>Whether entering this run stops the currently playing sound.</summary>
        public bool MouseOverStopsSound => GetInteraction(mouseOver: true).BooleanAttribute("endSnd") == true;

        /// <summary>Gets the sound name played when this text run is clicked.</summary>
        public string? ClickSoundName => GetInteractionSound(mouseOver: false).Attribute("name");

        /// <summary>Gets the sound name played when the pointer enters this text run.</summary>
        public string? MouseOverSoundName => GetInteractionSound(mouseOver: true).Attribute("name");

        /// <summary>Sets an embedded WAV or AIFF sound played when this text run is clicked.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetClickSound(Stream audio, string name,
            string contentType = "audio/wav", string extension = ".wav") =>
            SetInteractionSound(mouseOver: false, audio, name, contentType,
                extension);

        /// <summary>Sets an embedded WAV or AIFF sound played when the pointer enters this text run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetMouseOverSound(Stream audio, string name,
            string contentType = "audio/wav", string extension = ".wav") =>
            SetInteractionSound(mouseOver: true, audio, name, contentType,
                extension);

        /// <summary>Controls whether clicking this text run stops the currently playing sound.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetClickStopsSound(bool value) =>
            SetInteractionStopsSound(mouseOver: false, value);

        /// <summary>Controls whether entering this text run stops the currently playing sound.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetMouseOverStopsSound(bool value) =>
            SetInteractionStopsSound(mouseOver: true, value);

        /// <summary>Removes the sound played when this text run is clicked.</summary>
        public void ClearClickSound() => ClearInteractionSound(mouseOver: false);

        /// <summary>Removes the sound played when the pointer enters this text run.</summary>
        public void ClearMouseOverSound() => ClearInteractionSound(mouseOver: true);

        /// <summary>Returns the exact embedded click-sound bytes, when present.</summary>
        public byte[]? GetClickSoundBytes() => GetInteractionSoundBytes(
            mouseOver: false);

        /// <summary>Returns the exact embedded mouse-over-sound bytes, when present.</summary>
        public byte[]? GetMouseOverSoundBytes() => GetInteractionSoundBytes(
            mouseOver: true);

        private void SetInteractionSound(bool mouseOver, Stream audio,
            string name, string contentType, string extension) {
            PowerPointPartRef owner = OwnerPartRef;
            if (owner.IsNone) {
                throw new InvalidOperationException("Action sounds require a text run attached to a presentation part.");
            }
            if (string.IsNullOrWhiteSpace(name)) {
                throw new ArgumentException("An action sound name is required.", nameof(name));
            }
            string? previous = GetInteractionSound(mouseOver).Attribute(OfficeXmlNamespaces.Relationships, "embed");
            string relationship = PowerPointEmbeddedSound.AddToPackage(owner, audio, contentType, extension);
            PowerPointEmbeddedSound.WriteInteractionSound(GetInteraction(mouseOver, create: true), relationship, name);
            SyncLineContinuation();
            MarkEdited();
            if (previous != null) owner.RemoveRelationshipIfUnused(previous, SlidePartRef);
        }

        private void SetInteractionStopsSound(bool mouseOver, bool value) {
            OfficeXmlNode interaction = GetInteraction(mouseOver, create: value);
            if (interaction.IsNone) return;
            interaction.SetBooleanAttribute("endSnd", value ? true : null);
            SyncLineContinuation();
            MarkEdited();
        }

        private void ClearInteractionSound(bool mouseOver) {
            PowerPointPartRef owner = OwnerPartRef;
            OfficeXmlNode interaction = GetInteraction(mouseOver);
            if (owner.IsNone || interaction.IsNone) return;
            string? oldId = interaction.Child(OfficeXmlNamespaces.DrawingML, "snd").Attribute(OfficeXmlNamespaces.Relationships, "embed");
            PowerPointEmbeddedSound.WriteInteractionSound(interaction, null, null);
            SyncLineContinuation();
            MarkEdited();
            if (oldId != null) owner.RemoveRelationshipIfUnused(oldId, SlidePartRef);
        }

        private byte[]? GetInteractionSoundBytes(bool mouseOver) =>
            PowerPointEmbeddedSound.ReadFromPart(OwnerPartRef, GetInteractionSound(mouseOver).Attribute(OfficeXmlNamespaces.Relationships, "embed"));

        private OfficeXmlNode GetInteractionSound(bool mouseOver) =>
            GetInteraction(mouseOver).Child(OfficeXmlNamespaces.DrawingML, "snd");

        private OfficeXmlNode GetInteraction(bool mouseOver, bool create = false) {
            const int drawing = OfficeXmlNamespaces.DrawingML;
            string name = mouseOver ? "hlinkMouseOver" : "hlinkClick";
            OfficeXmlNode properties = create ? EnsurePropertiesElement() : PropertiesElement;
            OfficeXmlNode existing = properties.Child(drawing, name);
            if (!create || existing.Exists) return existing;
            OfficeXmlNode node = properties.AddOrdered(drawing, name, ATextCharacterPropertiesView.Order);
            node.SetAttribute(OfficeXmlNamespaces.Relationships, "id", string.Empty);
            if (properties.Child(drawing, "solidFill").Child(drawing, "srgbClr").Exists) {
                PowerPointTextHyperlinkColor.SetChoice(node, true);
            }
            return node;
        }
    }
}
