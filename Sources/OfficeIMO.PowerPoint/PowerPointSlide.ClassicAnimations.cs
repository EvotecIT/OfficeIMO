using System.Globalization;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const string ClassicAnimationExtensionUri =
            "{5BA743F1-2B69-4BB9-B2E0-4A418B7E7435}";
        private const string ClassicAnimationNamespace =
            "https://schemas.officeimo.net/powerpoint/2026/classic-animations";

        /// <summary>Gets the editable classic animations authored by OfficeIMO or imported from binary PPT.</summary>
        public IReadOnlyList<PowerPointClassicAnimation> ClassicAnimations =>
            ReadClassicAnimations();

        /// <summary>Adds or replaces the classic animation for a shape on this slide.</summary>
        public PowerPointClassicAnimation AddClassicAnimation(PowerPointShape shape,
            PowerPointClassicAnimationEffect effect,
            PowerPointClassicAnimationOptions? options = null) {
            ArgumentNullException.ThrowIfNull(shape);
            if (!ReferenceEquals(shape.OwnerSlide, this)) {
                throw new ArgumentException("The animation target must belong to this slide.", nameof(shape));
            }
            uint shapeId = shape.Id
                ?? throw new InvalidOperationException("The animation target has no shape identifier.");
            options ??= new PowerPointClassicAnimationOptions();
            ValidateClassicAnimation(effect, options.Direction, options.BuildType,
                options.DelayMilliseconds, options.AfterEffect, options.TextBuild);

            List<PowerPointClassicAnimation> animations = ReadClassicAnimations().ToList();
            if (PartRef.Root.Child(ClassicPresentationNamespace, "timing").Exists && animations.Count == 0) {
                throw new NotSupportedException(
                    "Classic animation authoring cannot replace an existing advanced or media timing tree.");
            }
            animations.RemoveAll(animation => animation.ShapeId == shapeId);
            int nextOrder = animations.Where(animation => animation.Order >= 0)
                .Select(animation => animation.Order)
                .DefaultIfEmpty(-1).Max() + 1;
            var created = new PowerPointClassicAnimation(shapeId, effect, options.Direction,
                options.BuildType, options.Automatic, options.DelayMilliseconds,
                nextOrder, options.Reverse, options.AnimateBackground,
                options.AfterEffect, options.TextBuild, options.RawDimColor,
                stopsSound: options.StopsSound);
            animations.Add(created);
            SetClassicAnimations(animations);
            return created;
        }

        /// <summary>Removes the classic animation attached to a shape.</summary>
        public bool RemoveClassicAnimation(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);
            if (!ReferenceEquals(shape.OwnerSlide, this)) {
                throw new ArgumentException(
                    "The animation target must belong to this slide.",
                    nameof(shape));
            }
            uint? shapeId = shape.Id;
            if (!shapeId.HasValue) return false;
            List<PowerPointClassicAnimation> animations = ReadClassicAnimations().ToList();
            int removed = animations.RemoveAll(animation => animation.ShapeId == shapeId.Value);
            if (removed == 0) return false;
            SetClassicAnimations(animations);
            return true;
        }

        /// <summary>Removes all OfficeIMO classic animations from the slide.</summary>
        public void ClearClassicAnimations() => SetClassicAnimations(
            Array.Empty<PowerPointClassicAnimation>());

        /// <summary>Sets the embedded WAV or AIFF sound played with a shape's classic animation.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetClassicAnimationSound(PowerPointShape shape,
            string audioPath, bool stopExistingSounds = false) {
            ArgumentNullException.ThrowIfNull(audioPath);
            if (!File.Exists(audioPath)) {
                throw new FileNotFoundException("Audio file not found.", audioPath);
            }
            using FileStream input = new(audioPath, FileMode.Open,
                FileAccess.Read, FileShare.Read);
            SetClassicAnimationSound(shape, input, Path.GetFileName(audioPath),
                GetAudioContentType(audioPath), Path.GetExtension(audioPath),
                stopExistingSounds);
        }

        /// <summary>Sets the embedded WAV or AIFF sound played with a shape's classic animation.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetClassicAnimationSound(PowerPointShape shape, Stream audio,
            string name, string contentType = "audio/wav",
            string extension = ".wav", bool stopExistingSounds = false) {
            ArgumentNullException.ThrowIfNull(shape);
            if (string.IsNullOrWhiteSpace(name)) {
                throw new ArgumentException("An animation sound name is required.",
                    nameof(name));
            }
            EnsureClassicAnimationTarget(shape);
            string relationshipId = PowerPointEmbeddedSound.AddToPackage(PartRef, audio, contentType, extension);
            try {
                UpdateClassicAnimation(shape, animation => CopyClassicAnimation(
                    animation, playsSound: true,
                    stopsSound: stopExistingSounds,
                    soundRelationshipId: relationshipId, soundName: name));
            } catch {
                RemoveUnusedSlideSounds(new[] { relationshipId });
                throw;
            }
        }

        /// <summary>Controls whether existing sounds stop when a shape's classic animation starts.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetClassicAnimationStopsSound(PowerPointShape shape,
            bool value) => UpdateClassicAnimation(shape, animation =>
                CopyClassicAnimation(animation, stopsSound: value));

        /// <summary>Removes the embedded sound played with a shape's classic animation.</summary>
        public void ClearClassicAnimationSound(PowerPointShape shape) =>
            UpdateClassicAnimation(shape, animation => CopyClassicAnimation(
                animation, playsSound: false, soundRelationshipId: null,
                soundName: null));

        /// <summary>Returns the exact embedded classic-animation sound bytes, when present.</summary>
        public byte[]? GetClassicAnimationSoundBytes(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);
            uint? shapeId = shape.Id;
            PowerPointClassicAnimation? animation = shapeId.HasValue
                ? ReadClassicAnimations().FirstOrDefault(item =>
                    item.ShapeId == shapeId.Value)
                : null;
            return ReadSlideSound(animation?.SoundRelationshipId);
        }

        internal void SetClassicAnimations(IReadOnlyList<PowerPointClassicAnimation> animations) {
            ArgumentNullException.ThrowIfNull(animations);
            IReadOnlyList<PowerPointClassicAnimation> previous = ReadClassicAnimations();
            string[] previousSounds = previous.Select(animation => animation.SoundRelationshipId)
                .Where(id => !string.IsNullOrEmpty(id)).Cast<string>().Distinct(StringComparer.Ordinal).ToArray();
            PowerPointClassicAnimation[] ordered = animations.OrderBy(animation => animation.Order).ToArray();

            PowerPointPartRef part = PartRef;
            OfficeXmlNode slide = part.Root;
            EditTimeline(slide, () => {
                var added = new List<PowerPointClassicAnimation>(ordered);
                OfficeXmlNode timing = slide.Child(ClassicPresentationNamespace, "timing");
                if (HasOnlyClassicTiming(timing, previous)) timing.Remove();
                else ReplaceMixedClassicTiming(slide, timing, previous, added);

                uint nextId = added.Count > 0 ? GetNextTimingId(slide) : 0U;
                List<ClassicStep>[] steps = added.Select(animation => PlanClassicSteps(slide, animation)).ToArray();
                int count = steps.Sum(plan => plan.Count);
                for (int index = 0; index < added.Count; index++) {
                    AppendClassicAnimation(slide, added[index], steps[index], ClassicDelay(added[index], count), ref nextId);
                }
                return true;
            });
            WriteClassicAnimationMetadata(slide, ordered);
            part.MarkEdited();
            RemoveUnusedSlideSounds(previousSounds);
        }

        // Other effects on the slide stay, and so does the place of the entrances between them. Entrances that keep their
        // place are taken out of the list of those to add.
        private void ReplaceMixedClassicTiming(OfficeXmlNode slide, OfficeXmlNode timing,
            IReadOnlyList<PowerPointClassicAnimation> previous, List<PowerPointClassicAnimation> added) {
            var older = new List<PowerPointClassicAnimation>();
            foreach (PowerPointClassicAnimation animation in previous) {
                List<(OfficeXmlNode Effect, ClassicStep Step)> effects = FindClassicSteps(timing, animation);
                if (effects.Count == 0) {
                    older.Add(animation);
                    continue;
                }
                List<ClassicStep> steps = effects.ConvertAll(item => item.Step);
                List<OfficeXmlNode> written = CreateClassicEffects(animation, steps, 1U);
                bool unchanged = effects.Select(item => DescribeTiming(item.Effect)).SequenceEqual(written.Select(DescribeTiming), StringComparer.Ordinal);
                PowerPointClassicAnimation? next = added.FirstOrDefault(item =>
                    item.ShapeId == animation.ShapeId && item.Order == animation.Order);
                bool sameSound = next != null && next.PlaysSound == animation.PlaysSound && next.StopsSound == animation.StopsSound
                    && next.SoundRelationshipId == animation.SoundRelationshipId && next.SoundName == animation.SoundName;
                bool sameEffect = next != null && next.Effect == animation.Effect && next.Direction == animation.Direction && next.AfterEffect == animation.AfterEffect
                    && next.TextBuild == animation.TextBuild && next.RawDimColor == animation.RawDimColor;
                bool samePlace = next != null && next.BuildType == animation.BuildType && next.Reverse == animation.Reverse
                    && next.AnimateBackground == animation.AnimateBackground && next.Automatic == animation.Automatic && next.DelayMilliseconds == animation.DelayMilliseconds;
                if (next != null && samePlace && (sameSound && sameEffect || unchanged)) {
                    added.Remove(next);
                    if (sameSound && sameEffect) continue;
                    // The effects that go give their identifiers back.
                    foreach (OfficeXmlNode time in effects.SelectMany(item => TimingNodesNamed(item.Effect, "cTn")).ToList()) time.SetAttribute("id", null);
                    List<OfficeXmlNode> replacements = CreateClassicEffects(next, steps, GetNextTimingId(slide));
                    for (int index = 0; index < effects.Count; index++) {
                        OfficeXmlNode replacement = replacements[index], effect = effects[index].Effect;
                        replacement.Remove();
                        effect.Parent.InsertBefore(replacement, effect);
                        effect.Remove();
                    }
                    continue;
                }
                for (int index = 0; index < effects.Count; index++) RemoveClassicEffect(effects[index].Effect, written[index]);
                OfficeXmlNode builds = timing.Child(ClassicPresentationNamespace, "bldLst");
                foreach (OfficeXmlNode build in builds.Children(ClassicPresentationNamespace, "bldP").ToList()) {
                    if (build.UInt32Attribute("spid") == animation.ShapeId && build.UInt32Attribute("grpId") == 0U) build.Remove();
                }
                if (builds.Exists && builds.FirstChild.IsNone) builds.Remove();
            }
            if (older.Count > 0) RemoveClassicTimingNodes(timing, older);
        }

        // Takes out the actions this version wrote. Actions another producer added to the effect stay.
        private static void RemoveClassicEffect(OfficeXmlNode effect, OfficeXmlNode written) {
            const int p = ClassicPresentationNamespace;
            OfficeXmlNode clickGroup = ClickGroupOf(effect), owner = effect.Child(p, "cTn");
            foreach (string list in new[] { "childTnLst", "subTnLst" }) {
                OfficeXmlNode actions = owner.Child(p, list);
                foreach (OfficeXmlNode expected in written.Child(p, "cTn").Child(p, list).Children().ToList()) {
                    string description = DescribeTiming(expected);
                    // PowerPoint may change a duration, so one that differs counts only when no action has the written one.
                    List<OfficeXmlNode> matches = actions.Children().ToList().FindAll(action => DescribeTiming(action) == description);
                    OfficeXmlNode match = matches.Find(action => Durations(action).SequenceEqual(Durations(expected)));
                    if (match.IsNone) match = matches.FirstOrDefault();
                    if (match.Exists) match.Remove();
                }
                if (list == "subTnLst" && actions.Exists && actions.FirstChild.IsNone) actions.Remove();
            }
            if (owner.Child(p, "childTnLst").FirstChild.IsNone) {
                if (owner.Child(p, "subTnLst").IsNone) RemoveWithEmptyGroups(effect);
                else owner.RemoveChildren(p, "childTnLst");
            }
            ReflowAfterPreviousGroups(clickGroup);

            static IEnumerable<string?> Durations(OfficeXmlNode action) => TimingNodesNamed(action, "cTn").Select(time => time.Attribute("dur"));
        }

        internal bool HasOnlyClassicAnimationTiming() =>
            HasOnlyClassicTiming(PartRef.Root.Child(ClassicPresentationNamespace, "timing"), ReadClassicAnimations());

        private void UpdateClassicAnimation(PowerPointShape shape,
            Func<PowerPointClassicAnimation, PowerPointClassicAnimation> update) {
            uint shapeId = EnsureClassicAnimationTarget(shape);
            List<PowerPointClassicAnimation> animations =
                ReadClassicAnimations().ToList();
            int index = animations.FindIndex(animation =>
                animation.ShapeId == shapeId);
            if (index < 0) throw CreateMissingClassicAnimationException();
            animations[index] = update(animations[index]);
            SetClassicAnimations(animations);
        }

        private uint EnsureClassicAnimationTarget(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);
            if (!ReferenceEquals(shape.OwnerSlide, this)) {
                throw new ArgumentException(
                    "The animation target must belong to this slide.",
                    nameof(shape));
            }
            uint shapeId = shape.Id
                ?? throw new InvalidOperationException(
                    "The animation target has no shape identifier.");
            if (!ReadClassicAnimations().Any(animation =>
                    animation.ShapeId == shapeId)) {
                throw CreateMissingClassicAnimationException();
            }
            return shapeId;
        }

        private static InvalidOperationException
            CreateMissingClassicAnimationException() => new(
                "The target shape has no classic animation.");

        private static PowerPointClassicAnimation CopyClassicAnimation(
            PowerPointClassicAnimation animation, bool? playsSound = null,
            bool? stopsSound = null, string? soundRelationshipId = null,
            string? soundName = null) => new(animation.ShapeId,
                animation.Effect, animation.Direction, animation.BuildType,
                animation.Automatic, animation.DelayMilliseconds,
                animation.Order, animation.Reverse,
                animation.AnimateBackground, animation.AfterEffect,
                animation.TextBuild, animation.RawDimColor,
                playsSound ?? animation.PlaysSound,
                stopsSound ?? animation.StopsSound,
                playsSound == false ? null
                    : soundRelationshipId ?? animation.SoundRelationshipId,
                playsSound == false ? null : soundName ?? animation.SoundName);

        private static string GetClassicAnimationFilter(
            PowerPointClassicAnimationEffect effect, byte direction) => effect switch {
                PowerPointClassicAnimationEffect.Cut => direction == 1
                    ? "cut(throughBlack)" : "cut",
                PowerPointClassicAnimationEffect.Random => "random",
                PowerPointClassicAnimationEffect.Blinds => direction == 0
                    ? "blinds(vertical)" : "blinds(horizontal)",
                PowerPointClassicAnimationEffect.Checker => direction == 0
                    ? "checkerboard(across)" : "checkerboard(down)",
                PowerPointClassicAnimationEffect.Cover => "cover(" +
                    GetEightDirection(direction) + ")",
                PowerPointClassicAnimationEffect.Dissolve => "dissolve",
                PowerPointClassicAnimationEffect.Fade => "fade",
                PowerPointClassicAnimationEffect.Pull => "pull(" +
                    GetEightDirection(direction) + ")",
                PowerPointClassicAnimationEffect.RandomBars => direction == 0
                    ? "randomBar(horizontal)" : "randomBar(vertical)",
                PowerPointClassicAnimationEffect.Strips => "strips(" +
                    GetEightDirection(direction) + ")",
                PowerPointClassicAnimationEffect.Wipe => "wipe(" +
                    GetFourDirection(direction) + ")",
                PowerPointClassicAnimationEffect.Zoom => direction == 0
                    ? "box(out)" : "box(in)",
                PowerPointClassicAnimationEffect.Fly => "fly(" + direction
                    .ToString(CultureInfo.InvariantCulture) + ")",
                PowerPointClassicAnimationEffect.Split => "split(" + direction
                    .ToString(CultureInfo.InvariantCulture) + ")",
                PowerPointClassicAnimationEffect.Flash => "flash(" + direction
                    .ToString(CultureInfo.InvariantCulture) + ")",
                PowerPointClassicAnimationEffect.Diamond => "diamond",
                PowerPointClassicAnimationEffect.Plus => "plus",
                PowerPointClassicAnimationEffect.Wedge => "wedge",
                PowerPointClassicAnimationEffect.Wheel => "wheel(" + direction
                    .ToString(CultureInfo.InvariantCulture) + ")",
                PowerPointClassicAnimationEffect.Circle => "circle",
                _ => "cut"
            };

        private static string GetFourDirection(byte direction) => direction switch {
            1 => "u", 2 => "r", 3 => "d", _ => "l"
        };

        private static string GetEightDirection(byte direction) => direction switch {
            1 => "u", 2 => "r", 3 => "d", 4 => "lu", 5 => "ru",
            6 => "ld", 7 => "rd", _ => "l"
        };

        private static void ValidateClassicAnimation(
            PowerPointClassicAnimationEffect effect, byte direction,
            PowerPointClassicAnimationBuildType buildType, int delay,
            PowerPointClassicAnimationAfterEffect afterEffect,
            PowerPointClassicTextBuild textBuild) {
            if (!IsClassicAnimationValue((byte)effect, direction,
                    (byte)buildType, delay, (byte)afterEffect,
                    (byte)textBuild)) {
                throw new ArgumentOutOfRangeException(nameof(direction),
                    "The effect, direction, build, delay, after-effect, or text-build value is not representable by PowerPoint 97-2003.");
            }
        }

        private static bool IsClassicAnimationValue(byte effect, byte direction,
            byte build, int delay, byte after, byte textBuild) => delay >= 0
            && (build <= 0x0A || build == 0xFE)
            && after <= 3 && textBuild <= 2
            && (effect switch {
                0x00 => direction <= 2,
                0x01 => true,
                0x02 or 0x03 or 0x08 or 0x0B => direction <= 1,
                0x04 or 0x07 => direction <= 7,
                0x05 or 0x06 or 0x11 or 0x12 or 0x13 or 0x1B => direction == 0,
                0x09 => direction is >= 4 and <= 7,
                0x0A or 0x0D => direction <= 3,
                0x0C => direction <= 0x1C,
                0x0E => direction <= 2,
                0x1A => direction is 1 or 2 or 3 or 4 or 8,
                _ => false
            });

    }
}
