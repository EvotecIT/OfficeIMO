namespace OfficeIMO.PowerPoint {
    /// <summary>What a shape's click or mouse-over action does during a slide show.</summary>
    public enum PowerPointActionKind {
        /// <summary>Opens an external address or file.</summary>
        Hyperlink,
        /// <summary>Goes to a slide of the presentation.</summary>
        Slide,
        /// <summary>Goes to the next slide.</summary>
        NextSlide,
        /// <summary>Goes to the previous slide.</summary>
        PreviousSlide,
        /// <summary>Goes to the first slide.</summary>
        FirstSlide,
        /// <summary>Goes to the last slide.</summary>
        LastSlide,
        /// <summary>Goes back to the last slide viewed.</summary>
        LastSlideViewed,
        /// <summary>Ends the slide show.</summary>
        EndShow,
        /// <summary>Starts a program.</summary>
        RunProgram,
        /// <summary>Runs a macro of the presentation.</summary>
        RunMacro,
        /// <summary>Shows a custom show; set it with <see cref="PowerPointCustomShow"/> actions.</summary>
        CustomShow,
        /// <summary>An action this model doesn't name, such as an OLE verb; it reads back unchanged.</summary>
        Other
    }

    /// <summary>
    ///     A shape's click or mouse-over action (Insert &gt; Action). Create one with the static members, or read one from
    ///     <see cref="PowerPointShape.ClickAction"/> and <see cref="PowerPointShape.HoverAction"/>.
    /// </summary>
    public sealed class PowerPointAction {
        internal const string ShowJumpPrefix = "ppaction://hlinkshowjump?jump=";
        internal const string ProgramAction = "ppaction://program";
        internal const string MacroPrefix = "ppaction://macro?name=";

        private PowerPointAction(PowerPointActionKind kind, string? target, string? actionUri, PowerPointSlide? slide = null) {
            Kind = kind;
            Target = target;
            ActionUri = actionUri;
            TargetSlide = slide;
        }

        /// <summary>What the action does.</summary>
        public PowerPointActionKind Kind { get; }

        /// <summary>
        ///     The address for <see cref="PowerPointActionKind.Hyperlink"/>, the program for
        ///     <see cref="PowerPointActionKind.RunProgram"/>, the macro name for <see cref="PowerPointActionKind.RunMacro"/>
        ///     or <c>#slide-N</c> for <see cref="PowerPointActionKind.Slide"/>; null for the others.
        /// </summary>
        public string? Target { get; }

        /// <summary>The stored <c>ppaction://</c> value, or null for a plain hyperlink.</summary>
        public string? ActionUri { get; }

        /// <summary>The slide a <see cref="PowerPointActionKind.Slide"/> action goes to.</summary>
        internal PowerPointSlide? TargetSlide { get; }

        /// <summary>Optional screen tip shown when pointing at the shape.</summary>
        public string? Tooltip { get; set; }

        /// <summary>Whether the action stops any sound already playing (Stop previous sound).</summary>
        public bool? StopPreviousSound { get; set; }

        /// <summary>Goes to the next slide.</summary>
        public static PowerPointAction NextSlide() => Jump(PowerPointActionKind.NextSlide, "nextslide");

        /// <summary>Goes to the previous slide.</summary>
        public static PowerPointAction PreviousSlide() => Jump(PowerPointActionKind.PreviousSlide, "previousslide");

        /// <summary>Goes to the first slide.</summary>
        public static PowerPointAction FirstSlide() => Jump(PowerPointActionKind.FirstSlide, "firstslide");

        /// <summary>Goes to the last slide.</summary>
        public static PowerPointAction LastSlide() => Jump(PowerPointActionKind.LastSlide, "lastslide");

        /// <summary>Goes back to the last slide viewed.</summary>
        public static PowerPointAction LastSlideViewed() => Jump(PowerPointActionKind.LastSlideViewed, "lastslideviewed");

        /// <summary>Ends the slide show.</summary>
        public static PowerPointAction EndShow() => Jump(PowerPointActionKind.EndShow, "endshow");

        /// <summary>Starts a program, such as <c>C:\Tools\report.exe</c>.</summary>
        public static PowerPointAction RunProgram(string path) {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("A program path is required.", nameof(path));
            return new PowerPointAction(PowerPointActionKind.RunProgram, path, ProgramAction);
        }

        /// <summary>Runs a macro of the presentation by name, such as <c>Module1.ShowTotals</c>.</summary>
        public static PowerPointAction RunMacro(string name) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("A macro name is required.", nameof(name));
            return new PowerPointAction(PowerPointActionKind.RunMacro, name, MacroPrefix + name);
        }

        /// <summary>Opens an absolute address, such as a web page or a file.</summary>
        public static PowerPointAction OpenHyperlink(Uri uri) {
            ArgumentNullException.ThrowIfNull(uri);
            if (!uri.IsAbsoluteUri) throw new ArgumentException("A hyperlink action needs an absolute address.", nameof(uri));
            return new PowerPointAction(PowerPointActionKind.Hyperlink, uri.OriginalString, null);
        }

        /// <summary>Goes to a slide of the same presentation.</summary>
        public static PowerPointAction GoToSlide(PowerPointSlide slide) {
            ArgumentNullException.ThrowIfNull(slide);
            return new PowerPointAction(PowerPointActionKind.Slide, null, PowerPointHyperlinkResolver.SlideJumpAction, slide);
        }

        internal static PowerPointAction Read(string? action, string? target, string? tooltip, bool? stopSound, PowerPointSlide? targetSlide = null) {
            PowerPointActionKind kind;
            string? value = target;
            if (string.IsNullOrEmpty(action)) {
                kind = PowerPointActionKind.Hyperlink;
            } else if (action!.StartsWith(ShowJumpPrefix, StringComparison.OrdinalIgnoreCase)) {
                kind = action.Substring(ShowJumpPrefix.Length).ToLowerInvariant() switch {
                    "nextslide" => PowerPointActionKind.NextSlide,
                    "previousslide" => PowerPointActionKind.PreviousSlide,
                    "firstslide" => PowerPointActionKind.FirstSlide,
                    "lastslide" => PowerPointActionKind.LastSlide,
                    "lastslideviewed" => PowerPointActionKind.LastSlideViewed,
                    "endshow" => PowerPointActionKind.EndShow,
                    _ => PowerPointActionKind.Other
                };
                value = null;
            } else if (action.StartsWith(ProgramAction, StringComparison.OrdinalIgnoreCase)) {
                kind = PowerPointActionKind.RunProgram;
            } else if (action.StartsWith(MacroPrefix, StringComparison.OrdinalIgnoreCase)) {
                kind = PowerPointActionKind.RunMacro;
                value = action.Substring(MacroPrefix.Length);
            } else if (action.StartsWith(PowerPointHyperlinkResolver.SlideJumpAction, StringComparison.OrdinalIgnoreCase)) {
                kind = PowerPointActionKind.Slide;
            } else if (PowerPointCustomShowAction.IsCustomShowAction(action)) {
                kind = PowerPointActionKind.CustomShow;
                value = null;
            } else {
                kind = action.StartsWith("ppaction://hlinkfile", StringComparison.OrdinalIgnoreCase)
                    || action.StartsWith("ppaction://hlinkpres", StringComparison.OrdinalIgnoreCase)
                    ? PowerPointActionKind.Hyperlink : PowerPointActionKind.Other;
            }
            return new PowerPointAction(kind, value, action, kind == PowerPointActionKind.Slide ? targetSlide : null) { Tooltip = tooltip, StopPreviousSound = stopSound };
        }

        private static PowerPointAction Jump(PowerPointActionKind kind, string jump) => new(kind, null, ShowJumpPrefix + jump);

        /// <inheritdoc />
        public override string ToString() => Target == null ? Kind.ToString() : Kind + ": " + Target;
    }
}
