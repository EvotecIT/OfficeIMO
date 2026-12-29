using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const int ThemeNamespace = OfficeXmlNamespaces.DrawingML;

        /// <summary>
        ///     Gets or sets the name of the presentation theme.
        /// </summary>
        public string ThemeName {
            get {
                ThrowIfDisposed();
                return MasterPartRef(0).RelatedPart(PowerPointPartRef.ThemeRelationshipType).Root.Attribute("name") ?? string.Empty;
            }
            set {
                ThrowIfDisposed();
                PowerPointPartRef theme = EnsureThemePart(RequireMasterPartRef(0));
                theme.Root.SetAttribute("name", value);
                theme.MarkEdited();
            }
        }

        /// <summary>
        ///     Gets the color in a theme slot, or null when the theme doesn't define it.
        /// </summary>
        /// <param name="role">A role with a theme slot: text, backgrounds, accents and hyperlinks.</param>
        /// <param name="masterIndex">The zero-based slide master whose theme is read.</param>
        public OfficeColor? GetThemeColor(OfficeColorRole role, int masterIndex = 0) =>
            GetThemeColorHex(role.ToThemeSlot(), masterIndex) is { } hex && OfficeColor.TryParse(hex, out OfficeColor color)
                ? color : null;

        /// <summary>
        ///     Sets the color in a theme slot.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeColor(OfficeColorRole role, OfficeColor color, int masterIndex = 0) =>
            SetThemeColorHex(role.ToThemeSlot(), color.Resolve(OfficeTheme.Default).ToRgbHex(), masterIndex);

        /// <summary>
        ///     Sets the color in a theme slot on every slide master.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeColorForAllMasters(OfficeColorRole role, OfficeColor color) {
            ThrowIfDisposed();
            int masterCount = MasterCount;
            for (int i = 0; i < masterCount; i++) {
                SetThemeColor(role, color, i);
            }
        }

        /// <summary>
        ///     Sets several theme slots at once.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeColors(IReadOnlyDictionary<OfficeColorRole, OfficeColor> colors, int masterIndex = 0) {
            ArgumentNullException.ThrowIfNull(colors);
            SetThemeColorsHex(colors.ToDictionary(pair => pair.Key.ToThemeSlot(), pair => pair.Value.Resolve(OfficeTheme.Default).ToRgbHex()), masterIndex);
        }

        /// <summary>
        ///     Sets theme slots on every slide master.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeColorsForAllMasters(IReadOnlyDictionary<OfficeColorRole, OfficeColor> colors) {
            ArgumentNullException.ThrowIfNull(colors);
            SetThemeColorsHexForAllMasters(colors.ToDictionary(pair => pair.Key.ToThemeSlot(), pair => pair.Value.Resolve(OfficeTheme.Default).ToRgbHex()));
        }

        /// <summary>
        ///     Returns the theme colors the master defines, keyed by role.
        /// </summary>
        public IReadOnlyDictionary<OfficeColorRole, OfficeColor> GetThemeColors(int masterIndex = 0) =>
            PowerPointTextValueMaps.ToRoleColors(GetThemeColorHexes(masterIndex));

        internal string? GetThemeColorHex(PowerPointThemeColor color, int masterIndex = 0) {
            ThrowIfDisposed();
            OfficeXmlNode scheme = ThemeElements(RequireMasterPartRef(masterIndex)).Child(ThemeNamespace, "clrScheme");
            return scheme.IsNone ? null : GetThemeColorValue(scheme.Child(ThemeNamespace, ColorElementName(color, masterIndex)));
        }

        internal void SetThemeColorHex(PowerPointThemeColor color, string hexValue, int masterIndex = 0) {
            ThrowIfDisposed();
            ArgumentException.ThrowIfNullOrWhiteSpace(hexValue);

            PowerPointPartRef theme = EnsureThemePart(RequireMasterPartRef(masterIndex));
            OfficeXmlNode scheme = EnsureScheme(theme, "clrScheme");
            string name = ColorElementName(color, masterIndex);
            OfficeXmlNode element = scheme.Child(ThemeNamespace, name);
            // A missing slot goes last, as the model added it.
            if (element.IsNone) element = scheme.Append(scheme.CreateElement(ThemeNamespace, name));
            element.RemoveChildren(ThemeNamespace, "srgbClr");
            element.RemoveChildren(ThemeNamespace, "sysClr");
            element.Append(element.CreateElement(ThemeNamespace, "srgbClr")).SetAttribute("val", hexValue);
            if (OwnsLayoutTheme && color is (PowerPointThemeColor.Dark1 or PowerPointThemeColor.Light1)) MapDarkColors(masterIndex, scheme);
            theme.MarkEdited();
            RefreshLayoutTheme(masterIndex);
        }

        // Moves the darker of text and background to the dark slots, with their secondary colors, when they were set the other way around.
        private void MapDarkColors(int masterIndex, OfficeXmlNode scheme) {
            PowerPointPartRef master = RequireMasterPartRef(masterIndex);
            if (!OfficeColor.TryParse(GetThemeColorValue(scheme.Child(ThemeNamespace, "dk1")), out OfficeColor dark)
                || !OfficeColor.TryParse(GetThemeColorValue(scheme.Child(ThemeNamespace, "lt1")), out OfficeColor light)
                || OfficeColorContrast.ContrastRatio(dark, OfficeColor.Black) <= OfficeColorContrast.ContrastRatio(light, OfficeColor.Black)) return;
            OfficeXmlNode map = PowerPointColorMap.Of(master.Root);
            if (map.IsNone) return;
            PowerPointColorMap.SetDark(master.Root, dark: PowerPointColorMap.Slot(map, "bg1") == "lt1");
            foreach ((string first, string second) in new[] { ("dk1", "lt1"), ("dk2", "lt2") }) {
                OfficeXmlNode one = scheme.Child(ThemeNamespace, first), other = scheme.Child(ThemeNamespace, second);
                if (one.IsNone || other.IsNone) continue;
                List<OfficeXmlNode> colors = one.Children().ToList();
                foreach (OfficeXmlNode child in other.Children().ToList()) { child.Remove(); one.Append(child); }
                foreach (OfficeXmlNode child in colors) { child.Remove(); other.Append(child); }
            }
            master.MarkEdited();
        }

        internal void SetThemeColorsHex(IDictionary<PowerPointThemeColor, string> colors, int masterIndex = 0) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(colors);

            foreach (KeyValuePair<PowerPointThemeColor, string> entry in colors) {
                SetThemeColorHex(entry.Key, entry.Value, masterIndex);
            }
        }

        internal void SetThemeColorsHexForAllMasters(IDictionary<PowerPointThemeColor, string> colors) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(colors);
            int masterCount = MasterCount;
            for (int i = 0; i < masterCount; i++) {
                SetThemeColorsHex(colors, i);
            }
        }

        internal IReadOnlyDictionary<PowerPointThemeColor, string> GetThemeColorHexes(int masterIndex = 0) {
            ThrowIfDisposed();
            OfficeXmlNode scheme = ThemeElements(RequireMasterPartRef(masterIndex)).Child(ThemeNamespace, "clrScheme");
            var colors = new Dictionary<PowerPointThemeColor, string>();
            if (scheme.IsNone) {
                return colors;
            }

            foreach (PowerPointThemeColor color in global::OfficeIMO.Internal.EnumCompat.GetValues<PowerPointThemeColor>()) {
                string? hexValue = GetThemeColorValue(scheme.Child(ThemeNamespace, ColorElementName(color, masterIndex)));
                if (!string.IsNullOrEmpty(hexValue)) {
                    colors[color] = hexValue!;
                }
            }

            return colors;
        }

        /// <summary>
        ///     Gets the major/minor Latin fonts for the theme.
        /// </summary>
        public PowerPointThemeFontInfo GetThemeLatinFonts(int masterIndex = 0) {
            ThrowIfDisposed();
            PowerPointThemeFontSet fonts = GetThemeFonts(masterIndex);
            return new PowerPointThemeFontInfo(fonts.MajorLatin, fonts.MinorLatin);
        }

        /// <summary>
        ///     Sets the major/minor Latin fonts for the theme.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeLatinFonts(string majorLatin, string minorLatin, int masterIndex = 0) {
            ThrowIfDisposed();
            ArgumentException.ThrowIfNullOrWhiteSpace(majorLatin);
            ArgumentException.ThrowIfNullOrWhiteSpace(minorLatin);

            SetThemeFonts(new PowerPointThemeFontSet(majorLatin, minorLatin, null, null, null, null),
                masterIndex, keepExistingWhenNull: true);
        }

        /// <summary>
        ///     Sets the major/minor Latin fonts across all masters.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeLatinFontsForAllMasters(string majorLatin, string minorLatin) {
            ThrowIfDisposed();
            int masterCount = MasterCount;
            for (int i = 0; i < masterCount; i++) {
                SetThemeLatinFonts(majorLatin, minorLatin, i);
            }
        }

        /// <summary>
        ///     Gets the major/minor fonts (Latin, East Asian, and complex script).
        /// </summary>
        public PowerPointThemeFontSet GetThemeFonts(int masterIndex = 0) {
            ThrowIfDisposed();
            OfficeXmlNode scheme = ThemeElements(RequireMasterPartRef(masterIndex)).Child(ThemeNamespace, "fontScheme");
            OfficeXmlNode major = scheme.Child(ThemeNamespace, "majorFont"), minor = scheme.Child(ThemeNamespace, "minorFont");

            return new PowerPointThemeFontSet(
                major.Child(ThemeNamespace, "latin").Attribute("typeface"),
                minor.Child(ThemeNamespace, "latin").Attribute("typeface"),
                major.Child(ThemeNamespace, "ea").Attribute("typeface"),
                minor.Child(ThemeNamespace, "ea").Attribute("typeface"),
                major.Child(ThemeNamespace, "cs").Attribute("typeface"),
                minor.Child(ThemeNamespace, "cs").Attribute("typeface"));
        }

        /// <summary>
        ///     Sets the major/minor fonts (Latin, East Asian, and complex script).
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeFonts(PowerPointThemeFontSet fonts, int masterIndex = 0, bool keepExistingWhenNull = true) {
            ThrowIfDisposed();
            PowerPointPartRef theme = EnsureThemePart(RequireMasterPartRef(masterIndex));
            OfficeXmlNode scheme = EnsureScheme(theme, "fontScheme");
            OfficeXmlNode major = scheme.GetOrAddChild(ThemeNamespace, "majorFont", AFontSchemeView.Order);
            OfficeXmlNode minor = scheme.GetOrAddChild(ThemeNamespace, "minorFont", AFontSchemeView.Order);

            SetThemeFont(major, fonts.MajorLatin, fonts.MajorEastAsian, fonts.MajorComplexScript, keepExistingWhenNull);
            SetThemeFont(minor, fonts.MinorLatin, fonts.MinorEastAsian, fonts.MinorComplexScript, keepExistingWhenNull);
            theme.MarkEdited();
            RefreshLayoutTheme(masterIndex);
        }

        /// <summary>
        ///     Sets the major/minor fonts (Latin, East Asian, and complex script) across all masters.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeFontsForAllMasters(PowerPointThemeFontSet fonts, bool keepExistingWhenNull = true) {
            ThrowIfDisposed();
            int masterCount = MasterCount;
            for (int i = 0; i < masterCount; i++) {
                SetThemeFonts(fonts, i, keepExistingWhenNull);
            }
        }

        /// <summary>
        ///     Sets the theme name across all masters.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeNameForAllMasters(string name) {
            ThrowIfDisposed();
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            int masterCount = MasterCount;
            for (int i = 0; i < masterCount; i++) {
                PowerPointPartRef theme = EnsureThemePart(RequireMasterPartRef(i));
                theme.Root.SetAttribute("name", name);
                theme.MarkEdited();
            }
        }

        /// <summary>Sets the name of a selected master's theme without restyling its layouts.</summary>
        /// <param name="name">Non-empty theme name.</param>
        /// <param name="masterIndex">Zero-based master position.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetThemeName(string name, int masterIndex = 0) {
            ThrowIfDisposed();
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            PowerPointPartRef theme = EnsureThemePart(RequireMasterPartRef(masterIndex));
            OfficeXmlNode root = theme.Root;
            root.GetOrAddChild(ThemeNamespace, "themeElements", AOfficeStyleSheetView.Order);
            root.SetAttribute("name", name);
            theme.MarkEdited();
        }

        /// <summary>
        ///     Gets the list of table styles available in the presentation.
        /// </summary>
        public IReadOnlyList<PowerPointTableStyleInfo> TableStyles {
            get {
                ThrowIfDisposed();
                List<PowerPointTableStyleInfo> styles = new();
                HashSet<string> seenStyleIds = new(StringComparer.OrdinalIgnoreCase);
                foreach (OfficeXmlNode style in EnsureTableStylesPart().Root.Children(ThemeNamespace, "tblStyle")) {
                    string styleId = style.Attribute("styleId") ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(styleId) || !seenStyleIds.Add(styleId)) {
                        continue;
                    }

                    styles.Add(new PowerPointTableStyleInfo(styleId, style.Attribute("styleName") ?? string.Empty));
                }

                if (styles.Count == 0) {
                    using Stream? resource = typeof(PowerPointDocument).Assembly
                        .GetManifestResourceStream(TableStylesResourceName);
                    if (resource != null) {
                        AddTableStylesFromStream(styles, seenStyleIds, resource);
                    }
                }

                return styles.Count == 0 ? Array.Empty<PowerPointTableStyleInfo>() : styles;
            }
        }

        private static void AddTableStylesFromStream(List<PowerPointTableStyleInfo> styles, ISet<string> seenStyleIds, Stream stream) {
            XDocument document = PowerPointXmlReader.LoadPackagePartXml(stream);
            XElement? root = document.Root;
            if (root == null) {
                return;
            }

            XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
            foreach (XElement style in root.Elements(drawing + "tblStyle")) {
                string styleId = style.Attribute("styleId")?.Value ?? string.Empty;
                if (string.IsNullOrWhiteSpace(styleId) || !seenStyleIds.Add(styleId)) {
                    continue;
                }

                string name = style.Attribute("styleName")?.Value ?? string.Empty;
                styles.Add(new PowerPointTableStyleInfo(styleId, name));
            }
        }

        // The number of slide masters, in relationship order as the index-based APIs count them.
        private int MasterCount => PresentationPartRef.RelatedParts(PowerPointPartRef.SlideMasterRelationshipType).Count();

        // The theme elements of a master's theme, or none.
        private static OfficeXmlNode ThemeElements(PowerPointPartRef master) =>
            master.RelatedPart(PowerPointPartRef.ThemeRelationshipType).Root.Child(ThemeNamespace, "themeElements");

        private PowerPointPartRef EnsureThemePart(PowerPointPartRef master) {
            PowerPointPartRef theme = master.RelatedPart(PowerPointPartRef.ThemeRelationshipType);
            OfficeXmlNode root = theme.Root;
            if (root.IsNone) {
                OfficeOpcEditablePackage package = EditablePackage
                    ?? throw new InvalidOperationException("The slide master's theme cannot be edited.");
                string partName;
                if (theme.IsNone) {
                    partName = NextPartName(package, MasterThemeContentType, PartDirectory(master.Name) + "theme/theme", ".xml");
                    OfficeXmlTree tree = package.CreateXmlPart(partName, MasterThemeContentType, ThemeNamespace, "theme");
                    try {
                        package.AddRelationship(master.Name, PowerPointPartRef.ThemeRelationshipType, partName, id: OfficeOpcEditablePackage.RandomRelationshipId());
                    } catch {
                        package.DeletePart(partName);
                        throw;
                    }
                    root = new OfficeXmlNode(tree, tree.Root);
                    theme = PowerPointPartRef.Package(this, partName);
                    InvalidatePackageRelationships();
                } else {
                    partName = theme.Name;
                    if (!package.TryGetBinaryLength(partName, out long length) || length != 0) {
                        throw new InvalidDataException("The slide master's theme part is not valid XML.");
                    }
                    OfficeXmlTree tree = OfficeXmlTree.Create(package.Namespaces, ThemeNamespace, "theme");
                    theme.ReplaceBytes(tree.WriteElement(tree.Root));
                    root = theme.Root;
                }
                MarkPackageEdited();
            }

            if (!root.Is(ThemeNamespace, "theme")) throw new InvalidDataException("The slide master's theme part has no theme root.");
            root.GetOrAddChild(ThemeNamespace, "themeElements", AOfficeStyleSheetView.Order);
            return theme;
        }

        // The colour or font scheme of a theme, added with the name Office when missing.
        private static OfficeXmlNode EnsureScheme(PowerPointPartRef theme, string localName) {
            OfficeXmlNode elements = theme.Root.Child(ThemeNamespace, "themeElements");
            OfficeXmlNode scheme = elements.Child(ThemeNamespace, localName);
            if (!scheme.IsNone) return scheme;
            scheme = elements.AddOrdered(ThemeNamespace, localName, ABaseStylesView.Order);
            scheme.SetAttribute("name", "Office");
            return scheme;
        }

        private static string? GetThemeColorValue(OfficeXmlNode element) {
            string? rgbColor = element.Child(ThemeNamespace, "srgbClr").Attribute("val");
            if (!string.IsNullOrWhiteSpace(rgbColor)) {
                return rgbColor;
            }

            return element.Child(ThemeNamespace, "sysClr").Attribute("lastClr");
        }

        // Replaces the Latin, East Asian and complex script fonts, first in the collection in that order.
        private static void SetThemeFont(OfficeXmlNode parent, string? latin, string? eastAsian, string? complexScript, bool keepExistingWhenNull) {
            OfficeXmlNode resolvedLatin = ResolveThemeFont(parent, "latin", latin, keepExistingWhenNull);
            OfficeXmlNode resolvedEastAsian = ResolveThemeFont(parent, "ea", eastAsian, keepExistingWhenNull);
            OfficeXmlNode resolvedComplexScript = ResolveThemeFont(parent, "cs", complexScript, keepExistingWhenNull);

            parent.RemoveChildren(ThemeNamespace, "latin");
            parent.RemoveChildren(ThemeNamespace, "ea");
            parent.RemoveChildren(ThemeNamespace, "cs");

            OfficeXmlNode first = parent.FirstChild;
            parent.InsertBefore(resolvedLatin, first);
            parent.InsertBefore(resolvedEastAsian, first);
            parent.InsertBefore(resolvedComplexScript, first);
        }

        private static OfficeXmlNode ResolveThemeFont(OfficeXmlNode parent, string localName, string? typeface, bool keepExistingWhenNull) {
            OfficeXmlNode existing = parent.Child(ThemeNamespace, localName);
            existing = existing.IsNone ? default : existing.Clone();
            if (typeface == null) {
                // DrawingML requires all three font slots even when no typeface is specified.
                if (keepExistingWhenNull && !existing.IsNone) return existing;
                OfficeXmlNode empty = parent.CreateElement(ThemeNamespace, localName);
                empty.SetAttribute("typeface", string.Empty);
                return empty;
            }
            ArgumentException.ThrowIfNullOrWhiteSpace(typeface);

            OfficeXmlNode font = existing.IsNone ? parent.CreateElement(ThemeNamespace, localName) : existing;
            if (localName == "latin") {
                if (!string.Equals(font.Attribute("typeface"), typeface, StringComparison.Ordinal) || font.Attribute("panose") == null) {
                    PowerPointFontClassification.Apply(font, typeface);
                }
            } else {
                font.SetAttribute("typeface", typeface);
                if (!existing.IsNone && !string.Equals(parent.Child(ThemeNamespace, localName).Attribute("typeface"), typeface, StringComparison.Ordinal)) {
                    font.RemoveAttribute("panose");
                }
            }
            return font;
        }

        // The colors are named for their use: Dark1 is the text and Light1 the background, whichever slot the master maps them to.
        private string ColorElementName(PowerPointThemeColor color, int masterIndex) => color switch {
            PowerPointThemeColor.Dark1 => PowerPointColorMap.Slot(PowerPointColorMap.Of(RequireMasterPartRef(masterIndex).Root), "tx1"),
            PowerPointThemeColor.Light1 => PowerPointColorMap.Slot(PowerPointColorMap.Of(RequireMasterPartRef(masterIndex).Root), "bg1"),
            PowerPointThemeColor.Dark2 => PowerPointColorMap.Slot(PowerPointColorMap.Of(RequireMasterPartRef(masterIndex).Root), "tx2"),
            PowerPointThemeColor.Light2 => PowerPointColorMap.Slot(PowerPointColorMap.Of(RequireMasterPartRef(masterIndex).Root), "bg2"),
            PowerPointThemeColor.Accent1 => "accent1",
            PowerPointThemeColor.Accent2 => "accent2",
            PowerPointThemeColor.Accent3 => "accent3",
            PowerPointThemeColor.Accent4 => "accent4",
            PowerPointThemeColor.Accent5 => "accent5",
            PowerPointThemeColor.Accent6 => "accent6",
            PowerPointThemeColor.Hyperlink => "hlink",
            PowerPointThemeColor.FollowedHyperlink => "folHlink",
            _ => "dk1"
        };
    }
}
