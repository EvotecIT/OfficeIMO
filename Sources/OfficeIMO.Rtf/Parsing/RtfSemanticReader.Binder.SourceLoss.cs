using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

/// <summary>Tells source syntax the model doesn't hold apart: what would change this document counts as loss, the rest is information.</summary>
internal static partial class RtfSemanticReader {
    private sealed partial class Binder {
        private const int MaximumDataStoreBytes = 16 * 1024 * 1024;

        // Whether the text needs the fonts and sizes RTF keeps apart for right-to-left, complex and East Asian scripts.
        private bool _hasComplexScriptText;
        private bool _hasEastAsianText;
        private bool _dropsComplexScriptFormatting;
        private bool _usesSectionNumbering;
        private readonly List<RtfGroup> _unboundDestinations = new();
        private readonly List<(RtfGroup Style, HashSet<RtfControlWord> Controls)> _unboundStyles = new();

        /// <summary>Notes which scripts a piece of body text uses, and whether its own complex-script formatting is dropped.</summary>
        private void InspectScripts(string text, CharacterState state) {
            bool complex = false;
            foreach (char character in text) {
                if (character < '\u0590') continue;
                if (IsComplexScript(character)) complex = true;
                else if (IsEastAsian(character)) _hasEastAsianText = true;
            }
            if (!complex && state.Direction != RtfTextDirection.RightToLeft) return;
            _hasComplexScriptText = true;
            if (state.ComplexFontId.HasValue && !IsSameFont(state.ComplexFontId, state.FontId ?? _document.Settings.DefaultFontId)
                || state.ComplexFontSize.HasValue && state.ComplexFontSize != (state.FontSize ?? 12d)
                || state.ComplexBold.HasValue && state.ComplexBold != state.Bold
                || state.ComplexItalic.HasValue && state.ComplexItalic != state.Italic) _dropsComplexScriptFormatting = true;
        }

        // Hebrew, Arabic, the Indic and Southeast Asian scripts and their presentation forms, by the first half of a surrogate pair beyond the basic plane. Emoji are neither.
        private static bool IsComplexScript(char value) => value is >= '\u0590' and <= '\u109F' or >= '\u1780' and <= '\u18AF'
            or >= '\uD802' and <= '\uD807' or '\uD83A' or '\uD83B' or >= '\uFB1D' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFE';

        private static bool IsEastAsian(char value) => value is >= '\u1100' and <= '\u11FF' or >= '\u2E80' and <= '\uD7FF' or >= '\uD840' and <= '\uD88F'
            or >= '\uF900' and <= '\uFAFF' or >= '\uFF00' and <= '\uFFEF';

        private bool IsSameFont(int? first, int? second) {
            if (first == second) return true;
            return first.HasValue && second.HasValue && _fontsById.TryGetValue(first.Value, out RtfFont? one) && _fontsById.TryGetValue(second.Value, out RtfFont? other)
                && string.Equals(one.Name, other.Name, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>Records what was left unbound, once the text is known.</summary>
        private void RecordUnboundSource(RtfGroup root) {
            foreach ((RtfGroup style, HashSet<RtfControlWord> controls) in _unboundStyles) RecordUnboundStyle(style, controls);
            foreach (RtfGroup destination in _unboundDestinations)
                _document.RecordUnboundDestination(destination.Destination, destination.Position, ChangesDocument(destination, root));
            if (_dropsComplexScriptFormatting) _document.RecordDroppedComplexScriptFormatting();
        }

        private void RecordUnboundStyle(RtfGroup style, HashSet<RtfControlWord> unbound) {
            RtfControlWord[] controls = style.Children.OfType<RtfControlWord>().ToArray();
            string? direction = controls.LastOrDefault(control => control.Name is "rtlch" or "ltrch")?.Name;
            int? font = Last(controls, "f"), leftIndent = Last(controls, "li"), rightIndent = Last(controls, "ri");
            string script = string.Empty;
            for (int index = 0; index < controls.Length; index++) {
                RtfControlWord control = controls[index];
                if (control.Name is "rtlch" or "ltrch" or "loch" or "hich" or "dbch") script = control.Name;
                if (!unbound.Contains(control)) continue;
                int value = control.Parameter ?? 1;
                bool loss = control.Name switch {
                    "rtlch" => direction == "rtlch",
                    "af" => UsesScript(script) && !IsSameFont(control.Parameter, font ?? _document.Settings.DefaultFontId),
                    "afs" => _hasComplexScriptText && value != (Last(controls, "fs") ?? 24),
                    "ab" => _hasComplexScriptText && (value != 0) != ((Last(controls, "b") ?? 0) != 0),
                    "ai" => _hasComplexScriptText && (value != 0) != ((Last(controls, "i") ?? 0) != 0),
                    "aspalpha" or "aspnum" or "cgrid" => _hasEastAsianText,
                    "lin" => value != (leftIndent ?? 0),
                    "rin" => value != (rightIndent ?? 0),
                    _ when control.Name.StartsWith("tsbrdr", StringComparison.Ordinal) => index + 1 < controls.Length && DrawsBorder(controls[index + 1].Name),
                    _ => ChangesText(control)
                };
                _document.RecordUnboundStyleSyntax(control.Name, control.Position, isDestination: false, loss);
            }
        }

        private bool UsesScript(string script) => script switch {
            "rtlch" => _hasComplexScriptText,
            "dbch" => _hasEastAsianText,
            "loch" or "hich" => true,
            _ => _hasComplexScriptText || _hasEastAsianText
        };

        private static int? Last(RtfControlWord[] controls, string name) {
            RtfControlWord? control = controls.LastOrDefault(item => item.Name == name);
            return control == null ? null : control.Parameter ?? 1;
        }

        private static bool DrawsBorder(string name) =>
            name.StartsWith("brdr", StringComparison.Ordinal) && name is not ("brdrnil" or "brdrnone" or "brdrtbl" or "brdrt" or "brdrl" or "brdrb" or "brdrr" or "brdrbtw" or "brdrbar");

        /// <summary>Whether a formatting control without a model property changes how text looks. Unknown ones are taken to do so.</summary>
        private static bool ChangesText(RtfControlWord control) => control.Name switch {
            // Proofing languages, script markers, save marks and the units of a width given elsewhere.
            "lang" or "langfe" or "langnp" or "langfenp" or "alang" or "fcs" or "ltrch" or "loch" or "hich" or "dbch"
                or "rsid" or "insrsid" or "charrsid" or "pararsid" or "delrsid" or "sectrsid" or "tblrsid"
                or "faauto" or "wrapdefault" or "tsvertalt" or "trftsWidth" or "trftsWidthA" or "trftsWidthB" or "tblindtype" or "ltrpar" or "ltrrow" => false,
            // Nothing is set when the value is zero.
            "caps" or "scaps" or "expnd" or "expndtw" or "kerning" or "ulc" or "itap" or "brsp" or "tblind" or "strike" or "outl" or "shad" or "embo" or "impr"
                or "up" or "dn" or "animtext" or "trwWidthA" or "trwWidthB" or "b" or "i" or "v" or "cf" or "li" or "ri" or "fi" or "lin" or "rin" or "sb" or "sa"
                or "sbauto" or "saauto" or "sl" or "slmult" or "keep" or "keepn" or "ipgp" => (control.Parameter ?? 1) != 0,
            "tscbandsh" or "tscbandsv" => control.Parameter > 1,
            "charscalex" => (control.Parameter ?? 100) != 100,
            _ => true
        };

        private bool ChangesDocument(RtfGroup group, RtfGroup root) {
            switch (group.Destination) {
                case "latentstyles":
                case "lsdlockedexcept":
                case "wgrffmtfilter":
                    return false;
                case "themedata":
                case "colorschememapping":
                    return HasThemeOnlyFormatting(root);
                case "datastore":
                    return !IsBoilerplateDataStore(group);
                case "defchp":
                case "defpap":
                    return !RepeatsNormalStyle(group, root);
                case "pgptbl":
                    return group.Children.OfType<RtfGroup>().Any(entry => entry.Children.OfType<RtfControlWord>().Any(control => control.Name != "pgp" && ChangesText(control)));
                case "pnseclvl":
                    return _usesSectionNumbering;
                case "ftnsep":
                case "ftnsepc":
                case "aftnsep":
                case "aftnsepc":
                    return !IsStandardSeparator(group);
                default:
                    return true;
            }
        }

        /// <summary>Colours and fonts are normally written as direct values beside their theme reference.</summary>
        private bool HasThemeOnlyFormatting(RtfGroup root) {
            if (_document.Fonts.Any(font => string.IsNullOrWhiteSpace(font.Name))) return true;
            bool themed = false, direct = false;
            foreach (RtfNode node in root.Children.OfType<RtfGroup>().FirstOrDefault(group => group.Destination == "colortbl")?.Children ?? Array.Empty<RtfNode>()) {
                if (node is RtfControlWord control) {
                    if (control.Name is "red" or "green" or "blue") direct = true;
                    else if (control.Name.StartsWith("c", StringComparison.Ordinal) && control.Name is not ("colortbl" or "ctint" or "cshade")) themed = true;
                } else if (node is RtfText text && text.Text.IndexOf(';') >= 0) {
                    if (themed && !direct) return true;
                    themed = direct = false;
                }
            }
            return false;
        }

        /// <summary>Text takes its defaults from the Normal style, which is kept, so defaults only matter where that style doesn't repeat them.</summary>
        private static bool RepeatsNormalStyle(RtfGroup defaults, RtfGroup root) {
            RtfGroup? normal = root.Children.OfType<RtfGroup>().FirstOrDefault(group => group.Destination == "stylesheet")?.Children.OfType<RtfGroup>()
                .FirstOrDefault(style => style.Children.OfType<RtfControlWord>().FirstOrDefault(control => control.Name is "s" or "cs" or "ds" or "ts") is not { } id
                    || id.Name == "s" && (id.Parameter ?? 0) == 0);
            var repeated = new HashSet<(string, int?)>(normal?.Children.OfType<RtfControlWord>().Select(control => (control.Name, control.Parameter))
                ?? Enumerable.Empty<(string, int?)>());
            return defaults.Children.OfType<RtfControlWord>().Where(control => control.Name is not ("defchp" or "defpap"))
                .All(control => repeated.Contains((control.Name, control.Parameter)) || !ChangesText(control));
        }

        /// <summary>Word writes the plain separator line itself when a file leaves it out.</summary>
        private static bool IsStandardSeparator(RtfGroup group) {
            bool separator = false;
            var pending = new Stack<RtfGroup>();
            pending.Push(group);
            while (pending.Count > 0) {
                foreach (RtfNode node in pending.Pop().Children) {
                    if (node is RtfGroup child) pending.Push(child);
                    else if (node is RtfText text && !string.IsNullOrWhiteSpace(text.Text)) return false;
                    else if (node is RtfControlWord control) {
                        if (control.Name is "pict" or "shp" or "object" or "field" or "u" or "chpgn") return false;
                        separator |= control.Name is "chftnsep" or "chftnsepc";
                    }
                }
            }
            return separator;
        }

        /// <summary>Word adds a data store to every file; without custom XML it holds nothing or an empty bibliography.</summary>
        private static bool IsBoilerplateDataStore(RtfGroup group) {
            var data = new List<byte>();
            int remaining = MaximumDataStoreBytes;
            foreach (RtfText text in group.Children.OfType<RtfText>()) {
                if ((remaining -= text.Text.Length / 2) < 0) return false;
                AppendHexBytes(text.Text, data);
            }
            byte[] bytes = data.ToArray();
            int start = bytes.AsSpan().IndexOf(new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 });
            if (start < 0) return bytes.Length == 0;
            if (!OfficeCompoundFileReader.TryRead(bytes.AsSpan(start).ToArray(), out OfficeCompoundFile? store, out _) || store == null) return false;
            return store.Streams.All(stream => stream.Value.Length == 0 || stream.Key.EndsWith("Properties", StringComparison.OrdinalIgnoreCase)
                || IsEmptyBibliography(stream.Value));
        }

        private static bool IsEmptyBibliography(byte[] xml) {
            try {
                using XmlReader reader = XmlReader.Create(new MemoryStream(xml), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
                if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "Sources"
                    || !reader.NamespaceURI.EndsWith("/bibliography", StringComparison.Ordinal)) return false;
                if (reader.IsEmptyElement) return true;
                reader.Read();
                return reader.MoveToContent() == XmlNodeType.EndElement;
            } catch (XmlException) {
                return false;
            }
        }
    }
}
