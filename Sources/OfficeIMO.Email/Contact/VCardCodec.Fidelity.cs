namespace OfficeIMO.Email;

/// <summary>What a contact read from a vCard does not hold, named by the properties of the card.</summary>
internal sealed class VCardProjectionDetails {
    private readonly List<string> _lost = new List<string>();
    private readonly List<string> _adjusted = new List<string>();
    private readonly HashSet<string> _knownLost = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _knownAdjusted = new HashSet<string>(StringComparer.Ordinal);

    /// <summary>Contact data without a field.</summary>
    internal IReadOnlyList<string> Lost => _lost;

    /// <summary>Labels, identifiers and display hints that say something about data the contact keeps.</summary>
    internal IReadOnlyList<string> Adjusted => _adjusted;

    /// <summary>Whether the picture is only a web address. It is not downloaded, and a contact has no field for the address.</summary>
    internal bool HasPhotoAddress { get; set; }

    internal void AddLost(string name) {
        if (_knownLost.Add(name)) _lost.Add(name);
    }

    internal void AddAdjusted(string name) {
        if (_knownAdjusted.Add(name)) _adjusted.Add(name);
    }
}

internal static partial class VCardCodec {
    // The card and the program that wrote it, not the person. The country code in X-ABADR is read with its address.
    private static readonly HashSet<string> CardBookkeeping = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "CLIENTPIDMAP", "PRODID", "PROFILE", "REV", "VERSION", "X-ABADR", "X-MS-SIGNATURE"
    };

    // Identifiers, labels and display settings of the program that wrote the card. The data they describe is in other properties.
    private static readonly HashSet<string> DescriptiveProperties = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "UID", "X-ABLABEL", "X-ABSHOWAS", "X-ABUID", "X-IMAGEHASH", "X-IMAGETYPE", "X-MS-CARDPICTURE",
        "X-MS-OL-DEFAULT-POSTAL-ADDRESS", "X-MS-OL-DESIGN", "X-SHARED-PHOTO-DISPLAY-PREF"
    };

    // How the value was written. Reading it has used this up.
    private static readonly HashSet<string> SyntaxParameters = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "CHARSET", "MEDIATYPE", "PID", "VALUE", OmitYearParameter
    };

    private static readonly HashSet<string> DescriptiveParameters = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "ALTID", "LABEL", "LANGUAGE", "PREF", "SORT-AS", "TYPE", "X-SERVICE-TYPE"
    };

    // Parameters of the message part that name the file or say how it is encoded.
    private static readonly HashSet<string> FileParameters = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "DELSP", "FORMAT", "NAME", "PROFILE", "VERSION", "X-UNIX-MODE"
    };

    /// <summary>Returns the record of what the contact does not hold, which the card or the message around it can add to.</summary>
    internal static VCardProjectionDetails GetDetails(EmailDocument document) =>
        document.VCardProjection ??= new VCardProjectionDetails();

    /// <summary>Reports the card details that a contact has no field for.</summary>
    internal static EmailDiagnostic? CreateAdjustedDiagnostic(EmailDocument document, string location) =>
        document.VCardProjection is { Adjusted.Count: > 0 } details
            ? new EmailDiagnostic("EMAIL_VCARD_DETAILS_NOT_PROJECTED",
                "The contact keeps the data, but it has no place for these labels and identifiers of the vCard: " +
                string.Join(", ", details.Adjusted) + ".", OfficeDiagnosticSeverity.Information, location)
            : null;

    /// <summary>Reports a picture that is only a web address. The contact is complete enough to be saved without it.</summary>
    internal static EmailDiagnostic? CreatePhotoAddressDiagnostic(EmailDocument document, string location) =>
        document.VCardProjection?.HasPhotoAddress == true
            ? new EmailDiagnostic("EMAIL_VCARD_PHOTO_ADDRESS_NOT_PROJECTED",
                "The PHOTO of the vCard is a web address. It is not downloaded, and an Outlook contact has no place for the address, so the contact has no picture.",
                OfficeDiagnosticSeverity.Warning, location, OfficeConversionLossKind.Omission)
            : null;

    private static void AssessProperties(IReadOnlyList<VCardProperty> properties, VCardProjectionDetails details) {
        if (properties.Count(property => property.Name == "BEGIN") > 1) details.AddLost("the second and later cards");
        foreach (VCardProperty property in properties) {
            if (property.Name is "BEGIN" or "END" || CardBookkeeping.Contains(property.Name) ||
                IsBlank(property)) continue;
            if (DescriptiveProperties.Contains(property.Name)) details.AddAdjusted(property.Name);
            else if (!ProjectedVCardProperties.Contains(property.Name) && !ProjectedVCardExtensions.Contains(property.Name)) details.AddLost(property.Name);
            else AssessParameters(property, details);
        }
        foreach (IGrouping<string, VCardProperty> repeated in properties
                     .Where(property => ProjectedVCardProperties.Contains(property.Name) || ProjectedVCardExtensions.Contains(property.Name))
                     .Where(property => !RepeatableProjectedVCardProperties.Contains(property.Name) && !CardBookkeeping.Contains(property.Name))
                     .GroupBy(property => property.Name, StringComparer.OrdinalIgnoreCase)
                     .Where(group => group.Skip(1).Any())) {
            string content = GetContent(repeated.Key, repeated.First());
            if (repeated.Skip(1).Any(property => !IsBlank(property) && GetContent(repeated.Key, property) != content)) details.AddLost(repeated.Key + " (more than one)");
        }
        AssessAddresses(properties, details);
        AssessUrls(properties, details);
    }

    /// <summary>Whether a semicolon separates the parts of the value. In a text it is a part of what the text says.</summary>
    private static bool HasParts(string name) => name is "ADR" or "N" or "ORG" ||
        !ProjectedVCardProperties.Contains(name) && !ProjectedVCardExtensions.Contains(name);

    private static bool IsBlank(VCardProperty property) =>
        string.IsNullOrWhiteSpace(HasParts(property.Name) ? property.Value.Replace(";", string.Empty) : property.Value);

    /// <summary>
    /// Returns what a property says in one spelling, to compare it with another one: dates in one form, texts without
    /// escapes, and values with parts escaped alike and without empty parts at the end.
    /// </summary>
    private static string GetContent(string name, VCardProperty property) {
        if (name is "BDAY" or "ANNIVERSARY" && ReadDate(property) is { } date) return FormatDate(date);
        if (!HasParts(name)) return Unescape(property.Value);
        string[] parts = SplitEscaped(property.Value, ';');
        int count = parts.Length;
        while (count > 0 && string.IsNullOrWhiteSpace(parts[count - 1])) count--;
        return string.Join(";", parts.Take(count).Select(ContentLineText.Escape));
    }

    private static void AssessParameters(VCardProperty property, VCardProjectionDetails details) {
        bool hasFieldsByType = property.Name is "ADR" or "EMAIL" or "LABEL" or "TEL" or "URL";
        foreach (KeyValuePair<string, string> parameter in property.Parameters) {
            string key = parameter.Key.ToUpperInvariant();
            if (SyntaxParameters.Contains(key) || hasFieldsByType && key is "TYPE" or "PREF" ||
                property.Name == "ADR" && key == "LABEL" || property.Name == "PHOTO" && key is "TYPE" or "ENCODING") continue;
            string name = property.Name + ";" + key;
            if (key == "ENCODING") {
                if (!parameter.Value.Split(',').All(value => value.Trim().ToUpperInvariant() is "QUOTED-PRINTABLE" or "QP" or "7BIT" or "8BIT")) {
                    details.AddLost(name);
                }
            } else if (DescriptiveParameters.Contains(key) || property.Name == "PHOTO") {
                // The other parameters of a picture say how the source program crops or shows it.
                details.AddAdjusted(name);
            } else {
                details.AddLost(name);
            }
        }
    }

    /// <summary>
    /// Assesses the parameters of the message part that holds the card. Those that describe the file are only noted. The
    /// profile vCard repeats the media type.
    /// </summary>
    internal static void AssessPartParameters(IEnumerable<KeyValuePair<string, string>> parameters, VCardProjectionDetails details) {
        foreach (KeyValuePair<string, string> parameter in parameters) {
            string key = parameter.Key.ToUpperInvariant();
            if (key == "CHARSET" || key == "PROFILE" && parameter.Value.Trim().Equals("vcard", StringComparison.OrdinalIgnoreCase)) continue;
            string name = "Content-Type;" + key + " (part header)";
            if (FileParameters.Contains(key) || key.StartsWith("X-MAC-", StringComparison.Ordinal) || key.StartsWith("X-APPLE-", StringComparison.Ordinal)) {
                details.AddAdjusted(name);
            } else {
                details.AddLost(name);
            }
        }
    }

    /// <summary>Notes a type that the contact field does not express, such as the kind of an email address.</summary>
    private static void AssessTypes(VCardProperty property, VCardProjectionDetails details, params string[] expressed) {
        bool unexpressed = GetTypes(property).Split(',').Select(value => value.Trim()).Where(value => value.Length > 0)
            .Any(value => !expressed.Contains(value, StringComparer.OrdinalIgnoreCase));
        if (unexpressed || property.Parameters.ContainsKey("PREF") && !expressed.Contains("PREF")) details.AddAdjusted(property.Name + ";TYPE");
    }

    private static string GetTypes(VCardProperty property) =>
        property.Parameters.TryGetValue("TYPE", out string? types) ? types : string.Empty;

    private static void AssessAddresses(IReadOnlyList<VCardProperty> properties, VCardProjectionDetails details) {
        List<KeyValuePair<VCardProperty, VCardAddressSlot>> assigned = AssignAddresses(properties);
        Dictionary<string, string> countryCodes = IndexByGroup(properties, "X-ABADR");
        bool hasSecondWorkAddress = assigned.Any(item => item.Key.Name == "ADR" && item.Value == VCardAddressSlot.Work);
        var addresses = new Dictionary<VCardAddressSlot, string>();
        var labels = new Dictionary<VCardAddressSlot, string>();
        foreach (KeyValuePair<VCardProperty, VCardAddressSlot> item in assigned) {
            VCardProperty property = item.Key;
            VCardAddressSlot slot = item.Value;
            AssessTypes(property, details, slot == VCardAddressSlot.Home ? "HOME" : slot == VCardAddressSlot.Other ? "OTHER" : "WORK");
            // The label is a property of its own or, since vCard 4.0, a parameter of the address.
            string? label = property.Name == "LABEL" ? property.Value : property.Parameters.TryGetValue("LABEL", out string? parameter) ? parameter : null;
            if (label != null) {
                label = Unescape(label);
                if (labels.TryGetValue(slot, out string? other) && other != label) details.AddLost("LABEL (more than one of a type)");
                labels[slot] = label;
            }
            if (property.Name != "ADR") continue;
            string content = GetContent("ADR", property);
            if (addresses.TryGetValue(slot, out string? replaced) && replaced != content) details.AddLost("ADR (more than one of a type)");
            addresses[slot] = content;
            // Outlook has a country code for one work address only, which is the second when there are two.
            if (slot != VCardAddressSlot.Work && (slot != VCardAddressSlot.Business || hasSecondWorkAddress) &&
                property.Group != null && countryCodes.ContainsKey(property.Group)) details.AddAdjusted("X-ABADR");
            string[] values = SplitEscaped(property.Value, ';');
            if (ValueAt(values, 1) != null || values.Skip(7).Any(value => !string.IsNullOrWhiteSpace(value))) {
                details.AddLost("ADR (extended address)");
            }
        }
    }

    private static void AssessUrls(IReadOnlyList<VCardProperty> properties, VCardProjectionDetails details) {
        string? home = null, work = null;
        foreach (VCardProperty property in properties.Where(property => property.Name == "URL")) {
            bool isHome = ContainsType(GetTypes(property), "HOME");
            string address = Unescape(property.Value);
            string? replaced = isHome ? home : work;
            if (replaced != null && replaced != address) details.AddLost("URL (more than one of a type)");
            if (isHome) home = address;
            else work = address;
            AssessTypes(property, details, isHome ? "HOME" : "WORK");
        }
    }

    /// <summary>
    /// Gives the vendor spelling of a contact field its usual name. Apple says what a date or a related person is in a
    /// label that shares the group of the property. A property that repeats what another one says goes to the second list,
    /// because its parameters can still say more.
    /// </summary>
    private static List<VCardProperty> NormalizeVendorProperties(List<VCardProperty> properties, out List<VCardProperty> repeated) {
        repeated = new List<VCardProperty>();
        var result = new List<VCardProperty>(properties.Count);
        var usedLabels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var known = new Dictionary<string, Lazy<string>>(StringComparer.Ordinal);
        foreach (VCardProperty property in properties) AddKnown(property.Name, property);
        Dictionary<string, string> labels = IndexByGroup(properties, "X-ABLABEL");
        foreach (VCardProperty property in properties) {
            string? name = property.Name switch {
                "X-MS-ANNIVERSARY" => "ANNIVERSARY",
                "X-MS-IMADDRESS" => "IMPP",
                "X-ABDATE" when GetAppleLabel(labels, property) == "ANNIVERSARY" => "ANNIVERSARY",
                "X-ABRELATEDNAMES" => GetAppleLabel(labels, property) switch {
                    "SPOUSE" => "X-MS-SPOUSE",
                    "CHILD" => "X-MS-CHILD",
                    "MANAGER" => "X-MS-MANAGER",
                    "ASSISTANT" => "X-MS-ASSISTANT",
                    _ => null
                },
                _ => null
            };
            // The first property of a field that holds one value is read. Another one is left out when it says the same.
            bool isRepeated = name != null && !RepeatableProjectedVCardProperties.Contains(name) && !AddKnown(name, property);
            if (name == null || isRepeated && known[name].Value != GetContent(name, property)) {
                result.Add(property);
                continue;
            }
            if (property.Name.StartsWith("X-AB", StringComparison.Ordinal)) usedLabels.Add(property.Group!);
            var renamed = new VCardProperty(name, property.Value, property.Group);
            // The type of these properties only says which entry Apple shows first.
            foreach (KeyValuePair<string, string> parameter in property.Parameters.Where(parameter =>
                         !parameter.Key.Equals("TYPE", StringComparison.OrdinalIgnoreCase))) renamed.Parameters.Add(parameter);
            (isRepeated ? repeated : result).Add(renamed);
        }
        result.RemoveAll(property => property.Name == "X-ABLABEL" && property.Group != null && usedLabels.Contains(property.Group));
        return result;

        bool AddKnown(string name, VCardProperty property) {
            if (known.ContainsKey(name)) return false;
            known.Add(name, new Lazy<string>(() => GetContent(name, property)));
            return true;
        }
    }

    // A built-in label looks like _$!<Spouse>!$_ and an own label is plain text.
    private static string? GetAppleLabel(Dictionary<string, string> labels, VCardProperty property) {
        string? label = property.Group != null && labels.TryGetValue(property.Group, out string? value) ? Unescape(value).Trim() : null;
        return label != null && label.StartsWith("_$!<", StringComparison.Ordinal) && label.EndsWith(">!$_", StringComparison.Ordinal) && label.Length > 8
            ? label.Substring(4, label.Length - 8).ToUpperInvariant()
            : label?.ToUpperInvariant();
    }

    /// <summary>Returns the first value of a property in every group, by the name of the group.</summary>
    private static Dictionary<string, string> IndexByGroup(IEnumerable<VCardProperty> properties, string name) {
        var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (VCardProperty property in properties) {
            if (property.Name == name && property.Group != null && !values.ContainsKey(property.Group)) values.Add(property.Group, property.Value);
        }
        return values;
    }
}
