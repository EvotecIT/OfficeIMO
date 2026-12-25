using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

/// <summary>Page numbers as the CLI and MCP adapters take them.</summary>
internal sealed class PdfPageNumberSettings {
    internal string Text { get; init; } = "{n}";
    internal int Start { get; init; } = 1;
    internal string Position { get; init; } = "bottom-center";
    internal double FontSize { get; init; } = 10;

    internal PdfPageNumberOptions ToOptions(OfficePageSelector? pages) {
        if (Text.Length > PdfEditText.MaximumLength) throw new AgentUsageException("The wording of page numbers can have at most 200 characters.");
        if (!double.IsFinite(FontSize) || FontSize is < 6 or > 36) throw new AgentUsageException("The page number size must be from 6 through 36 points.");
        (bool top, OfficeAlignment alignment) = Position.ToLowerInvariant() switch {
            "top-left" => (true, OfficeAlignment.Left),
            "top-center" => (true, OfficeAlignment.Center),
            "top-right" => (true, OfficeAlignment.Right),
            "bottom-left" => (false, OfficeAlignment.Left),
            "bottom-center" => (false, OfficeAlignment.Center),
            "bottom-right" => (false, OfficeAlignment.Right),
            _ => throw new AgentUsageException("position must be top-left, top-center, top-right, bottom-left, bottom-center or bottom-right.")
        };
        return new PdfPageNumberOptions {
            Text = Text, StartNumber = Start, TargetPages = pages, AtTop = top, Alignment = alignment, FontSize = OfficeLength.Points(FontSize)
        };
    }
}

/// <summary>A text watermark as the CLI and MCP adapters take it. Size and opacity are percentages.</summary>
internal sealed class PdfWatermarkSettings {
    internal string Text { get; init; } = string.Empty;
    internal double Size { get; init; } = 65;
    internal double Opacity { get; init; } = 25;
    internal string Direction { get; init; } = "diagonal";
    internal string Color { get; init; } = "gray";
    internal bool BehindContent { get; init; }

    internal PdfWatermarkOptions ToOptions(OfficePageSelector? pages) {
        if (string.IsNullOrWhiteSpace(Text) || Text.Length > PdfEditText.MaximumLength) throw new AgentUsageException("A watermark needs 1 through 200 characters of text.");
        if (!double.IsFinite(Size) || Size is < 10 or > 100) throw new AgentUsageException("size must be from 10 through 100 percent of the page.");
        if (!double.IsFinite(Opacity) || Opacity is < 1 or > 100) throw new AgentUsageException("opacity must be from 1 through 100 percent.");
        return new PdfWatermarkOptions {
            Text = Text, TargetPages = pages, PageShare = Size / 100D, Opacity = Opacity / 100D, BehindContent = BehindContent,
            Rotation = Direction.ToLowerInvariant() switch {
                "diagonal" => -45D,
                "level" => 0D,
                _ => throw new AgentUsageException("direction must be diagonal or level.")
            },
            Color = Color.ToLowerInvariant() switch {
                "gray" => OfficeColor.FromRgb(90, 98, 110),
                "red" => OfficeColor.FromRgb(200, 30, 30),
                "blue" => OfficeColor.FromRgb(30, 80, 190),
                _ => throw new AgentUsageException("color must be gray, red or blue.")
            }
        };
    }
}

/// <summary>Distances to crop from the displayed page edges, in points.</summary>
internal sealed class PdfCropSettings {
    internal double Margin { get; init; }
    internal double? Left { get; init; }
    internal double? Top { get; init; }
    internal double? Right { get; init; }
    internal double? Bottom { get; init; }

    internal PdfPageAttributeEdit ToEdit(OfficePageSelector? pages) {
        double left = Left ?? Margin, top = Top ?? Margin, right = Right ?? Margin, bottom = Bottom ?? Margin;
        double[] margins = [left, top, right, bottom];
        if (margins.Any(value => !double.IsFinite(value) || value < 0) || margins.All(value => value == 0))
            throw new AgentUsageException("Give at least one crop margin above 0 points, and none below 0.");
        return PdfPageAttributeEdit.CropMargins(left, bottom, right, top, pages);
    }
}

/// <summary>Password protection. Holds the names of environment variables, never passwords.</summary>
internal sealed class PdfProtectionSettings {
    internal string? OpenPasswordEnvironmentVariable { get; init; }
    internal string? PermissionsPasswordEnvironmentVariable { get; init; }
    internal IReadOnlyList<string> Deny { get; init; } = [];

    internal PdfStandardEncryptionOptions ToOptions(Func<string?, string, string?> readPassword) {
        PdfStandardPermissions allowed = PdfStandardPermissions.All;
        foreach (string item in Deny) {
            allowed &= ~(item.Trim().ToLowerInvariant() switch {
                "printing" => PdfStandardPermissions.Print | PdfStandardPermissions.HighQualityPrint,
                // Screen readers keep their access: PDF 2.0 deprecates taking it away.
                "copying" => PdfStandardPermissions.CopyContents,
                "changes" => PdfStandardPermissions.ModifyContents | PdfStandardPermissions.ModifyAnnotations |
                    PdfStandardPermissions.FillForms | PdfStandardPermissions.AssembleDocument,
                _ => throw new AgentUsageException("deny accepts printing, copying and changes.")
            });
        }
        if (OpenPasswordEnvironmentVariable is null && PermissionsPasswordEnvironmentVariable is null)
            throw new AgentUsageException("Protection needs an environment variable with the password to open the PDF, or one with the password that guards its restrictions.");
        if (allowed != PdfStandardPermissions.All && PermissionsPasswordEnvironmentVariable is null)
            throw new AgentUsageException("Restrictions need a permissions password of their own; without one, everybody who can open the PDF can lift them.");
        if (OpenPasswordEnvironmentVariable is null && allowed == PdfStandardPermissions.All)
            throw new AgentUsageException("Without a password to open the PDF, choose what to deny: printing, copying or changes.");
        string? open = readPassword(OpenPasswordEnvironmentVariable, "openPasswordEnvironmentVariable");
        string? permissions = readPassword(PermissionsPasswordEnvironmentVariable, "permissionsPasswordEnvironmentVariable");
        try {
            if (open is null) return PdfStandardEncryptionOptions.ForPermissions(permissions!, allowed);
            var options = new PdfStandardEncryptionOptions(open) { OwnerPassword = permissions, AllowedPermissions = allowed };
            if (permissions is not null && !options.HasDistinctOwnerPassword)
                throw new AgentUsageException("The two passwords must differ; otherwise everybody who can open the PDF can lift its restrictions.");
            return options;
        } catch (ArgumentException exception) {
            // The engine's message can describe the password, so it isn't repeated.
            throw new AgentUsageException("One of the passwords can't be used for PDF protection.", exception);
        }
    }
}

/// <summary>A certificate signature. The certificate's password comes from an environment variable.</summary>
internal sealed class PdfSigningSettings {
    internal string Certificate { get; init; } = string.Empty;
    internal string? CertificatePasswordEnvironmentVariable { get; init; }
    internal string? Reason { get; init; }
    internal string? Location { get; init; }

    internal void Validate() {
        if (Reason is { Length: > PdfEditText.MaximumLength } || Location is { Length: > PdfEditText.MaximumLength })
            throw new AgentUsageException("The reason and location of a signature can have at most 200 characters.");
    }
}

internal static class PdfEditText {
    internal const int MaximumLength = 200;
}
