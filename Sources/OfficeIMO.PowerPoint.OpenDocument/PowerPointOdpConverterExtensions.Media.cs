using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private static readonly (string Extension, string ContentType)[] OdpMediaTypes = {
        (".mp4", "video/mp4"), (".m4v", "video/x-m4v"), (".mov", "video/quicktime"), (".wmv", "video/x-ms-wmv"), (".avi", "video/x-msvideo"), (".mpg", "video/mpeg"),
        (".mpeg", "video/mpg"), (".ogv", "video/ogg"), (".webm", "video/webm"), (".mp3", "audio/mpeg"), (".m4a", "audio/mp4"), (".wav", "audio/wav"), (".wma", "audio/x-ms-wma"),
        (".ogg", "audio/ogg"), (".mid", "audio/midi"), (".aiff", "audio/aiff"), (".wav", "audio/x-wav"), (".mp3", "audio/mp3"), (".flac", "audio/flac")
    };

    /// <summary>Writes a sound or video with its picture, or returns null when its data cannot be read.</summary>
    private static OdpShape? AddOdpMedia(OdpDocument document, PowerPointMedia source, OdpSlide target, OfficeRect bounds, bool includePicture, out bool exactPlayback, out bool lostPicture) {
        lostPicture = false;
        PowerPointMediaPlaybackOptions playback = source.GetPlaybackOptions();
        // PowerPoint inserts sounds and videos at 80 %, which is also what reading them back gives.
        exactPlayback = (playback.Mute || playback.VolumePercent == 80) && playback.ShowWhenStopped && !playback.FullScreen && playback.TrimStartMilliseconds is null or 0 && playback.TrimEndMilliseconds is null or 0 &&
            playback.FadeInMilliseconds is null or 0 && playback.FadeOutMilliseconds is null or 0;
        string href, type = source.MediaContentType ?? (source.Kind == PowerPointMediaKind.Audio ? "audio/mpeg" : "video/mp4");
        try {
            if (source.SourceKind == PowerPointMediaSourceKind.Embedded) {
                byte[] bytes = source.ToBytes();
                string extension = OdpMediaTypes.FirstOrDefault(entry => entry.ContentType == type).Extension ?? ".bin";
                href = "Media/" + OdfImageChecks.Hash(bytes).Substring(0, 24) + extension;
                if (!document.Package.ContainsEntry(href)) document.Package.AddOrReplaceEntry(href, bytes, type);
            } else if (source.LinkUri is { } link) {
                href = link.ToString();
                type = TypeOfOdpMedia(href) ?? type;
            } else return null;
        } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or InvalidDataException or IOException) { return null; }
        // The frame starts as a text box, which the sound or video replaces.
        OdpTextBox frame = target.AddTextBox(bounds, null, source.Name);
        frame.Element.Elements().Remove();
        frame.Element.Add(new XElement(OdfNamespaces.Draw + "plugin", new XAttribute(OdfNamespaces.XLink + "href", href), new XAttribute(OdfNamespaces.XLink + "type", "simple"),
            new XAttribute(OdfNamespaces.XLink + "show", "embed"), new XAttribute(OdfNamespaces.XLink + "actuate", "onLoad"), new XAttribute(OdfNamespaces.Draw + "mime-type", type),
            new[] { (Name: "Loop", Value: playback.Loop), (Name: "Mute", Value: playback.Mute) }.Where(static item => item.Value).Select(static item =>
                new XElement(OdfNamespaces.Draw + "param", new XAttribute(OdfNamespaces.Draw + "name", item.Name), new XAttribute(OdfNamespaces.Draw + "value", "true")))));
        if (source.XmlElement.Child(Presentation, "blipFill").Child(Drawing, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed") is not { Length: > 0 }) return frame;
        lostPicture = true;
        if (!includePicture) return frame;
        try {
            PowerPointImage picture = source.PosterImage;
            byte[] bytes = picture.ToBytes();
            if (document.ImageChecks.TryResolveFileName(bytes, FileNameForContentType(picture.ContentType), out string name)) {
                frame.Element.Add(new XElement(OdfNamespaces.Draw + "image", new XAttribute(OdfNamespaces.XLink + "href", OdfImageStore.Add(document, bytes, name)),
                    new XAttribute(OdfNamespaces.XLink + "type", "simple"), new XAttribute(OdfNamespaces.XLink + "show", "embed"), new XAttribute(OdfNamespaces.XLink + "actuate", "onLoad")));
                lostPicture = false;
            }
        } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or ArgumentException) { }
        return frame;
    }

    /// <summary>Adds the sound or video of a frame, or returns null when the slide cannot hold it.</summary>
    private static PowerPointMedia? AddPowerPointMedia(OdpDocument source, XElement frame, PowerPointSlide target, OfficeRect bounds, bool includePicture, out bool lostPicture, out bool lostVolume) {
        lostPicture = lostVolume = false;
        if (frame.Element(OdfNamespaces.Draw + "plugin") is not { } plugin || (string?)plugin.Attribute(OdfNamespaces.XLink + "href") is not { Length: > 0 } href) return null;
        string? type = (string?)plugin.Attribute(OdfNamespaces.Draw + "mime-type");
        // Some programs name every sound and video alike.
        if (type == null || !type.StartsWith("audio/", StringComparison.Ordinal) && !type.StartsWith("video/", StringComparison.Ordinal)) type = TypeOfOdpMedia(href);
        if (type == null) return null;
        bool audio = type.StartsWith("audio/", StringComparison.Ordinal);
        PowerPointMedia result;
        try {
            string path = OdfPackagePath.NormalizeHref(href);
            if (!source.Package.ContainsEntry(path)) {
                if (!Uri.TryCreate(href, UriKind.Absolute, out Uri? link)) return null;
                result = audio ? target.AddLinkedAudio(link, bounds.Left, bounds.Top, bounds.Width, bounds.Height) : target.AddLinkedVideo(link, bounds.Left, bounds.Top, bounds.Width, bounds.Height);
            } else {
                string extension = Path.GetExtension(path) is { Length: > 1 } own ? own : OdpMediaTypes.FirstOrDefault(entry => entry.ContentType == type).Extension ?? (audio ? ".mp3" : ".mp4");
                using var media = new MemoryStream(source.GetPackageEntryBytes(path), writable: false);
                result = audio ? target.AddAudio(media, type, extension, bounds.Left, bounds.Top, bounds.Width, bounds.Height)
                    : target.AddVideo(media, type, extension, bounds.Left, bounds.Top, bounds.Width, bounds.Height);
            }
        } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or ArgumentException or InvalidDataException or OfficeLimitExceededException) { return null; }

        // The sound or video stays when PowerPoint cannot show its picture.
        if ((string?)frame.Element(OdfNamespaces.Draw + "image")?.Attribute(OdfNamespaces.XLink + "href") is { Length: > 0 } reference) {
            string picture = OdfPackagePath.NormalizeHref(reference);
            if (!includePicture) lostPicture = true;
            else try {
                byte[] image = source.GetPackageEntryBytes(picture);
                if (OfficeImageReader.TryIdentifyByContent(image, picture, out _)) result.ReplacePosterImage(image);
                else lostPicture = true;
            } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or ArgumentException or InvalidDataException or OfficeLimitExceededException) { lostPicture = true; }
        }
        lostVolume = plugin.Elements(OdfNamespaces.Draw + "param").Any(static item =>
            string.Equals((string?)item.Attribute(OdfNamespaces.Draw + "name"), "VolumeDB", StringComparison.OrdinalIgnoreCase) && (string?)item.Attribute(OdfNamespaces.Draw + "value") is not (null or "" or "0"));
        bool loop = IsOn("loop"), mute = IsOn("mute");
        return loop || mute ? result.SetPlaybackOptions(new PowerPointMediaPlaybackOptions { Loop = loop, Mute = mute }) : result;

        bool IsOn(string name) => plugin.Elements(OdfNamespaces.Draw + "param").Any(item =>
            string.Equals((string?)item.Attribute(OdfNamespaces.Draw + "name"), name, StringComparison.OrdinalIgnoreCase) &&
            string.Equals((string?)item.Attribute(OdfNamespaces.Draw + "value"), "true", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Converts a presentation for pages and pictures, which play no animations, sounds or videos.</summary>
    internal static OdfConversionResult<PowerPointDocument> ConvertToStaticPowerPointWithEvidence(this OdpDocument source, OdpPowerPointExportOptions? options) {
        OdpPowerPointExportOptions reporting = OdpPowerPointExportOptions.CreateEffective(options);
        OfficeLossPolicy policy = reporting.LossPolicy;
        // The policy sees everything that is left out, not only what the first step finds.
        reporting.LossPolicy = OfficeLossPolicy.Report;
        OdfConversionResult<PowerPointDocument> result = source.ConvertToPowerPointWithEvidence(reporting);
        int animations = Converted("animations"), media = Converted("media");
        AddUnsupported(result.Report, "source-presentation-animations", animations, "Animations do not play in the output. Shapes look as they do without them.");
        AddUnsupported(result.Report, "source-embedded-media", media, "Sounds and videos do not play in the output. Their picture is shown.");
        return result.ApplyPolicy(policy);

        int Converted(string feature) => result.Report.Mappings.Where(mapping => mapping.Feature == feature && mapping.Status == OdfConversionMappingStatus.Converted).Sum(static mapping => mapping.Count);
    }

    private static string? TypeOfOdpMedia(string href) {
        int end = href.IndexOfAny(new[] { '?', '#' });
        string path = end < 0 ? href : href.Substring(0, end);
        // Path.GetExtension refuses some characters of an address on .NET Framework.
        int dot = path.LastIndexOf('.');
        string extension = dot < 0 ? string.Empty : path.Substring(dot).ToLowerInvariant();
        return OdpMediaTypes.FirstOrDefault(entry => entry.Extension == extension).ContentType;
    }
}
