using System;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows;

internal static class ProjectOutputVerification {
    // Only use for bytes just written by OfficeIMO. External inputs keep all untrusted limits.
    internal static ProjectLoadOptions CreateLoadOptions(ProjectFileFormat format, long maximumBytes) {
        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.MaxInputBytes = Math.Min(maximumBytes, int.MaxValue);
        limits.MaxXmlCharacters = limits.MaxInputBytes;
        if (format == ProjectFileFormat.Xml) {
            // One MPX task can expand into many XML entities, including one per custom field.
            var xml = new ProjectLoadOptions();
            limits.MaxEntities = xml.MaxEntities;
            limits.MaxElements = xml.MaxElements;
            limits.MaxAttributes = xml.MaxAttributes;
        }
        return limits;
    }
}
