using System;
using System.Collections.Generic;
using System.IO;

namespace OfficeIMO.Examples.Word {
    /// <summary>
    /// Prepares the proof gallery folder for a run. Files the gallery generates are overwritten by the scenarios, and
    /// anything else in the folder, such as edited documents or review notes, is left alone. The only files removed are
    /// reports earlier versions of the gallery generated and this one no longer writes, because the index and manifest
    /// list every file in a scenario folder and would otherwise describe results from an earlier run.
    /// </summary>
    internal static class MarketReadinessGalleryFolder {
        internal static readonly IReadOnlyList<string> RetiredReportFileNames = new[] { "openxml-validation.md" };

        internal static void Prepare(string galleryPath, IEnumerable<string> scenarioDirectoryNames) {
            if (galleryPath == null) throw new ArgumentNullException(nameof(galleryPath));
            if (scenarioDirectoryNames == null) throw new ArgumentNullException(nameof(scenarioDirectoryNames));

            Directory.CreateDirectory(galleryPath);
            foreach (string scenarioDirectoryName in scenarioDirectoryNames) {
                string scenarioPath = Path.Combine(galleryPath, scenarioDirectoryName);
                foreach (string fileName in RetiredReportFileNames) {
                    string reportPath = Path.Combine(scenarioPath, fileName);
                    if (File.Exists(reportPath)) File.Delete(reportPath);
                }
            }
        }
    }
}
