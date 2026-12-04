using System;
using System.Collections.Generic;
using System.IO;

namespace OfficeIMO.Examples.Word {
    /// <summary>
    /// Keeps the proof gallery folder in step with what the gallery writes. Scenarios overwrite the files they generate,
    /// and anything else in the folder, such as edited documents or review notes, is left alone. The only files removed
    /// are reports that earlier versions of the gallery generated and this one no longer writes, because the index and
    /// manifest list every file in a scenario folder and would otherwise describe results from an earlier run.
    /// </summary>
    internal static class MarketReadinessGalleryFolder {
        internal static readonly IReadOnlyList<string> RetiredReportFileNames = new[] { "openxml-validation.md" };

        /// <summary>
        /// Removes retired reports. Call it after every scenario has been generated, so a run that fails part-way
        /// leaves the previous gallery as it was.
        /// </summary>
        internal static void RemoveRetiredReports(string galleryPath, IEnumerable<string> scenarioDirectoryNames) {
            if (galleryPath == null) throw new ArgumentNullException(nameof(galleryPath));
            if (scenarioDirectoryNames == null) throw new ArgumentNullException(nameof(scenarioDirectoryNames));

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
