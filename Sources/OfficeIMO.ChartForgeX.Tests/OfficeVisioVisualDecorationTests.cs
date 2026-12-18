using ChartForgeX.Topology;
using ChartForgeX.VisualArtifacts;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Tests
{
    public sealed partial class OfficeVisioVisualIntegrationTests {
        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        [InlineData(2)]
        public void VisioProjectionReportsWatermarksAcrossTypedEnvelopeAndJsonIngress(int ingress) {
            var artifact = TopologyChart.Create().AddAutoNode("service", "Service")
                .ToVisualArtifact().AddWatermarks(VisualWatermark.FromText("CONFIDENTIAL"));
            Func<OfficeVisioVisualOptions, OfficeVisioVisualConversionResult> project = ingress switch {
                0 => options => artifact.ToVisio(options),
                1 => options => artifact.ToInterchangeEnvelope().ToVisio(options),
                _ => options => VisualArtifactInterchangeEnvelope.FromUtf8Json(artifact.ToInterchangeUtf8Json()).ToVisio(options)
            };

            var result = project(new OfficeVisioVisualOptions());
            var warning = Assert.Single(result.Report.Diagnostics, item =>
                item.Code == OfficeDiagnosticCodes.WatermarkNotProjected);
            Assert.Equal(artifact.Id, warning.EntityId());
            Assert.Contains("SVG or PNG", warning.Message);
            var strict = new OfficeVisioVisualOptions();
            strict.LossPolicy = OfficeLossPolicy.Fail;
            var error = Assert.Throws<OfficeConversionException>(() => project(strict));
            Assert.Contains(error.Report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.WatermarkNotProjected);
        }
    }
}
