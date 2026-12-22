using OfficeIMO.Studio.Features.Workflows;

namespace OfficeIMO.Studio.Tests;

internal static class ConversionTestExtensions {
    /// <summary>Chooses what the added files become, as a person does: on the question for a PDF, or in the list.</summary>
    internal static void ConvertAllTo(this ConversionWorkbenchViewModel queue, string routeId) {
        if (queue.HasUnmatchedInputs) queue.UseInputRouteCommand.Execute(queue.MatchingInputRoutes.Single(choice => choice.Route.Id == routeId));
        foreach (ConversionJobViewModel job in queue.Jobs) {
            job.Route = job.Targets.Single(choice => choice.Route.Id == routeId);
            Assert.Equal(routeId, job.Route.Route.Id);
        }
    }
}
