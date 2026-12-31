using System.Reflection;
using Xunit.Abstractions;
using Xunit.Sdk;

namespace OfficeIMO.TestSupport;

/// <summary>
/// Runs tests the way xUnit does, with <see cref="TestRunFolder"/> as the temporary folder. Directory.Build.targets
/// selects it for every test project. The folder is deleted before xUnit reports the end of the run, because the
/// test host is stopped right after that report.
/// </summary>
public sealed class TestRunFramework : XunitTestFramework {
    /// <summary>Creates the framework before any test class is loaded.</summary>
    public TestRunFramework(IMessageSink messageSink) : base(messageSink) => TestRunFolder.Use();

    /// <inheritdoc />
    protected override ITestFrameworkExecutor CreateExecutor(AssemblyName assemblyName) =>
        new Executor(assemblyName, SourceInformationProvider, DiagnosticMessageSink);

    private sealed class Executor : XunitTestFrameworkExecutor {
        internal Executor(AssemblyName assemblyName, ISourceInformationProvider sources, IMessageSink messages)
            : base(assemblyName, sources, messages) { }

        protected override async void RunTestCases(IEnumerable<IXunitTestCase> testCases, IMessageSink executionMessageSink,
            ITestFrameworkExecutionOptions executionOptions) {
            using var runner = new Runner(TestAssembly, testCases, DiagnosticMessageSink, executionMessageSink, executionOptions);
            await runner.RunAsync();
        }
    }

    private sealed class Runner : XunitTestAssemblyRunner {
        internal Runner(ITestAssembly assembly, IEnumerable<IXunitTestCase> testCases, IMessageSink diagnosticMessageSink,
            IMessageSink executionMessageSink, ITestFrameworkExecutionOptions executionOptions)
            : base(assembly, testCases, diagnosticMessageSink, executionMessageSink, executionOptions) { }

        protected override Task AfterTestAssemblyStartingAsync() {
            TestRunFolder.Use();
            return base.AfterTestAssemblyStartingAsync();
        }

        protected override async Task BeforeTestAssemblyFinishedAsync() {
            await base.BeforeTestAssemblyFinishedAsync();
            TestRunFolder.Clean();
        }
    }
}
