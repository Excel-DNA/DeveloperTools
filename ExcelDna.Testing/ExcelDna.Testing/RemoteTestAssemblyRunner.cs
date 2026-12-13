using ExcelDna.Integration;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Xunit.Sdk;
using Xunit.v3;

namespace ExcelDna.Testing
{
    public sealed class RemoteTestAssemblyRunner
    {
        private readonly RealTestAssemblyRunner runner;

        public RemoteTestAssemblyRunner()
        {
            ExcelDna.Integration.ExcelAsyncUtil.QueueAsMacro(delegate
            {
                ExcelDna.Testing.Util.Application = (Microsoft.Office.Interop.Excel.Application)ExcelDnaUtil.Application;
            });
            runner = new RealTestAssemblyRunner();
        }

        public async Task<SerializableRunSummary> RunAsync(IXunitTestAssembly testAssembly, IReadOnlyCollection<IXunitTestCase> testCases, IMessageSink executionMessageSink, ITestFrameworkExecutionOptions executionOptions, CancellationToken cancellationToken, IMessageBus messageBus)
        {
            Util.TestAssemblyDirectory = RunnerUtil.TestAssemblyDirectory(testAssembly, testCases);

            var result = await runner.Run(testAssembly, testCases, executionMessageSink, executionOptions, cancellationToken, messageBus);
            return new SerializableRunSummary
            {
                Total = result.Total,
                Failed = result.Failed,
                Skipped = result.Skipped,
                Time = result.Time,
            };
        }

        private class RealTestAssemblyRunner : XunitTestAssemblyRunnerBase<ExcelTestAssemblyRunnerContext, IXunitTestAssembly, IXunitTestCollection, IXunitTestCase>
        {
            public async ValueTask<RunSummary> Run(IXunitTestAssembly testAssembly, IReadOnlyCollection<IXunitTestCase> testCases, IMessageSink executionMessageSink, ITestFrameworkExecutionOptions executionOptions, CancellationToken cancellationToken, IMessageBus messageBus)
            {
                await using var ctxt = new ExcelTestAssemblyRunnerContext(testAssembly, testCases, executionMessageSink, executionOptions, cancellationToken, messageBus);
                await ctxt.InitializeAsync();
                return await Run(ctxt);
            }

            protected override async ValueTask<RunSummary> RunTestCollections(ExcelTestAssemblyRunnerContext ctxt, Exception? exception)
            {
                IEnumerable<ExcelTestCase> testCases = ctxt.TestCases.Cast<ExcelTestCase>().Select(tc => ExcelTestCase.DeserializeFromString(tc.SerializeToString()));
                return await base.RunTestCollections(ctxt, exception);
            }
        }
    }
}
