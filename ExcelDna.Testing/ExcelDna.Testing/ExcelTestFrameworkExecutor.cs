using System.Collections.Generic;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using Xunit.Sdk;
using Xunit.v3;

namespace ExcelDna.Testing
{
    internal class ExcelTestFrameworkExecutor : XunitTestFrameworkExecutor
    {
        public ExcelTestFrameworkExecutor(IXunitTestAssembly testAssembly)
            : base(testAssembly)
        {
        }

#pragma warning disable VSTHRD100
        public override async ValueTask RunTestCases(IReadOnlyCollection<IXunitTestCase> testCases,
        IMessageSink executionMessageSink,
        ITestFrameworkExecutionOptions executionOptions,
        CancellationToken cancellationToken) =>
            await assemblyRunner.Run(TestAssembly, testCases, executionMessageSink, executionOptions, cancellationToken, null);
#pragma warning restore VSTHRD100

        private ExcelTestAssemblyRunner assemblyRunner = new();
    }
}
