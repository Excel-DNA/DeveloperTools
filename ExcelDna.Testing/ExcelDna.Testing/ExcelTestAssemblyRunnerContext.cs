using System.Collections.Generic;
using System.Threading;
using Xunit.Sdk;
using Xunit.v3;

namespace ExcelDna.Testing
{
    internal class ExcelTestAssemblyRunnerContext : XunitTestAssemblyRunnerBaseContext<IXunitTestAssembly, IXunitTestCollection, IXunitTestCase>
    {
        public ExcelTestAssemblyRunnerContext(IXunitTestAssembly testAssembly, IReadOnlyCollection<IXunitTestCase> testCases, IMessageSink executionMessageSink, ITestFrameworkExecutionOptions executionOptions, CancellationToken cancellationToken) : base(testAssembly, testCases, executionMessageSink, executionOptions, cancellationToken)
        {
        }

        public void UpdateTestCases(IReadOnlyCollection<IXunitTestCase> newtTestCases)
        {
            TestCases = newtTestCases;
        }
    }
}
