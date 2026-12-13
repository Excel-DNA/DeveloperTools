using System.Collections.Generic;
using System.Threading;
using Xunit.Sdk;
using Xunit.v3;

namespace ExcelDna.Testing
{
    internal class ExcelTestAssemblyRunnerContext : XunitTestAssemblyRunnerBaseContext<IXunitTestAssembly, IXunitTestCollection, IXunitTestCase>
    {
        private readonly IMessageBus messageBus;

        public ExcelTestAssemblyRunnerContext(IXunitTestAssembly testAssembly, IReadOnlyCollection<IXunitTestCase> testCases, IMessageSink executionMessageSink, ITestFrameworkExecutionOptions executionOptions, CancellationToken cancellationToken, IMessageBus messageBus) : base(testAssembly, testCases, executionMessageSink, executionOptions, cancellationToken)
        {
            this.messageBus = messageBus;
        }

        protected override IMessageBus CreateMessageBus()
        {
            if (messageBus != null)
                return messageBus;
            else
                return base.CreateMessageBus();
        }

        public void UpdateTestCases(IReadOnlyCollection<IXunitTestCase> newtTestCases)
        {
            TestCases = newtTestCases;
        }
    }
}
