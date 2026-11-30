using System.Threading.Tasks;
using Xunit.v3;

namespace ExcelDna.Testing
{
    internal class ExcelTestCaseRunner : XunitTestCaseRunner
    {
        public ExcelTestCaseRunner()
        {
        }

        protected override ValueTask<RunSummary> RunTest(XunitTestCaseRunnerContext ctxt, IXunitTest test) =>
        runner.Run(
            test,
            ctxt.MessageBus,
            ctxt.ConstructorArguments,
            ctxt.ExplicitOption,
            ctxt.Aggregator.Clone(),
            ctxt.CancellationTokenSource,
            ctxt.ParallelMode,
            ctxt.Scheduler,
            ctxt.BeforeAfterTestAttributes,
            ctxt.CaseFixtureMappings
        );

        private ExcelTestRunner runner = new();
    }
}