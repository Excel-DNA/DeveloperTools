using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Xunit.Internal;
using Xunit.Sdk;
using Xunit.v3;

namespace ExcelDna.Testing
{
    [Newtonsoft.Json.JsonConverter(typeof(Remote.ExcelTestCaseConverter))]
    public class ExcelTestCase : XunitTestCase, ISelfExecutingXunitTestCase
    {
        [Obsolete("Called by the de-serializer; should only be called by deriving classes for de-serialization purposes")]
        public ExcelTestCase()
        {
        }

#pragma warning disable CS0618
        public ExcelTestCase(ExcelTestSettings testSettings,
            IXunitTestMethod testMethod,
            string testCaseDisplayName,
            string uniqueID,
            bool @explicit,
            Type[]? skipExceptions = null,
            string? skipReason = null,
            Type? skipType = null,
            string? skipUnless = null,
            string? skipWhen = null,
            Dictionary<string, HashSet<string>>? traits = null,
            object?[]? testMethodArguments = null,
            string? sourceFilePath = null,
            int? sourceLineNumber = null,
            int? timeout = null)
            : base(testMethod, testCaseDisplayName, uniqueID, @explicit, skipExceptions, skipReason,
               skipType, skipUnless, skipWhen, traits, testMethodArguments, sourceFilePath,
               sourceLineNumber, timeout)
        {
            this.testSettings = testSettings;
        }
#pragma warning restore CS0618

        public ExcelTestSettings Settings => testSettings;

        public async ValueTask<RunSummary> Run(ExplicitOption explicitOption, IMessageBus messageBus, object[] constructorArguments, ExceptionAggregator aggregator, CancellationTokenSource cancellationTokenSource, ParallelMode parallelMode, ExecutionScheduler scheduler, FixtureMappingManager methodFixtureMappings)
        {
            var tests = await aggregator.RunAsync(CreateTests, Array.Empty<IXunitTest>());
            return await new ExcelTestCaseRunner().Run(
                this,
                tests,
                messageBus,
                aggregator,
                cancellationTokenSource,
                parallelMode,
                scheduler,
                TestCaseDisplayName,
                SkipReason,
                explicitOption,
                constructorArguments,
                methodFixtureMappings
            );
        }

        protected override void Serialize(IXunitSerializationInfo info)
        {
            base.Serialize(info);
            info.AddValue(nameof(testSettings.OutOfProcess), testSettings.OutOfProcess);
            info.AddValue(nameof(testSettings.Workbook), testSettings.Workbook);
            info.AddValue(nameof(testSettings.AddIn), testSettings.AddIn);
        }

        protected override void Deserialize(IXunitSerializationInfo info)
        {
            base.Deserialize(info);
            testSettings = new ExcelTestSettings(
                info.GetValue<bool>(nameof(testSettings.OutOfProcess)),
                info.GetValue<string>(nameof(testSettings.Workbook)),
                info.GetValue<string>(nameof(testSettings.AddIn)));
        }

        public string SerializeToString()
        {
            var triple = new XunitSerializationTriple(nameof(ExcelTestCase), this, GetType());
            return XunitSerializationInfo.SerializeTriple(triple);
        }

        public static ExcelTestCase DeserializeFromString(string value)
        {
            var triple = XunitSerializationInfo.DeserializeTriple(value);
            return (ExcelTestCase)triple.Value;
        }

        private ExcelTestSettings testSettings;
    }
}
