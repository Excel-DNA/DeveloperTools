using System.Collections.Generic;
using Xunit;
using Xunit.Sdk;
using Xunit.v3;
using System.Threading.Tasks;
using System.Reflection;
using System;
using Xunit.Internal;

namespace ExcelDna.Testing
{
    class ExcelFactDiscoverer : FactDiscoverer
    {
        public ExcelFactDiscoverer(IMessageSink diagnosticMessageSink)
        {
        }

        public override ValueTask<IReadOnlyCollection<IXunitTestCase>> Discover(ITestFrameworkDiscoveryOptions discoveryOptions, IXunitTestMethod testMethod, IFactAttribute factAttribute)
        {
            var details = TestIntrospectionHelper.GetTestCaseDetails(discoveryOptions, testMethod, factAttribute);
            IXunitTestCase testCase = new ExcelTestCase(GetSettings(testMethod),
                details.ResolvedTestMethod,
                details.TestCaseDisplayName,
                details.UniqueID,
                details.Explicit,
                details.SkipExceptions,
                details.SkipReason,
                details.SkipType,
                details.SkipUnless,
                details.SkipWhen,
                testMethod.Traits.ToReadWrite(StringComparer.OrdinalIgnoreCase),
                sourceFilePath: details.SourceFilePath,
                sourceLineNumber: details.SourceLineNumber,
                timeout: details.Timeout);

            return new(new IXunitTestCase[] { testCase });
        }

        private static ExcelTestSettings GetSettings(IXunitTestMethod testMethod)
        {
            {
                ExcelFactAttribute attr = testMethod.Method.GetCustomAttribute<ExcelFactAttribute>();
                if (attr != null)
                    return new ExcelTestSettings(attr.OutOfProcess, attr.Workbook, attr.AddIn);
            }
            {
                ExcelTestSettingsAttribute attr = testMethod.Method.GetCustomAttribute<ExcelTestSettingsAttribute>();
                if (attr != null)
                    return new ExcelTestSettings(attr.OutOfProcess, attr.Workbook, attr.AddIn);
            }

            return new ExcelTestSettings(false, null, null);
        }
    }
}
