using System.Collections.Generic;
using Xunit;
using Xunit.Sdk;
using Xunit.v3;
using System.Threading.Tasks;
using System.Reflection;

namespace ExcelDna.Testing
{
    class ExcelFactDiscoverer : FactDiscoverer
    {
        public ExcelFactDiscoverer(IMessageSink diagnosticMessageSink)
        {
        }

        public override ValueTask<IReadOnlyCollection<IXunitTestCase>> Discover(ITestFrameworkDiscoveryOptions discoveryOptions, IXunitTestMethod testMethod, IFactAttribute factAttribute)
        {
            var results = new List<IXunitTestCase>();
            results.Add(new ExcelTestCase(GetSettings(testMethod), discoveryOptions.MethodDisplayOrDefault(), testMethod, null));
            return new(results);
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
