using System.Collections.Generic;
using Xunit;
using Xunit.Sdk;
using Xunit.v3;
using System.Threading.Tasks;
using System.Reflection;
using System;
using Xunit.Internal;
using System.Linq;

namespace ExcelDna.Testing
{
    class ExcelFactDiscoverer : FactDiscoverer
    {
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
            ExcelFactAttribute factAttr = testMethod.Method.GetCustomAttribute<ExcelFactAttribute>();
            ExcelTestSettingsAttribute settingsAttr = testMethod.Method.DeclaringType.GetCustomAttribute<ExcelTestSettingsAttribute>();

            ExcelTestSettings result = new ExcelTestSettings(false, null, null);

            if (factAttr != null && IsPropertySet<ExcelFactAttribute>(testMethod.Method, "OutOfProcess"))
                result.OutOfProcess = factAttr.OutOfProcess;
            else if (settingsAttr != null && IsPropertySet<ExcelTestSettingsAttribute>(testMethod.Method.DeclaringType, "OutOfProcess"))
                result.OutOfProcess = settingsAttr.OutOfProcess;

            if (factAttr != null && IsPropertySet<ExcelFactAttribute>(testMethod.Method, "Workbook"))
                result.Workbook = factAttr.Workbook;
            else if (settingsAttr != null && IsPropertySet<ExcelTestSettingsAttribute>(testMethod.Method.DeclaringType, "Workbook"))
                result.Workbook = settingsAttr.Workbook;

            if (factAttr != null && IsPropertySet<ExcelFactAttribute>(testMethod.Method, "AddIn"))
                result.AddIn = factAttr.AddIn;
            else if (settingsAttr != null && IsPropertySet<ExcelTestSettingsAttribute>(testMethod.Method.DeclaringType, "AddIn"))
                result.AddIn = settingsAttr.AddIn;

            return result;
        }

        private static bool IsPropertySet<TAttr>(MemberInfo member, string propertyName) where TAttr : Attribute
        {
            return member.GetCustomAttributesData()
                     .Where(d => d.AttributeType == typeof(TAttr))
                     .SelectMany(d => d.NamedArguments)
                     .Any(a => a.MemberName == propertyName);
        }
    }
}
