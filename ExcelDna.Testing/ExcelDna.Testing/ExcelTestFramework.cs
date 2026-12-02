using System.Reflection;
using Xunit.Sdk;
using ExcelDna.Testing;
using Xunit.v3;

namespace Xunit
{
    internal class ExcelTestFramework : XunitTestFramework
    {
        protected override ITestFrameworkExecutor CreateExecutor(Assembly assembly)
        {
            return new ExcelTestFrameworkExecutor(new XunitTestAssembly(assembly, configFilePath: null));
        }
    }
}
