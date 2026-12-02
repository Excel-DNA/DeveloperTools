using System.Collections.Generic;
using System.IO;
using System.Linq;
using Xunit.Sdk;

namespace ExcelDna.Testing
{
    internal class RunnerUtil
    {
        public static string TestAssemblyDirectory(ITestAssembly testAssembly, IEnumerable<ExcelTestCase> testCases)
        {
            string result = Path.GetDirectoryName(testAssembly.AssemblyPath);
            if (string.IsNullOrEmpty(result))
            {
                ExcelTestCase test = testCases?.FirstOrDefault();
                result = Path.GetDirectoryName(test.TestMethod.TestClass.Class.Assembly.Location);
                if (result == null)
                    result = "";
            }

            return result;
        }
    }
}
