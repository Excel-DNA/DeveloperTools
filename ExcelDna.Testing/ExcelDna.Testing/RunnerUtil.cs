using System.Collections.Generic;
using System.IO;
using System.Linq;
using Xunit.v3;

namespace ExcelDna.Testing
{
    internal class RunnerUtil
    {
        public static string TestAssemblyDirectory(IXunitTestAssembly testAssembly, IEnumerable<IXunitTestCase> testCases)
        {
            string result = Path.GetDirectoryName(testAssembly.AssemblyPath);
            if (string.IsNullOrEmpty(result))
            {
                ExcelTestCase test = testCases?.FirstOrDefault() as ExcelTestCase;
                result = Path.GetDirectoryName(test.TestMethod.TestClass.Class.Assembly.Location);
                if (result == null)
                    result = "";
            }

            return result;
        }
    }
}
