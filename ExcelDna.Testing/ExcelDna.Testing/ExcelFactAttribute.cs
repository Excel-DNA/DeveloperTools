using System;
using ExcelDna.Testing;
using Xunit.v3;

namespace Xunit
{
    [AttributeUsage(AttributeTargets.Method, AllowMultiple = false)]
    [XunitTestCaseDiscoverer(typeof(ExcelFactDiscoverer))]
    public class ExcelFactAttribute : FactAttribute, ITestSettings
    {
        /// <inheritdoc />
        public bool OutOfProcess { get; set; }

        /// <inheritdoc />
        public string Workbook { get; set; }

        /// <inheritdoc />
        public string AddIn { get; set; }
    }
}
