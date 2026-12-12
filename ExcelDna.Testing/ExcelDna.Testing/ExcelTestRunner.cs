using ExcelDna.Integration;
using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using Xunit.Sdk;
using Xunit.v3;

namespace ExcelDna.Testing
{
    internal class ExcelTestRunner : XunitTestRunner
    {
        public ExcelTestRunner()
        {
        }

        protected override async ValueTask<TimeSpan> InvokeTest(XunitTestRunnerContext ctxt, object? testClassInstance)
        {
            ExcelTestCase testCase = ctxt.Test.TestCase as ExcelTestCase;
            var result = await (!testCase.Settings.OutOfProcess ? InvokeOnUIThreadAsync(ctxt, testCase) : InvokeAsync(ctxt, testCase));
            return result;
        }

#pragma warning disable VSTHRD101
        private ValueTask<TimeSpan> InvokeOnUIThreadAsync(XunitTestRunnerContext ctxt, ExcelTestCase testCase)
        {
            var tcs = new TaskCompletionSource<TimeSpan>();

            ExcelAction a = async delegate
            {
                try
                {
                    var result = await InvokeAsync(ctxt, testCase);
                    tcs.SetResult(result);
                }
                catch (Exception e)
                {
                    tcs.SetException(e);
                }
            };
            ExcelDna.Integration.ExcelAsyncUtil.QueueAsMacro(a);

            return new ValueTask<TimeSpan>(tcs.Task);
        }
#pragma warning restore VSTHRD101

        private ValueTask<TimeSpan> InvokeAsync(XunitTestRunnerContext ctxt, ExcelTestCase testCase)
        {
            if (testCase.Settings.Workbook != null)
            {
                if (testCase.Settings.Workbook.Length == 0)
                {
                    Util.Workbook = Util.Application.Workbooks.Add();
                }
                else
                {
                    string workbookPath = Path.Combine(Util.TestAssemblyDirectory, testCase.Settings.Workbook);
                    Util.Workbook = Util.Application.Workbooks.Open(workbookPath, 0, true, 5, "", "", true, Microsoft.Office.Interop.Excel.XlPlatform.xlWindows, "\t", false, false, 0, true, 1, 0);
                }
            }

            try
            {
                return base.InvokeTest(ctxt, testCase);
            }
            finally
            {
                if (Util.Workbook != null)
                {
                    Util.Workbook.Close(false);
                    Util.Workbook = null;
                }
            }
        }
    }
}
