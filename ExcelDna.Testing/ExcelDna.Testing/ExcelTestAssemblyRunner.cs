using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO.Pipes;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Xunit.Sdk;
using Xunit.v3;

namespace ExcelDna.Testing
{
    internal class ExcelTestAssemblyRunner : XunitTestAssemblyRunnerBase<ExcelTestAssemblyRunnerContext, IXunitTestAssembly, IXunitTestCollection, IXunitTestCase>
    {
        private readonly ExcelRunner excelRunner = new ExcelRunner();

        public async ValueTask<RunSummary> Run(IXunitTestAssembly testAssembly, IReadOnlyCollection<IXunitTestCase> testCases, IMessageSink executionMessageSink, ITestFrameworkExecutionOptions executionOptions, CancellationToken cancellationToken)
        {
            await using var ctxt = new ExcelTestAssemblyRunnerContext(
                testAssembly,
                testCases,
                executionMessageSink,
                executionOptions,
                cancellationToken
            );
            await ctxt.InitializeAsync();

            return await Run(ctxt);
        }

        protected override async ValueTask<RunSummary> RunTestCollections(ExcelTestAssemblyRunnerContext ctxt, Exception? exception)
        {
            IEnumerable<IXunitTestCase> localTestCases = ctxt.TestCases.Except(ctxt.TestCases.OfType<ExcelTestCase>());
            IEnumerable<ExcelTestCase> excelInProcessTestCases = ctxt.TestCases.OfType<ExcelTestCase>().Where(i => !i.Settings.OutOfProcess);
            IEnumerable<ExcelTestCase> excelOutOfProcessTestCases = ctxt.TestCases.OfType<ExcelTestCase>().Where(i => i.Settings.OutOfProcess);

            var result = await LocalRunTestCasesAsync(localTestCases, ctxt, exception);
            if (excelOutOfProcessTestCases.Count() > 0)
                result.Aggregate(await COMRunTestCasesAsync(excelOutOfProcessTestCases, ctxt, exception));
            if (excelInProcessTestCases.Count() > 0)
                result.Aggregate(await RemoteRunTestCasesAsync(excelInProcessTestCases, ctxt, exception));

            CleanupReferences();

            return result;
        }

        private async ValueTask<RunSummary> LocalRunTestCasesAsync(IEnumerable<IXunitTestCase> testCases, ExcelTestAssemblyRunnerContext ctxt, Exception? exception)
        {
            var allTestCases = ctxt.TestCases;
            ctxt.UpdateTestCases(testCases.ToArray());
            var result = await base.RunTestCollections(ctxt, exception);
            ctxt.UpdateTestCases(allTestCases);
            return result;
        }

        private async Task<RunSummary> RemoteRunTestCasesAsync(IEnumerable<ExcelTestCase> testCases, ExcelTestAssemblyRunnerContext ctxt, Exception? exception)
        {
            RunSummary result = new RunSummary();

            try
            {
                ExcelStartupEvent.Create();
                Process excelProcess = excelRunner.Start(ctxt.TestAssembly.AssemblyPath, GetAddins(testCases));
                if (!ExcelStartupEvent.Wait(30000))
                    throw new System.ApplicationException("Excel startup failed.");

                if (Debugger.IsAttached)
                    VS.VisualStudioInstance.AttachDebugger(excelProcess);

                var bus = new DynMessageBus(ctxt.MessageBus, message =>
                {
                    if (ctxt.CancellationTokenSource.Token.IsCancellationRequested)
                        return false;

                    switch (message)
                    {
                        case ITestAssemblyStarting assemblyStarting:
                        case ITestAssemblyFinished assemblyFinished:
                            return true;
                        case ITestCaseStarting testCaseStarting:
                            break;
                        case ITestCaseFinished testCaseFinished:
                            break;
                    }

                    return ctxt.MessageBus.QueueMessage(message);
                });

                using (var stream = new NamedPipeClientStream(".", "ExcelDna.Testing", PipeDirection.InOut, PipeOptions.Asynchronous))
                {
                    await stream.ConnectAsync();
                    Remote.IRemoteExcel remoteObject = StreamJsonRpc.JsonRpc.Attach<Remote.IRemoteExcel>(stream);

                    remoteObject.BusMessage += (_, args) =>
                    {
                        var msg = args.GetMessage();
                        if (msg != null)
                            bus.QueueMessage(msg);
                    };

                    EventWaitHandle finalMessageEvent = new EventWaitHandle(false, EventResetMode.ManualReset);
                    remoteObject.FinalMessage += (_, args) => finalMessageEvent.Set();

                    result = await remoteObject.RunTestsAsync(ctxt.TestAssembly.AssemblyPath, ctxt.TestAssembly.ConfigFilePath, testCases.Select(i => i.SerializeToString()).ToArray());
                    await remoteObject.SendFinalMessageAsync();
                    finalMessageEvent.WaitOne(30000);
                    await remoteObject.CloseHostAsync();
                }
            }
            catch (System.Exception e)
            {
                System.Windows.Forms.MessageBox.Show(e.ToString());
            }

            return result;
        }

        private async Task<RunSummary> COMRunTestCasesAsync(IEnumerable<ExcelTestCase> testCases, ExcelTestAssemblyRunnerContext ctxt, Exception? exception)
        {
            try
            {
                Util.Application = new Microsoft.Office.Interop.Excel.Application();
                Util.TestAssemblyDirectory = RunnerUtil.TestAssemblyDirectory(ctxt.TestAssembly, testCases);
                Bitness bitness = Marshal.SizeOf(Util.Application.HinstancePtr) == 8 ? Bitness.Bit64 : Bitness.Bit32;
                foreach (string addin in GetAddins(testCases))
                    Util.Application.RegisterXLL(ExcelRunner.GetXllPath(Util.TestAssemblyDirectory, addin, bitness));
            }
            catch (System.Exception e)
            {
                System.Windows.Forms.MessageBox.Show(e.ToString());
                return new RunSummary();
            }

            try
            {
                ctxt.UpdateTestCases(testCases.ToArray());
                return await base.RunTestCollections(ctxt, exception);
            }
            finally
            {
                Util.Application = null;
            }
        }

        private static List<string> GetAddins(IEnumerable<ExcelTestCase> testCases)
        {
            return testCases.Select(i => i.Settings.AddIn).
                Where(i => i != null).
                Distinct(StringComparer.OrdinalIgnoreCase).
                ToList();
        }

        private class DynMessageBus : IMessageBus
        {
            private readonly IMessageBus messageBus;

            public DynMessageBus(IMessageBus messageSink, Func<IMessageSinkMessage, bool> onMessage)
            {
                this.messageBus = messageSink;
                OnMessageCallback = onMessage;
            }

            public Func<IMessageSinkMessage, bool> OnMessageCallback { get; }

            public void Dispose()
            {
            }

            public bool QueueMessage(IMessageSinkMessage message)
                => OnMessageCallback(message);
        }

        private static void CleanupReferences()
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}