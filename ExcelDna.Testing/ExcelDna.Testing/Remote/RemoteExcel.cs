using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using Xunit.Sdk;
using System.Runtime.InteropServices;
using Xunit.v3;

namespace ExcelDna.Testing.Remote
{
    public interface IRemoteExcel
    {
        event EventHandler<BusMessageEventArgs> BusMessage;
        event EventHandler FinalMessage;

        Task<SerializableRunSummary> RunTestsAsync(string testAssemblyPath, string testAssemblyConfigurationFile, string[] testCases);
        Task SendFinalMessageAsync();
        Task CloseHostAsync();
    }

    public class RemoteExcel : IRemoteExcel
    {
        public event EventHandler<BusMessageEventArgs> BusMessage;
        public event EventHandler FinalMessage;

        public async Task<SerializableRunSummary> RunTestsAsync(string testAssemblyPath, string testAssemblyConfigurationFile, string[] testCases)
        {
            Xunit.TestContext.SetForInitialization(diagnosticMessageSink: null, diagnosticMessages: false, internalDiagnosticMessages: false);

            Assembly assembly =
#if NETCOREAPP
            System.Runtime.Loader.AssemblyLoadContext.GetLoadContext(typeof(RemoteExcel).Assembly).LoadFromAssemblyPath(testAssemblyPath);
#else
            assembly = Assembly.LoadFrom(testAssemblyPath);
#endif
            var testAssembly = new XunitTestAssembly(assembly, testAssemblyConfigurationFile, assembly.GetName().Version);
            MessageBusProxy messageBusProxy = new MessageBusProxy(SendBusMessage);
            RemoteTestAssemblyRunner runner = new RemoteTestAssemblyRunner();
            return await runner.RunAsync(testAssembly, testCases.Select(i => ExcelTestCase.DeserializeFromString(i)).ToArray(), new MessageSink(), new TestFrameworkOptions(), new(), messageBusProxy);
        }

#pragma warning disable CS1998
        public async Task SendFinalMessageAsync()
        {
            FinalMessage?.Invoke(null, null);
        }

        public async Task CloseHostAsync()
        {
            const uint WM_CLOSE = 0x0010;
            PostMessage(ExcelDna.Integration.ExcelDnaUtil.WindowHandle, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
        }
#pragma warning restore CS1998

        private bool SendBusMessage(IMessageSinkMessage message)
        {
            if (BusMessage == null)
                return false;

            BusMessage?.Invoke(null, new BusMessageEventArgs(message));
            return true;
        }

        [return: MarshalAs(UnmanagedType.Bool)]
        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    }
}
