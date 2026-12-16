using System.Collections.Concurrent;
using Xunit.Sdk;

namespace ExcelDna.Testing.Remote
{
    internal class MessageSink : IMessageSink
    {
        public ConcurrentQueue<IMessageSinkMessage> Messages { get; } = new();

        public bool OnMessage(IMessageSinkMessage message)
        {
            Messages.Enqueue(message);
            return true;
        }
    }
}