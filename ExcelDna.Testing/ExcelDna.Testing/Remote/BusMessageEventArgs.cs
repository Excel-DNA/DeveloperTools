using System;
using Xunit.Sdk;

namespace ExcelDna.Testing.Remote
{
    public class BusMessageEventArgs : EventArgs
    {
        public BusMessageEventArgs()
        {
        }

        public BusMessageEventArgs(IMessageSinkMessage message)
        {
            SerializedMessage = message.ToJson();
        }

        public IMessageSinkMessage GetMessage()
        {
            if (SerializedMessage == null)
                return null;

            return Xunit.Runner.Common.MessageSinkMessageDeserializer.Deserialize(SerializedMessage, diagnosticMessageSink: null); ;
        }

        public string SerializedMessage { get; set; }

        private static Newtonsoft.Json.JsonSerializerSettings serializerSettings = new Newtonsoft.Json.JsonSerializerSettings()
        {
            TypeNameHandling = Newtonsoft.Json.TypeNameHandling.All,
        };

        private static Newtonsoft.Json.JsonSerializerSettings deserializerSettings = new Newtonsoft.Json.JsonSerializerSettings()
        {
            TypeNameHandling = Newtonsoft.Json.TypeNameHandling.All,
        };
    }
}
