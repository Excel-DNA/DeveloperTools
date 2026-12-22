using Newtonsoft.Json;
using System;
using Xunit.Sdk;

namespace ExcelDna.Testing.Remote
{
    public class ExcelTestCaseConverter : JsonConverter
    {
        public override void WriteJson(JsonWriter writer, object value, JsonSerializer serializer)
        {
            ExcelTestCase test = (ExcelTestCase)value;

            writer.WriteValue(test.SerializeToString());
        }

        public override object ReadJson(JsonReader reader, Type objectType, object existingValue, JsonSerializer serializer)
        {
            if (reader.Value == null)
                return null;

            return ExcelTestCase.DeserializeFromString((string)reader.Value);
        }

        public override bool CanConvert(Type objectType)
        {
            return objectType == typeof(ExcelTestCase);
        }
    }

    public class TestCaseConverter : JsonConverter
    {
        public override void WriteJson(JsonWriter writer, object value, JsonSerializer serializer)
        {
        }

        public override object ReadJson(JsonReader reader, Type objectType, object existingValue, JsonSerializer serializer)
        {
            if (reader.Value == null)
                return null;

            return ExcelTestCase.DeserializeFromString((string)reader.Value);
        }

        public override bool CanConvert(Type objectType)
        {
            return objectType == typeof(ITestCase) || objectType == typeof(Xunit.v3.IXunitTestCase);
        }
    }
}
