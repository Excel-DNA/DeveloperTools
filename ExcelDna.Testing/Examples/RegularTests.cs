using Xunit;

[assembly: Xunit.TestFramework(typeof(Xunit.ExcelTestFramework))]

namespace Examples
{
    public class RegularTests
    {
        [Fact]
        public void RegularTest()
        {
            Assert.Equal(4, 2 + 2);
        }
    }
}
