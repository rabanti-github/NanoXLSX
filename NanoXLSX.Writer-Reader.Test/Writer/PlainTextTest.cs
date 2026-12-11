using NanoXLSX.Internal.Structures;
using Xunit;

namespace NanoXLSX.Test.Writer_Reader.Writer
{
    public class PlainTextTest
    {

        [Theory(DisplayName = "Test of the HashCode implementation of the PlainText class")]
        [InlineData("test", "test", true)]
        [InlineData("", "", true)]
        [InlineData(null, null, true)]
        [InlineData("test", "test2", false)]
        [InlineData(null, "test", false)]
        [InlineData(null, "", false)]
        [InlineData("", null, false)]
        [InlineData("test", null, false)]
        public void PlainTextEqualsTest(string thisValue, string otherValue, bool expectedEquality)
        {
            PlainText plainText1 = new PlainText(thisValue);
            PlainText plainText2 = new PlainText(otherValue);
            Assert.Equal(expectedEquality, plainText1.Equals(plainText2));
        }


        [Theory(DisplayName = "Test of the HashCode implementation of the PlainText class")]
        [InlineData("", false)]
        [InlineData(" ", false)]
        [InlineData("Test", false)]
        [InlineData(null, true)]
        public void PlainTextHashCodeTest(string value, bool expectedZero)
        {
            PlainText plainText1 = new PlainText(value);
            if (expectedZero)
            {
                Assert.Equal(0, plainText1.GetHashCode());
            }
            else
            {
                Assert.NotEqual(0, plainText1.GetHashCode());
            }
        }
    }
}
