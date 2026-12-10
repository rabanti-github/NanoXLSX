using NanoXLSX.Colors;
using NanoXLSX.Interfaces;
using NanoXLSX.Themes;
using Xunit;

namespace NanoXLSX.Core.Test.Themes
{
    public class ThemeTest
    {

        [Theory(DisplayName = "Test of the get and set function of the Name property")]
        [InlineData("XYZ")]
        [InlineData(" ")]
        [InlineData("")]
        [InlineData(null)]
        public void NameTest(string value)
        {
            Theme theme = new Theme("defaultName");
            Assert.Equal("defaultName", theme.Name);
            theme.Name = value;
            Assert.Equal(value, theme.Name);
        }

        [Fact(DisplayName = "Test of the Colors property")]
        void ColorsTest()
        {
            Theme theme = new Theme("defaultName");
            Assert.NotNull(theme.Colors);
            Assert.Equal(Theme.GetDefaultTheme().Colors, theme.Colors);
            ColorScheme scheme = Theme.GetDefaultTheme().Colors;
            scheme.Accent3 = new SrgbColor("00AABBCC");
            theme.Colors = scheme;
            Assert.Equal(scheme, theme.Colors);
        }


        [Fact(DisplayName = "Test of the DefaultTheme property")]
        void IsDefaultTest()
        {
            Theme theme = new Theme("defaultName");
            Assert.False(theme.DefaultTheme);

            Theme theme2 = Theme.GetDefaultTheme();
            Assert.True(theme2.DefaultTheme);
        }

        [Fact(DisplayName = "Test of Equals() implementation for equality")]
        public void ThemeEqualsTest()
        {
            var theme1 = new Theme("TestTheme");
            var theme2 = new Theme("TestTheme");

            IColor newDark1 = new SrgbColor("123456");
            IColor newAccent1 = new SrgbColor("654321");
            IColor newHyperlink = new SrgbColor("ABC123");

            theme1.Colors.Dark1 = newDark1;
            theme1.Colors.Accent1 = newAccent1;
            theme1.Colors.Hyperlink = newHyperlink;

            theme2.Colors.Dark1 = newDark1;
            theme2.Colors.Accent1 = newAccent1;
            theme2.Colors.Hyperlink = newHyperlink;

            Assert.True(theme1.Equals(theme2));
        }

        [Fact(DisplayName = "Test of the GetHashCode() method for Theme")]
        public void ThemeGetHashCodeTest()
        {
            var theme1 = new Theme("TestTheme");
            var theme2 = new Theme("TestTheme");

            IColor newDark1 = new SrgbColor("123456");
            IColor newAccent1 = new SrgbColor("654321");
            IColor newHyperlink = new SrgbColor("ABC123");

            theme1.Colors.Dark1 = newDark1;
            theme1.Colors.Accent1 = newAccent1;
            theme1.Colors.Hyperlink = newHyperlink;

            theme2.Colors.Dark1 = newDark1;
            theme2.Colors.Accent1 = newAccent1;
            theme2.Colors.Hyperlink = newHyperlink;

            Assert.Equal(theme1.GetHashCode(), theme2.GetHashCode());
        }
    }
}
