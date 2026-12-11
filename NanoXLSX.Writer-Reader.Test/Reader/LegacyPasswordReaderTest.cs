using System;
using NanoXLSX.Enums;
using NanoXLSX.Internal.Readers;
using Xunit;

namespace NanoXLSX.Test.Writer_Reader.Reader
{
    public class LegacyPasswordReaderTest
    {
        [Theory(DisplayName = "Test of the failing attempt of accessing CopyFrom of LegacyPasswordReader (for code coverage)")]
        [InlineData(Password.PasswordType.WorkbookProtection)]
        [InlineData(Password.PasswordType.WorksheetProtection)]
        public void FailingLegacyPasswordReaderCopyFromTest(Password.PasswordType type)
        {
            LegacyPasswordReader reader = new LegacyPasswordReader();
            LegacyPasswordReader reader2 = new LegacyPasswordReader();
            reader.Init(type, new ReaderOptions());
            reader2.Init(type, new ReaderOptions());
            Assert.Throws<NotImplementedException>(() => reader.CopyFrom(reader2));
        }

        [Theory(DisplayName = "Test of the failing attempt of accessing SetPassword of LegacyPasswordReader (for code coverage)")]
        [InlineData(Password.PasswordType.WorkbookProtection)]
        [InlineData(Password.PasswordType.WorksheetProtection)]
        public void FailingLegacyPasswordReaderSetPasswordTest(Password.PasswordType type)
        {
            LegacyPasswordReader reader = new LegacyPasswordReader();
            reader.Init(type, new ReaderOptions());
            Assert.Throws<NotImplementedException>(() => reader.SetPassword("test"));
        }

        [Theory(DisplayName = "Test of the failing attempt of accessing UnsetPassword of LegacyPasswordReader (for code coverage)")]
        [InlineData(Password.PasswordType.WorkbookProtection)]
        [InlineData(Password.PasswordType.WorksheetProtection)]
        public void FailingLegacyPasswordReaderUnsetPasswordTest(Password.PasswordType type)
        {
            LegacyPasswordReader reader = new LegacyPasswordReader();
            reader.Init(type, new ReaderOptions());
            Assert.Throws<NotImplementedException>(() => reader.UnsetPassword());
        }
    }
}
