using System;
using NanoXLSX.Enums;
using NanoXLSX.Internal.Writers;
using Xunit;

namespace NanoXLSX.Test.Writer_Reader.Writer
{
    public class LegacyPasswordWriterTest
    {
        [Theory(DisplayName = "Test of the failing attempt of accessing CopyFrom of LegacyPasswordWriter (for code coverage)")]
        [InlineData(Password.PasswordType.WorkbookProtection)]
        [InlineData(Password.PasswordType.WorksheetProtection)]
        public void FailingLegacyPasswordWriterCopyFromTest(Password.PasswordType type)
        {
            LegacyPasswordWriter writer = new LegacyPasswordWriter(type, "1337");
            LegacyPasswordWriter writer2 = new LegacyPasswordWriter(type, "1337");
            Assert.Throws<NotImplementedException>(() => writer.CopyFrom(writer2));
        }

        [Theory(DisplayName = "Test of the failing attempt of accessing SetPassword of LegacyPasswordWriter (for code coverage)")]
        [InlineData(Password.PasswordType.WorkbookProtection)]
        [InlineData(Password.PasswordType.WorksheetProtection)]
        public void FailingLegacyPasswordWriterSetPasswordTest(Password.PasswordType type)
        {
            LegacyPasswordWriter writer = new LegacyPasswordWriter(type, "1337");
            Assert.Throws<NotImplementedException>(() => writer.SetPassword("test"));
        }

        [Theory(DisplayName = "Test of the failing attempt of accessing UnsetPassword of LegacyPasswordWriter (for code coverage)")]
        [InlineData(Password.PasswordType.WorkbookProtection)]
        [InlineData(Password.PasswordType.WorksheetProtection)]
        public void FailingLegacyPasswordWriterUnsetPasswordTest(Password.PasswordType type)
        {
            LegacyPasswordWriter writer = new LegacyPasswordWriter(type, "1337");
            Assert.Throws<NotImplementedException>(() => writer.UnsetPassword());
        }

        [Theory(DisplayName = "Test of the failing attempt of accessing GetPassword of LegacyPasswordWriter (for code coverage)")]
        [InlineData(Password.PasswordType.WorkbookProtection)]
        [InlineData(Password.PasswordType.WorksheetProtection)]
        public void FailingLegacyPasswordWriterGetPasswordTest(Password.PasswordType type)
        {
            LegacyPasswordWriter writer = new LegacyPasswordWriter(type, "1337");
            Assert.Throws<NotImplementedException>(() => writer.GetPassword());
        }
    }
}
