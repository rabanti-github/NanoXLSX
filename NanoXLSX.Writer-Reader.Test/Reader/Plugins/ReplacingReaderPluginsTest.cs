using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using NanoXLSX.Exceptions;
using NanoXLSX.Interfaces;
using NanoXLSX.Interfaces.Reader;
using NanoXLSX.Internal;
using NanoXLSX.Internal.Readers;
using NanoXLSX.Registry;
using NanoXLSX.Registry.Attributes;
using Xunit;
using static NanoXLSX.Enums.Password;

namespace NanoXLSX.Test.Writer_Reader.Reader.Plugins
{
    // Ensure that these tests are executed sequentially, since static repository methods may be called 
    [Collection(nameof(SequentialCollection2))]
    public class ReplacingReaderPluginsTest : IDisposable
    {
        public void Dispose()
        {
            PlugInLoaderTestIsolation.Reset();
        }

        [Theory(DisplayName = "Test of the plug-in handling for replacing reader plug-ins")]
        [InlineData(typeof(ReplaceMetadataAppReader), PlugInUUID.MetadataAppReader, "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"")]
        [InlineData(typeof(ReplaceMetadataCoreReader), PlugInUUID.MetadataCoreReader, "xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"")]
        [InlineData(typeof(ReplaceThemeReader), PlugInUUID.ThemeReader, "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"")]
        [InlineData(typeof(ReplaceStyleReader), PlugInUUID.StyleReader, "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"")]
        [InlineData(typeof(ReplaceSharedStringsReader), PlugInUUID.SharedStringsReader, "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"")]
        [InlineData(typeof(ReplaceRelationshipReader), PlugInUUID.RelationshipReader, "xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"")]
        [InlineData(typeof(ReplaceWorksheetReader), PlugInUUID.WorksheetReader, "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"")]
        [InlineData(typeof(ReplaceWorkbookReader), PlugInUUID.WorkbookReader, "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"")]
        public void ReplacingReaderPluginTest(Type readerType, string readerUuid, string expectedDocumentFragment)
        {
            var plugins = new List<Type>
            {
                // Note: These plug-ins may lead to an invalid XLSX document, since not ensured to process the corresponding stream parts as intended. It is just to test the plug-in functionality
                readerType
            };
            PlugInLoader.InjectPlugins(plugins);
            var wb = new Workbook("sheet1");
            wb.CurrentWorksheet.AddCell("Test", "A1"); // Write default content
            using (var ms = new MemoryStream())
            {
                wb.SaveAsStream(ms, true);
                ms.Position = 0;
                var importedWorkbook = Extensions.WorkbookReader.Load(ms);
                var testValue = importedWorkbook.AuxiliaryData.GetData<string>(readerUuid, 0);
                Assert.Contains(expectedDocumentFragment, testValue);
            }

        }

        [Theory(DisplayName = "Test of the plug-in handling for replacing password reader plug-ins")]
        [InlineData(typeof(ReplacePasswordReader), PlugInUUID.PasswordReader, "916A", false)] // Expected hash for "TestPassword"
        [InlineData(typeof(ReplacePasswordIncompatibleReader), PlugInUUID.PasswordReader, null, true)]
        public void ReplacingPasswordReaderPluginTest(Type readerType, string readerUuid, string expectedDocumentFragment, bool expectedThrow)
        {
            var plugins = new List<Type>
            {
                // Note: These plug-ins may lead to an invalid XLSX document, since not ensured to process the corresponding stream parts as intended. It is just to test the plug-in functionality
                readerType
            };
            PlugInLoader.InjectPlugins(plugins);
            var wb = new Workbook("sheet1");
            wb.CurrentWorksheet.AddCell("Test", "A1"); // Write default content
            wb.CurrentWorksheet.SetSheetProtectionPassword("TestPassword"); // should have hash: 916A
            using (var ms = new MemoryStream())
            {
                wb.SaveAsStream(ms, true);
                ms.Position = 0;
                if (expectedThrow)
                {
                    Assert.Throws<NotSupportedContentException>(() => Extensions.WorkbookReader.Load(ms));
                    return;
                }
                else
                {
                    var importedWorkbook = Extensions.WorkbookReader.Load(ms);
                    var testValue = importedWorkbook.AuxiliaryData.GetData<string>(readerUuid, 0);
                    Assert.Equal(expectedDocumentFragment, wb.CurrentWorksheet.SheetProtectionPassword.PasswordHash);
                }
            }
        }

        [Fact(DisplayName = "Test that a replacement core metadata reader can update the imported workbook title")]
        public void MetadataCoreReaderReplacementTest()
        {
            PlugInLoader.InjectPlugins(new List<Type> { typeof(ReplaceMetadataCoreReader) });

            var workbook = new Workbook("sheet1");
            workbook.WorkbookMetadata.Title = "original title";
            workbook.CurrentWorksheet.AddCell("Test", "A1");

            using (var stream = new MemoryStream())
            {
                workbook.SaveAsStream(stream, true);
                stream.Position = 0;

                var importedWorkbook = Extensions.WorkbookReader.Load(stream);

                Assert.Equal("replacement title", importedWorkbook.WorkbookMetadata.Title);
            }
        }


        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.MetadataAppReader)]
        public class ReplaceMetadataAppReader : MetadataAppReader, IPluginBaseReader
        {
            private MemoryStream stream;
            private Workbook workbook;
            private IOptions options;

            public void Execute()
            {
                stream.Position = 0;
                var content = System.Text.Encoding.UTF8.GetString(stream.ToArray());
                stream.Position = 0;
                workbook.AuxiliaryData.SetData(PlugInUUID.MetadataAppReader, 0, content, true);
                base.Execute(); // Execute regular reader
            }

            public new void Init(Stream stream, Workbook workbook, IOptions readerOptions, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                this.stream = new MemoryStream();
                stream.CopyTo(this.stream);
                base.Init(this.stream, workbook, readerOptions, inlinePluginHandler);
                this.workbook = workbook;
                options = readerOptions;
            }
        }

        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.MetadataCoreReader)]
        public class ReplaceMetadataCoreReader : MetadataCoreReader, IPluginBaseReader
        {
            private MemoryStream stream;
            private Workbook workbook;
            private IOptions options;

            public void Execute()
            {
                stream.Position = 0;
                var content = System.Text.Encoding.UTF8.GetString(stream.ToArray());
                stream.Position = 0;
                workbook.AuxiliaryData.SetData(PlugInUUID.MetadataCoreReader, 0, content, true);
                base.Execute(); // Execute regular reader
                workbook.WorkbookMetadata.Title = "replacement title";
            }

            public new void Init(Stream stream, Workbook workbook, IOptions readerOptions, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                this.stream = new MemoryStream();
                stream.CopyTo(this.stream);
                base.Init(this.stream, workbook, readerOptions, inlinePluginHandler);
                this.workbook = workbook;
                options = readerOptions;
            }
        }

        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.ThemeReader)]
        public class ReplaceThemeReader : ThemeReader, IPluginBaseReader
        {
            private MemoryStream stream;
            private Workbook workbook;
            private IOptions options;

            public void Execute()
            {
                stream.Position = 0;
                var content = System.Text.Encoding.UTF8.GetString(stream.ToArray());
                stream.Position = 0;
                workbook.AuxiliaryData.SetData(PlugInUUID.ThemeReader, 0, content, true);
                base.Execute(); // Execute regular reader
            }

            public new void Init(Stream stream, Workbook workbook, IOptions readerOptions, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                this.stream = new MemoryStream();
                stream.CopyTo(this.stream);
                base.Init(this.stream, workbook, readerOptions, inlinePluginHandler);
                this.workbook = workbook;
                options = readerOptions;
            }
        }

        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.StyleReader)]
        public class ReplaceStyleReader : StyleReader, IPluginBaseReader
        {
            private MemoryStream stream;
            private Workbook workbook;
            private IOptions options;

            public void Execute()
            {
                stream.Position = 0;
                var content = System.Text.Encoding.UTF8.GetString(stream.ToArray());
                stream.Position = 0;
                workbook.AuxiliaryData.SetData(PlugInUUID.StyleReader, 0, content, true);
                base.Execute(); // Execute regular reader
            }

            public new void Init(Stream stream, Workbook workbook, IOptions readerOptions, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                this.stream = new MemoryStream();
                stream.CopyTo(this.stream);
                base.Init(this.stream, workbook, readerOptions, inlinePluginHandler);
                this.workbook = workbook;
                options = readerOptions;
            }
        }

        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.SharedStringsReader)]
        public class ReplaceSharedStringsReader : SharedStringsReader, IPluginBaseReader
        {
            private MemoryStream stream;
            private Workbook workbook;
            private IOptions options;

            public void Execute()
            {
                stream.Position = 0;
                var content = System.Text.Encoding.UTF8.GetString(stream.ToArray());
                stream.Position = 0;
                workbook.AuxiliaryData.SetData(PlugInUUID.SharedStringsReader, 0, content, true);
                base.Execute(); // Execute regular reader
            }

            public new void Init(Stream stream, Workbook workbook, IOptions readerOptions, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                this.stream = new MemoryStream();
                stream.CopyTo(this.stream);
                base.Init(this.stream, workbook, readerOptions, inlinePluginHandler);
                this.workbook = workbook;
                options = readerOptions;
            }
        }

        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.RelationshipReader)]
        public class ReplaceRelationshipReader : RelationshipReader, IPluginBaseReader
        {
            private MemoryStream stream;
            private Workbook workbook;
            private IOptions options;

            public void Execute()
            {
                stream.Position = 0;
                var content = System.Text.Encoding.UTF8.GetString(stream.ToArray());
                stream.Position = 0;
                workbook.AuxiliaryData.SetData(PlugInUUID.RelationshipReader, 0, content, true);
                base.Execute(); // Execute regular reader
            }

            public new void Init(Stream stream, Workbook workbook, IOptions readerOptions, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                this.stream = new MemoryStream();
                stream.CopyTo(this.stream);
                base.Init(this.stream, workbook, readerOptions, inlinePluginHandler);
                this.workbook = workbook;
                options = readerOptions;
            }
        }

        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.WorksheetReader)]
        public class ReplaceWorksheetReader : WorksheetReader, IPluginBaseReader
        {
            private MemoryStream stream;
            private Workbook workbook;
            private IOptions options;

            public void Execute()
            {
                stream.Position = 0;
                var content = System.Text.Encoding.UTF8.GetString(stream.ToArray());
                stream.Position = 0;
                workbook.AuxiliaryData.SetData(PlugInUUID.WorksheetReader, 0, content, true);
                base.Execute(); // Execute regular reader
            }

            public new void Init(Stream stream, Workbook workbook, IOptions readerOptions, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                this.stream = new MemoryStream();
                stream.CopyTo(this.stream);
                base.Init(this.stream, workbook, readerOptions, inlinePluginHandler);
                this.workbook = workbook;
                options = readerOptions;
            }
        }

        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.WorkbookReader)]
        public class ReplaceWorkbookReader : WorkbookReader, IPluginBaseReader
        {
            private MemoryStream stream;
            private Workbook workbook;
            private IOptions options;

            public void Execute()
            {
                stream.Position = 0;
                var content = System.Text.Encoding.UTF8.GetString(stream.ToArray());
                stream.Position = 0;
                workbook.AuxiliaryData.SetData(PlugInUUID.WorkbookReader, 0, content, true);
                base.Execute(); // Execute regular reader
            }

            public new void Init(Stream stream, Workbook workbook, IOptions readerOptions, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                this.stream = new MemoryStream();
                stream.CopyTo(this.stream);
                base.Init(this.stream, workbook, readerOptions, inlinePluginHandler);
                this.workbook = workbook;
                options = readerOptions;
            }
        }


        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.PasswordReader)]
        public class ReplacePasswordReader : IPasswordReader
        {
            public string PasswordHash { get; set; }

            public void ReadXmlAttributes(System.Xml.XmlNode node)
            {
                PasswordHash = ReaderUtils.GetAttribute(node, "password"); // Dummy read to ensure the XML node is processed
            }

            public void Init(PasswordType type, ReaderOptions readerOptions)
            {
                // NoOp
            }

            [ExcludeFromCodeCoverage]
            public void SetPassword(string plainText)
            {
                // NoOp
            }

            [ExcludeFromCodeCoverage]
            public void UnsetPassword()
            {
                // NoOp
            }

            public string GetPassword()
            {
                return null;
            }

            public bool PasswordIsSet()
            {
                return true;
            }

            [ExcludeFromCodeCoverage]
            public void CopyFrom(IPassword passwordInstance)
            {
                // NoOp
            }
        }

        [NanoXlsxPlugIn(PlugInUUID = PlugInUUID.PasswordReader)]
        public class ReplacePasswordIncompatibleReader : LegacyPasswordReader
        {
            [ExcludeFromCodeCoverage]
            public static new void ReadXmlAttributes(System.Xml.XmlNode node)
            {
                // NoOp
            }

            public override bool ContemporaryAlgorithmDetected
            {
                get { return true; } // Force incompatible algorithm
            }
        }
    }
}
