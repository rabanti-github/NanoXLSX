using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using NanoXLSX.Extensions;
using NanoXLSX.Interfaces;
using NanoXLSX.Interfaces.Reader;
using NanoXLSX.Registry;
using NanoXLSX.Registry.Attributes;
using Xunit;

namespace NanoXLSX.Test.Writer_Reader.Reader.Plugins
{
    // Ensure that these tests are executed sequentially, since static repository methods may be called 
    [Collection(nameof(SequentialCollection4))]
    public class ReaderPlugInLoaderTest : IDisposable
    {
        public void Dispose()
        {
            PlugInLoaderTestIsolation.Reset();
        }

        [Fact(DisplayName = "Test of the plug-in handling initializer (should not crash)")]
        public void InitializeTest()
        {
            // Note: it cannot be ensured that Initialize() returns true in case of previous initialization.
            // Therefore, the call should just not crash
            PlugInLoader.Initialize();
        }

        [Theory(DisplayName = "Test of the plug-in handling for the registration of a single reader package")]
        [InlineData(typeof(TestReaderPackage), "TEST_READER_PLUGIN_1")]
        [InlineData(typeof(TestReaderPackageWithoutStream), "TEST_READER_PLUGIN_NO_STREAM")]
        public void ReaderPackageRegistrationTest(Type pluginType, string pluginUuid)
        {
            var plugins = new List<Type>
            {
                pluginType
            };
            PlugInLoader.InjectPlugins(plugins);

            var wb = CreateTestWorkbook();
            using (var ms = new MemoryStream())
            {
                wb.SaveAsStream(ms, true);
                ms.Position = 0;

                var loadedWorkbook = WorkbookReader.Load(ms);

                var testData = loadedWorkbook.AuxiliaryData.GetData<string>(pluginUuid, 0);
                Assert.NotNull(testData);
                Assert.Equal("executed", testData);
            }
        }

        [Fact(DisplayName = "Test of the plug-in handling for the registration of multiple reader packages in a queue")]
        public void ReaderPackageRegistrationTest2()
        {
            var plugins = new List<Type>
            {
                typeof(TestReaderPackage),
                typeof(TestReaderPackage2)
            };
            PlugInLoader.InjectPlugins(plugins);

            var wb = CreateTestWorkbook();
            using (var ms = new MemoryStream())
            {
                wb.SaveAsStream(ms, true);
                ms.Position = 0;

                var loadedWorkbook = WorkbookReader.Load(ms);

                var testData1 = loadedWorkbook.AuxiliaryData.GetData<string>("TEST_READER_PLUGIN_1", 0);
                var testData2 = loadedWorkbook.AuxiliaryData.GetData<string>("TEST_READER_PLUGIN_2", 0);

                Assert.NotNull(testData1);
                Assert.Equal("executed", testData1);
                Assert.NotNull(testData2);
                Assert.Equal("executed", testData2);
            }
        }

        [Fact(DisplayName = "Test of the plug-in handling for reader queue execution order")]
        public void ReaderQueueExecutionOrderTest()
        {
            var plugins = new List<Type>
            {
                typeof(TestReaderPackageOrder2),
                typeof(TestReaderPackageOrder1)
            };
            PlugInLoader.InjectPlugins(plugins);

            var wb = CreateTestWorkbook();
            using (var ms = new MemoryStream())
            {
                wb.SaveAsStream(ms, true);
                ms.Position = 0;

                var loadedWorkbook = WorkbookReader.Load(ms);

                var order1 = loadedWorkbook.AuxiliaryData.GetData<int>("TEST_READER_PLUGIN_ORDER_1", 0);
                var order2 = loadedWorkbook.AuxiliaryData.GetData<int>("TEST_READER_PLUGIN_ORDER_2", 0);

                Assert.True(order1 < order2, $"Plugin with lower order number should execute first (order1={order1}, order2={order2})");
            }
        }

        [Fact(DisplayName = "Test of reader plugin with non-existent stream entry")]
        public void ReaderPackageWithMissingStreamTest()
        {
            var plugins = new List<Type>
            {
                typeof(TestReaderPackageNonExistentStream)
            };
            PlugInLoader.InjectPlugins(plugins);

            var wb = CreateTestWorkbook();
            using (var ms = new MemoryStream())
            {
                wb.SaveAsStream(ms, true);
                ms.Position = 0;

                var loadedWorkbook = WorkbookReader.Load(ms);

                // Plugin should be skipped if stream is not found
                var testData = loadedWorkbook.AuxiliaryData.GetData<string>("TEST_READER_PLUGIN_MISSING_STREAM", 0);
                Assert.Null(testData);
            }
        }

        [Fact(DisplayName = "Test of reader plugin with existing stream entry")]
        public void ReaderPackageWithExistingStreamTest()
        {
            var plugins = new List<Type>
            {
                typeof(TestReaderPackageExistingStream)
            };
            PlugInLoader.InjectPlugins(plugins);

            var wb = CreateTestWorkbook();
            using (var ms = new MemoryStream())
            {
                wb.SaveAsStream(ms, true);
                ms.Position = 0;

                var loadedWorkbook = WorkbookReader.Load(ms);

                // Plugin should be executed with the stream content
                var testData = loadedWorkbook.AuxiliaryData.GetData<string>("TEST_READER_PLUGIN_EXISTING_STREAM", 0);
                Assert.NotNull(testData);
                Assert.Equal("stream_processed", testData);
            }
        }

        private Workbook CreateTestWorkbook()
        {
            var wb = new Workbook("worksheet1");
            wb.CurrentWorksheet.AddNextCell("Test");
            wb.CurrentWorksheet.AddNextCell(123);
            return wb;
        }

        [NanoXlsxQueuePlugIn(PlugInUUID = "TEST_READER_PLUGIN_1", QueueUUID = PlugInUUID.ReaderPrependingQueue, PlugInOrder = 199)]
        internal class TestReaderPackage : IPluginPackageReader
        {
            public string StreamEntryName => null;
            public Workbook Workbook { get; set; }
            public IOptions Options { get; set; }
            public Action<Stream, Workbook, string, IOptions, int?> InlinePluginHandler { get; set; }

            public void Execute()
            {
                var testData = "executed";
                Workbook.AuxiliaryData.SetData("TEST_READER_PLUGIN_1", 0, testData, true);
            }

            public void Init(Stream stream, Workbook workbook, IOptions options, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                Workbook = workbook;
                Options = options;
                InlinePluginHandler = inlinePluginHandler;
            }
        }

        [NanoXlsxQueuePlugIn(PlugInUUID = "TEST_READER_PLUGIN_2", QueueUUID = PlugInUUID.ReaderAppendingQueue, PlugInOrder = 200)]
        internal class TestReaderPackage2 : IPluginPackageReader
        {
            public string StreamEntryName => null;
            public Workbook Workbook { get; set; }
            public IOptions Options { get; set; }
            public Action<Stream, Workbook, string, IOptions, int?> InlinePluginHandler { get; set; }

            public void Execute()
            {
                var testData = "executed";
                Workbook.AuxiliaryData.SetData("TEST_READER_PLUGIN_2", 0, testData, true);
            }

            public void Init(Stream stream, Workbook workbook, IOptions options, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                Workbook = workbook;
                Options = options;
                InlinePluginHandler = inlinePluginHandler;
            }
        }

        [NanoXlsxQueuePlugIn(PlugInUUID = "TEST_READER_PLUGIN_ORDER_1", QueueUUID = PlugInUUID.ReaderAppendingQueue, PlugInOrder = 1)]
        internal class TestReaderPackageOrder1 : IPluginPackageReader
        {
            public string StreamEntryName => null;
            public Workbook Workbook { get; set; }
            [ExcludeFromCodeCoverage]
            public IOptions Options { get; set; }
            public Action<Stream, Workbook, string, IOptions, int?> InlinePluginHandler { get; set; }

            public void Execute()
            {
                var attribute = (NanoXlsxQueuePlugInAttribute)Attribute.GetCustomAttribute(GetType(), typeof(NanoXlsxQueuePlugInAttribute));
                var pluginOrder = attribute.PlugInOrder;
                Workbook.AuxiliaryData.SetData("TEST_READER_PLUGIN_ORDER_1", 0, pluginOrder, true);
            }

            public void Init(Stream stream, Workbook workbook, IOptions options, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                Workbook = workbook;
                InlinePluginHandler = inlinePluginHandler;
            }
        }

        [NanoXlsxQueuePlugIn(PlugInUUID = "TEST_READER_PLUGIN_ORDER_2", QueueUUID = PlugInUUID.ReaderAppendingQueue, PlugInOrder = 2000)]
        internal class TestReaderPackageOrder2 : IPluginPackageReader
        {
            public string StreamEntryName => null;
            public Workbook Workbook { get; set; }
            public IOptions Options { get; set; }
            public Action<Stream, Workbook, string, IOptions, int?> InlinePluginHandler { get; set; }

            public void Execute()
            {
                var attribute = (NanoXlsxQueuePlugInAttribute)Attribute.GetCustomAttribute(
                                   GetType(), typeof(NanoXlsxQueuePlugInAttribute));
                var pluginOrder = attribute.PlugInOrder;
                Workbook.AuxiliaryData.SetData("TEST_READER_PLUGIN_ORDER_2", 0, pluginOrder, true);
            }

            public void Init(Stream stream, Workbook workbook, IOptions options, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                Workbook = workbook;
                Options = options;
                InlinePluginHandler = inlinePluginHandler;
            }
        }

        [NanoXlsxQueuePlugIn(PlugInUUID = "TEST_READER_PLUGIN_NO_STREAM", QueueUUID = PlugInUUID.ReaderAppendingQueue, PlugInOrder = 1000)]
        internal class TestReaderPackageWithoutStream : IPluginPackageReader
        {
            public string StreamEntryName => null;
            public Workbook Workbook { get; set; }
            public IOptions Options { get; set; }
            public Action<Stream, Workbook, string, IOptions, int?> InlinePluginHandler { get; set; }

            public void Execute()
            {
                var testData = "executed";
                Workbook.AuxiliaryData.SetData("TEST_READER_PLUGIN_NO_STREAM", 0, testData, true);
            }

            public void Init(Stream stream, Workbook workbook, IOptions options, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                Assert.Null(stream);
                Workbook = workbook;
                Options = options;
                InlinePluginHandler = inlinePluginHandler;
            }
        }

        [NanoXlsxQueuePlugIn(PlugInUUID = "TEST_READER_PLUGIN_MISSING_STREAM", QueueUUID = PlugInUUID.ReaderAppendingQueue, PlugInOrder = 100)]
        internal class TestReaderPackageNonExistentStream : IPluginPackageReader
        {
            public string StreamEntryName => "xl/nonexistent/file.xml";
            [ExcludeFromCodeCoverage]
            public Workbook Workbook { get; set; }
            [ExcludeFromCodeCoverage]
            public IOptions Options { get; set; }
            [ExcludeFromCodeCoverage]
            public Action<Stream, Workbook, string, IOptions, int?> InlinePluginHandler { get; set; }
            [ExcludeFromCodeCoverage]
            public void Execute()
            {
                // Should not be called if stream doesn't exist
                var testData = "executed";
                Workbook.AuxiliaryData.SetData("TEST_READER_PLUGIN_MISSING_STREAM", 0, testData);
            }
            [ExcludeFromCodeCoverage]
            public void Init(Stream stream, Workbook workbook, IOptions options, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                Workbook = workbook;
                Options = options;
                InlinePluginHandler = inlinePluginHandler;
            }
        }

        [NanoXlsxQueuePlugIn(PlugInUUID = "TEST_READER_PLUGIN_EXISTING_STREAM", QueueUUID = PlugInUUID.ReaderAppendingQueue, PlugInOrder = 1)]
        internal class TestReaderPackageExistingStream : IPluginPackageReader
        {
            public string StreamEntryName => "xl/workbook.xml";
            public Workbook Workbook { get; set; }
            public IOptions Options { get; set; }
            public Action<Stream, Workbook, string, IOptions, int?> InlinePluginHandler { get; set; }

            public void Execute()
            {
                // This should be called with the stream
                var testData = "stream_processed";
                Workbook.AuxiliaryData.SetData("TEST_READER_PLUGIN_EXISTING_STREAM", 0, testData, true);
            }

            public void Init(Stream stream, Workbook workbook, IOptions options, Action<Stream, Workbook, string, IOptions, int?> inlinePluginHandler)
            {
                Assert.NotNull(stream);
                Workbook = workbook;
                Options = options;
                InlinePluginHandler = inlinePluginHandler;
            }
        }
    }
}
