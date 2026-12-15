

namespace TExcel.Test;

public class ExcelDisposeAndStateTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), $"ExcelDisposeStateTests_{Guid.NewGuid():N}");

    public ExcelDisposeAndStateTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        for (int i = 0; i < 3; i++)
        {
            try { Directory.Delete(_tempDir, true); break; }
            catch { Thread.Sleep(100); }
        }
    }

    #region ExcelReader Dispose 测试

    [Fact]
    public void ExcelReader_Dispose_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "reader_dispose.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();
    }

    [Fact]
    public void ExcelReader_Dispose_MultipleTimes_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "reader_multi_dispose.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();
        reader.Dispose();
        reader.Dispose();
    }

    [Fact]
    public void ExcelReader_AccessAfterDispose_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "reader_after_dispose.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();

        Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheet<TestModels.SimpleModel>().ToList());
        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheetAsDictionary().ToList());
        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheetAsArray().ToList());
    }

    [Fact]
    public void ExcelReader_UsingStatement_ShouldDisposeCorrectly()
    {
        var file = Path.Combine(_tempDir, "reader_using.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using (var reader = new ExcelReader(file))
        {
            var sheets = reader.GetSheets();
            Assert.Single(sheets);
        }
    }

    [Fact]
    public async Task ExcelReader_DisposeAsync_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "reader_async_dispose.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        await reader.DisposeAsync();
        Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
    }

    [Fact]
    public async Task ExcelReader_DisposeAsync_MultipleTimes_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "reader_async_multi_dispose.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        await reader.DisposeAsync();
        await reader.DisposeAsync();
        Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
    }

    [Fact]
    public async Task ExcelReader_AccessAfterDisposeAsync_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "reader_after_async_dispose.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        await reader.DisposeAsync();

        Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheet<TestModels.SimpleModel>().ToList());
        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheetAsDictionary().ToList());
        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheetAsArray().ToList());
    }

    [Fact]
    public async Task ExcelReader_AwaitUsing_ShouldDisposeCorrectly()
    {
        var file = Path.Combine(_tempDir, "reader_await_using.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        await using (reader)
        {
            var sheets = reader.GetSheets();
            Assert.Single(sheets);
        }
        Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
    }

    [Fact]
    public void ExcelReader_LeaveOpen_True_ShouldKeepStreamOpen()
    {
        var ms = new MemoryStream();
        Excel.SaveAs(ms, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        ms.Position = 0;

        using (var reader = new ExcelReader(ms, leaveOpen: true))
        {
            var sheets = reader.GetSheets();
        }

        Assert.True(ms.CanRead);
        ms.Dispose();
    }

    [Fact]
    public void ExcelReader_LeaveOpen_False_ShouldCloseStream()
    {
        var ms = new MemoryStream();
        Excel.SaveAs(ms, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        ms.Position = 0;

        using (var reader = new ExcelReader(ms, leaveOpen: false))
        {
            var sheets = reader.GetSheets();
        }

        Assert.False(ms.CanRead);
    }

    #endregion

    #region ExcelWriter Dispose 测试

    [Fact]
    public void ExcelWriter_Dispose_BeforeComplete_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "writer_dispose_no_complete.xlsx");
        var writer = new ExcelWriter(file);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        writer.Dispose();
    }

    [Fact]
    public void ExcelWriter_Dispose_MultipleTimes_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "writer_multi_dispose.xlsx");
        var writer = new ExcelWriter(file);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        writer.Complete();
        writer.Dispose();
        writer.Dispose();
        writer.Dispose();
    }

    [Fact]
    public void ExcelWriter_AccessAfterDispose_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "writer_after_dispose.xlsx");
        var writer = new ExcelWriter(file);
        writer.Dispose();

        Assert.Throws<ObjectDisposedException>(() =>
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }));
    }

    [Fact]
    public void ExcelWriter_CompleteAfterDispose_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "writer_complete_after_dispose.xlsx");
        var writer = new ExcelWriter(file);
        writer.Dispose();

        Assert.Throws<ObjectDisposedException>(() => writer.Complete());
    }

    [Fact]
    public void ExcelWriter_WriteAfterComplete_ShouldThrowInvalidOperationException()
    {
        var file = Path.Combine(_tempDir, "writer_after_complete.xlsx");
        var writer = new ExcelWriter(file);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        writer.Complete();

        Assert.Throws<InvalidOperationException>(() =>
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 2, Name = "B", Age = 20 } }));
    }

    [Fact]
    public void ExcelWriter_CompleteTwice_ShouldThrowInvalidOperationException()
    {
        var file = Path.Combine(_tempDir, "writer_double_complete.xlsx");
        var writer = new ExcelWriter(file);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        writer.Complete();

        Assert.Throws<InvalidOperationException>(() => writer.Complete());
    }

    [Fact]
    public async Task ExcelWriter_DisposeAsync_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "writer_async_dispose.xlsx");
        var writer = new ExcelWriter(file);
        await writer.WriteSheetAsync(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        writer.Dispose();
    }

    [Fact]
    public async Task ExcelWriter_DisposeAsync_MultipleTimes_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "writer_async_multi_dispose.xlsx");
        var writer = new ExcelWriter(file);
        await writer.WriteSheetAsync(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        await writer.CompleteAsync();
        writer.Dispose();
        writer.Dispose();
    }

    [Fact]
    public async Task ExcelWriter_WriteAfterCompleteAsync_ShouldThrowInvalidOperationException()
    {
        var file = Path.Combine(_tempDir, "writer_async_after_complete.xlsx");
        var writer = new ExcelWriter(file);
        await writer.WriteSheetAsync(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        await writer.CompleteAsync();

        await Assert.ThrowsAsync<InvalidOperationException>(async () =>
            await writer.WriteSheetAsync(new[] { new TestModels.SimpleModel { Id = 2, Name = "B", Age = 20 } }));
    }

    [Fact]
    public async Task ExcelWriter_CompleteAsyncTwice_ShouldThrowInvalidOperationException()
    {
        var file = Path.Combine(_tempDir, "writer_async_double_complete.xlsx");
        var writer = new ExcelWriter(file);
        await writer.WriteSheetAsync(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        await writer.CompleteAsync();

        await Assert.ThrowsAsync<InvalidOperationException>(async () => await writer.CompleteAsync());
    }

    [Fact]
    public void ExcelWriter_LeaveOpen_True_ShouldKeepStreamOpen()
    {
        var ms = new MemoryStream();
        var writer = new ExcelWriter(ms, leaveOpen: true);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        writer.Complete();
        writer.Dispose();

        Assert.True(ms.CanWrite);
        ms.Dispose();
    }

    [Fact]
    public void ExcelWriter_LeaveOpen_False_ShouldCloseStream()
    {
        var ms = new MemoryStream();
        var writer = new ExcelWriter(ms, leaveOpen: false);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        writer.Complete();
        writer.Dispose();

        Assert.False(ms.CanWrite);
    }

    #endregion

    #region ExcelWriter Complete 状态验证

    [Fact]
    public void ExcelWriter_Complete_ShouldWriteValidFile()
    {
        var file = Path.Combine(_tempDir, "complete_valid.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Complete", Age = 99 },
        };

        using (var writer = new ExcelWriter(file))
        {
            writer.WriteSheet(data, "TestSheet");
            writer.Complete();
        }

        Assert.True(File.Exists(file));
        var result = Excel.Query<TestModels.SimpleModel>(file, "TestSheet").ToList();
        Assert.Single(result);
        Assert.Equal("Complete", result[0].Name);
    }

    [Fact]
    public async Task ExcelWriter_CompleteAsync_ShouldWriteValidFile()
    {
        var file = Path.Combine(_tempDir, "complete_async_valid.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "AsyncComplete", Age = 88 },
        };

        using (var writer = new ExcelWriter(file))
        {
            await writer.WriteSheetAsync(data, "AsyncSheet");
            await writer.CompleteAsync();
        }

        Assert.True(File.Exists(file));
        var result = Excel.Query<TestModels.SimpleModel>(file, "AsyncSheet").ToList();
        Assert.Single(result);
        Assert.Equal("AsyncComplete", result[0].Name);
    }

    [Fact]
    public void ExcelWriter_Complete_WithMultipleSheets_ShouldWriteAllSheets()
    {
        var file = Path.Combine(_tempDir, "complete_multi.xlsx");

        using (var writer = new ExcelWriter(file))
        {
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }, "S1");
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 2, Name = "B", Age = 20 } }, "S2");
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 3, Name = "C", Age = 30 } }, "S3");
            writer.Complete();
        }

        var sheets = Excel.GetSheets(file);
        Assert.Equal(3, sheets.Count);
    }

    [Fact]
    public void ExcelWriter_Complete_WithDictionaryAndEntitySheets_ShouldWriteAllSheets()
    {
        var file = Path.Combine(_tempDir, "complete_mixed.xlsx");

        using (var writer = new ExcelWriter(file))
        {
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "Entity", Age = 10 } }, "EntitySheet");
            writer.WriteSheet(
                new List<IDictionary<string, object?>> { new Dictionary<string, object?> { ["Key"] = "Dict" } },
                "DictSheet");
            writer.Complete();
        }

        var sheets = Excel.GetSheets(file);
        Assert.Equal(2, sheets.Count);

        var entityData = Excel.Query<TestModels.SimpleModel>(file, "EntitySheet").ToList();
        Assert.Single(entityData);

        var dictData = Excel.QueryAsDictionary(file, "DictSheet").ToList();
        Assert.Single(dictData);
    }

    #endregion

    #region Excel.CreateWriter / CreateReader 工厂方法

    [Fact]
    public void CreateWriter_ShouldReturnExcelWriter()
    {
        var file = Path.Combine(_tempDir, "factory_writer.xlsx");
        using var writer = Excel.CreateWriter(file);
        Assert.NotNull(writer);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "Factory", Age = 1 } });
        writer.Complete();
    }

    [Fact]
    public void CreateWriter_Stream_ShouldReturnExcelWriter()
    {
        var ms = new MemoryStream();
        using var writer = Excel.CreateWriter(ms);
        Assert.NotNull(writer);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "Stream", Age = 1 } });
        writer.Complete();
    }

    [Fact]
    public void CreateReader_ShouldReturnExcelReader()
    {
        var file = Path.Combine(_tempDir, "factory_reader.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "Read", Age = 1 } });

        using var reader = Excel.CreateReader(file);
        Assert.NotNull(reader);
        var sheets = reader.GetSheets();
        Assert.Single(sheets);
    }

    [Fact]
    public void CreateReader_Stream_ShouldReturnExcelReader()
    {
        var ms = new MemoryStream();
        Excel.SaveAs(ms, new[] { new TestModels.SimpleModel { Id = 1, Name = "StreamRead", Age = 1 } });
        ms.Position = 0;

        using var reader = Excel.CreateReader(ms);
        Assert.NotNull(reader);
        var sheets = reader.GetSheets();
        Assert.Single(sheets);
    }

    #endregion

    #region IExcelReader / IExcelWriter 接口

    [Fact]
    public void IExcelReader_Cast_ShouldWork()
    {
        var file = Path.Combine(_tempDir, "interface_reader.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "Interface", Age = 1 } });

        IExcelReader reader = new ExcelReader(file);
        var sheets = reader.GetSheets();
        Assert.Single(sheets);
        reader.Dispose();
    }

    [Fact]
    public void IExcelWriter_Cast_ShouldWork()
    {
        var file = Path.Combine(_tempDir, "interface_writer.xlsx");
        IExcelWriter writer = new ExcelWriter(file);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "Interface", Age = 1 } });
        writer.Complete();
        writer.Dispose();
    }

    #endregion

    #region 文件不存在异常

    [Fact]
    public void ExcelReader_NonExistentFile_ShouldThrowFileNotFoundException()
    {
        Assert.Throws<FileNotFoundException>(() => new ExcelReader("non_existent_file.xlsx"));
    }

    [Fact]
    public void Excel_Query_NonExistentFile_ShouldThrowFileNotFoundException()
    {
        Assert.Throws<FileNotFoundException>(() =>
            Excel.Query<TestModels.SimpleModel>("non_existent_file.xlsx").ToList());
    }

    [Fact]
    public void Excel_GetSheets_NonExistentFile_ShouldThrowFileNotFoundException()
    {
        Assert.Throws<FileNotFoundException>(() => Excel.GetSheets("non_existent_file.xlsx"));
    }

    [Fact]
    public void Excel_QueryAsDictionary_NonExistentFile_ShouldThrowFileNotFoundException()
    {
        Assert.Throws<FileNotFoundException>(() =>
            Excel.QueryAsDictionary("non_existent_file.xlsx").ToList());
    }

    #endregion

    #region 无效 Sheet 名称

    [Fact]
    public void ExcelReader_InvalidSheetName_ShouldThrowArgumentException()
    {
        var file = Path.Combine(_tempDir, "invalid_sheet.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var reader = new ExcelReader(file);
        Assert.Throws<ArgumentException>(() =>
            reader.ReadSheet<TestModels.SimpleModel>("NonExistentSheet").ToList());
    }

    [Fact]
    public void ExcelReader_InvalidSheetName_Dictionary_ShouldThrowArgumentException()
    {
        var file = Path.Combine(_tempDir, "invalid_sheet_dict.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var reader = new ExcelReader(file);
        Assert.Throws<ArgumentException>(() =>
            reader.ReadSheetAsDictionary("NonExistentSheet").ToList());
    }

    [Fact]
    public void ExcelReader_InvalidSheetName_Array_ShouldThrowArgumentException()
    {
        var file = Path.Combine(_tempDir, "invalid_sheet_array.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var reader = new ExcelReader(file);
        Assert.Throws<ArgumentException>(() =>
            reader.ReadSheetAsArray("NonExistentSheet").ToList());
    }

    #endregion

    #region 空流异常

    [Fact]
    public void ExcelReader_EmptyStream_ShouldThrowInvalidDataException()
    {
        var ms = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => new ExcelReader(ms));
    }

    #endregion

    #region Null 参数异常

    [Fact]
    public void Excel_SaveAs_NullPath_ShouldThrowArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() =>
            Excel.SaveAs((string)null!, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }));
    }

    [Fact]
    public void Excel_SaveAs_NullStream_ShouldThrowArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() =>
            Excel.SaveAs((Stream)null!, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }));
    }

    [Fact]
    public void ExcelWriter_NullPath_ShouldThrowArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => new ExcelWriter((string)null!));
    }

    [Fact]
    public void ExcelWriter_NullStream_ShouldThrowArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => new ExcelWriter((Stream)null!));
    }

    [Fact]
    public void ExcelReader_NullPath_ShouldThrowArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => new ExcelReader((string)null!));
    }

    [Fact]
    public void ExcelReader_NullStream_ShouldThrowArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => new ExcelReader((Stream)null!));
    }

    #endregion
}
