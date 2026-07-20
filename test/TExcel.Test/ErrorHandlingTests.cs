//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

namespace TExcel.Test;

public class ErrorHandlingTests : IDisposable
{
    private readonly string _testDirectory;

    public ErrorHandlingTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelErrorTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        for (int i = 0; i < 3; i++)
        {
            try
            {
                if (Directory.Exists(_testDirectory))
                    Directory.Delete(_testDirectory, true);
                break;
            }
            catch (IOException)
            {
                Thread.Sleep(100);
            }
        }
    }

    #region 参数验证测试

    [Fact]
    public void SaveAs_NullPath_ShouldThrow()
    {
        Assert.Throws<ArgumentNullException>(() => Excel.SaveAs<TestModels.SimpleModel>((string)null!, new List<TestModels.SimpleModel>()));
    }

    [Fact]
    public void SaveAs_NullData_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "test.xlsx");
        Assert.Throws<ArgumentNullException>(() => Excel.SaveAs<TestModels.SimpleModel>(filePath, null!));
    }

    [Fact]
    public void Query_NullPath_ShouldThrow()
    {
        Assert.Throws<ArgumentNullException>(() => Excel.Query<TestModels.SimpleModel>((string)null!).ToList());
    }

    [Fact]
    public void QueryAsDictionary_NullPath_ShouldThrow()
    {
        Assert.Throws<ArgumentNullException>(() => Excel.QueryAsDictionary((string)null!).ToList());
    }

    [Fact]
    public void GetSheets_NullPath_ShouldThrow()
    {
        Assert.Throws<ArgumentNullException>(() => Excel.GetSheets((string)null!));
    }

    [Fact]
    public void CreateWriter_NullPath_ShouldThrow()
    {
        Assert.Throws<ArgumentNullException>(() => Excel.CreateWriter(null!));
    }

    [Fact]
    public void CreateReader_NullPath_ShouldThrow()
    {
        Assert.Throws<ArgumentNullException>(() => Excel.CreateReader((string)null!));
    }

    #endregion

    #region 文件不存在测试

    [Fact]
    public void Query_FileNotExists_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "not_exists.xlsx");
        Assert.Throws<FileNotFoundException>(() => Excel.Query<TestModels.SimpleModel>(filePath).ToList());
    }

    [Fact]
    public void QueryAsDictionary_FileNotExists_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "not_exists.xlsx");
        Assert.Throws<FileNotFoundException>(() => Excel.QueryAsDictionary(filePath).ToList());
    }

    [Fact]
    public void GetSheets_FileNotExists_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "not_exists.xlsx");
        Assert.Throws<FileNotFoundException>(() => Excel.GetSheets(filePath));
    }

    [Fact]
    public void CreateReader_FileNotExists_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "not_exists.xlsx");
        Assert.Throws<FileNotFoundException>(() => Excel.CreateReader(filePath));
    }

    #endregion

    #region 无效文件格式测试

    [Fact]
    public void Query_InvalidExcelFile_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "invalid.xlsx");
        File.WriteAllText(filePath, "This is not an Excel file");

        Assert.Throws<InvalidDataException>(() => Excel.Query<TestModels.SimpleModel>(filePath).ToList());
    }

    [Fact]
    public void QueryAsDictionary_InvalidExcelFile_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "invalid_dict.xlsx");
        File.WriteAllText(filePath, "Not an Excel file content");

        Assert.Throws<InvalidDataException>(() => Excel.QueryAsDictionary(filePath).ToList());
    }

    [Fact]
    public void GetSheets_InvalidExcelFile_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "invalid_sheets.xlsx");
        File.WriteAllText(filePath, "Random content");

        Assert.Throws<InvalidDataException>(() => Excel.GetSheets(filePath));
    }

    [Fact]
    public void Query_EmptyFile_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "empty_file.xlsx");
        File.WriteAllText(filePath, "");

        Assert.Throws<InvalidDataException>(() => Excel.Query<TestModels.SimpleModel>(filePath).ToList());
    }

    #endregion

    #region Sheet 不存在测试

    [Fact]
    public void Query_NonExistentSheet_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "test.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 }
        };
        Excel.SaveAs(filePath, data);

        Assert.Throws<ArgumentException>(() => Excel.Query<TestModels.SimpleModel>(filePath, "NonExistent").ToList());
    }

    [Fact]
    public void QueryAsDictionary_NonExistentSheet_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "test.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 }
        };
        Excel.SaveAs(filePath, data);

        Assert.Throws<ArgumentException>(() => Excel.QueryAsDictionary(filePath, "NonExistent").ToList());
    }

    #endregion

    #region Writer 状态测试

    [Fact]
    public void WriteSheet_AfterComplete_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "exception.xlsx");
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };

        var writer = Excel.CreateWriter(filePath);
        writer.WriteSheet(data);
        writer.Complete();

        Assert.Throws<InvalidOperationException>(() => writer.WriteSheet(data));
        writer.Dispose();
    }

    [Fact]
    public void WriteSheet_AfterDispose_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "disposed.xlsx");
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };

        var writer = Excel.CreateWriter(filePath);
        writer.WriteSheet(data);
        writer.Dispose();

        Assert.Throws<ObjectDisposedException>(() => writer.WriteSheet(data));
    }

    [Fact]
    public void Complete_AfterDispose_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "disposed_complete.xlsx");
        var writer = Excel.CreateWriter(filePath);
        writer.Dispose();

        Assert.Throws<ObjectDisposedException>(() => writer.Complete());
    }

    [Fact]
    public async Task WriteSheet_AfterCompleteAsync_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "async_complete.xlsx");
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };

        var writer = Excel.CreateWriter(filePath);
        writer.WriteSheet(data);
        await writer.CompleteAsync();
        writer.Dispose();

        Assert.Throws<ObjectDisposedException>(() => writer.WriteSheet(data));
    }

    #endregion

    #region Reader 状态测试

    [Fact]
    public void ReadSheet_AfterDispose_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "reader_disposed.xlsx");
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };
        Excel.SaveAs(filePath, data);

        var reader = Excel.CreateReader(filePath);
        reader.Dispose();

        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheet<TestModels.SimpleModel>().ToList());
    }

    [Fact]
    public void GetSheets_AfterDispose_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "reader_sheets_disposed.xlsx");
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };
        Excel.SaveAs(filePath, data);

        var reader = Excel.CreateReader(filePath);
        reader.Dispose();

        Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
    }

    #endregion

    #region 类型转换错误测试

    [Fact]
    public void Query_TypeConversionError_ShouldUseDefault()
    {
        var filePath = Path.Combine(_testDirectory, "conversion_error.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = "NotANumber" },
            new() { ["IntValue"] = "123" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(0, result[0].IntValue);
        Assert.Equal(123, result[1].IntValue);
    }

    [Fact]
    public void Query_InvalidDateTime_ShouldUseDefault()
    {
        var filePath = Path.Combine(_testDirectory, "invalid_datetime.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = 1, ["DateTimeValue"] = "InvalidDate" },
            new() { ["IntValue"] = 2, ["DateTimeValue"] = "2024-06-15" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(DateTime.MinValue, result[0].DateTimeValue);
        Assert.NotEqual(DateTime.MinValue, result[1].DateTimeValue);
    }

    [Fact]
    public void Query_InvalidGuid_ShouldUseDefault()
    {
        var filePath = Path.Combine(_testDirectory, "invalid_guid.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = 1, ["GuidValue"] = "NotAGuid" },
            new() { ["IntValue"] = 2, ["GuidValue"] = Guid.NewGuid().ToString() }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(Guid.Empty, result[0].GuidValue);
        Assert.NotEqual(Guid.Empty, result[1].GuidValue);
    }

    #endregion

    #region 流操作错误测试

    [Fact]
    public void SaveAs_ClosedStream_ShouldThrow()
    {
        var memoryStream = new MemoryStream();
        memoryStream.Close();

        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };
        Assert.Throws<ArgumentException>(() => Excel.SaveAs(memoryStream, data));
    }

    [Fact]
    public void Query_ClosedStream_ShouldThrow()
    {
        var memoryStream = new MemoryStream();
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };

        using (var writer = new ExcelWriter(memoryStream, leaveOpen: true))
        {
            writer.WriteSheet(data);
            writer.Complete();
        }

        memoryStream.Close();
        Assert.Throws<ArgumentException>(() => Excel.Query<TestModels.SimpleModel>(memoryStream).ToList());
    }

    [Fact]
    public void SaveAs_NonWritableStream_ShouldThrow()
    {
        var memoryStream = new MemoryStream(new byte[100], false);

        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };
        Assert.Throws<ArgumentException>(() => Excel.SaveAs(memoryStream, data));
    }

    #endregion

    #region 边缘情况测试

    [Fact]
    public void Query_EmptySheet_ShouldReturnEmpty()
    {
        var filePath = Path.Combine(_testDirectory, "empty_sheet.xlsx");
        var data = new List<TestModels.SimpleModel>();
        Excel.SaveAs(filePath, data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Empty(result);
    }

    [Fact]
    public void Query_SheetWithOnlyHeader_ShouldReturnEmpty()
    {
        var filePath = Path.Combine(_testDirectory, "header_only.xlsx");
        var data = new List<TestModels.SimpleModel>();
        Excel.SaveAs(filePath, data, printHeader: true);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Empty(result);
    }

    [Fact]
    public void Query_SheetWithoutHeader_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "no_header.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 }
        };
        Excel.SaveAs(filePath, data, printHeader: false);

        var result = Excel.Query<TestModels.SimpleModel>(filePath, hasHeader: false).ToList();
        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
    }

    [Fact]
    public void SaveAs_OverwriteExistingFile_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "overwrite.xlsx");

        var data1 = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "First", Age = 20 }
        };
        Excel.SaveAs(filePath, data1);

        var data2 = new List<TestModels.SimpleModel>
        {
            new() { Id = 2, Name = "Second", Age = 30 }
        };
        Excel.SaveAs(filePath, data2);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Single(result);
        Assert.Equal(2, result[0].Id);
        Assert.Equal("Second", result[0].Name);
    }

    [Fact]
    public void Query_MissingColumns_ShouldUseDefault()
    {
        var filePath = Path.Combine(_testDirectory, "missing_columns.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Id"] = 1, ["Name"] = null, ["Age"] = null },
            new() { ["Id"] = 2, ["Name"] = "Test", ["Age"] = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(1, result[0].Id);
        Assert.Equal(string.Empty, result[0].Name);
        Assert.Equal(0, result[0].Age);

        Assert.Equal(2, result[1].Id);
        Assert.Equal("Test", result[1].Name);
        Assert.Equal(0, result[1].Age);
    }

    [Fact]
    public void Query_ExtraColumns_ShouldIgnore()
    {
        var filePath = Path.Combine(_testDirectory, "extra_columns.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Id"] = 1, ["Name"] = "Test", ["Age"] = 20, ["ExtraColumn"] = "Extra" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("Test", result[0].Name);
        Assert.Equal(20, result[0].Age);
    }

    #endregion

    #region 特殊路径测试

    [Fact]
    public void SaveAs_PathWithSpaces_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "path with spaces", "file with spaces.xlsx");
        Directory.CreateDirectory(Path.GetDirectoryName(filePath)!);

        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
    }

    [Fact]
    public void SaveAs_PathWithChineseCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "中文目录", "中文文件.xlsx");
        Directory.CreateDirectory(Path.GetDirectoryName(filePath)!);

        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "测试", Age = 20 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("测试", result[0].Name);
    }

    [Fact]
    public void SaveAs_RelativePath_ShouldWork()
    {
        var relativePath = Path.Combine("test_relative", "relative.xlsx");
        var fullPath = Path.GetFullPath(relativePath);
        Directory.CreateDirectory(Path.GetDirectoryName(fullPath)!);

        try
        {
            var data = new List<TestModels.SimpleModel>
            {
                new() { Id = 1, Name = "Test", Age = 20 }
            };

            Excel.SaveAs(relativePath, data);
            var result = Excel.Query<TestModels.SimpleModel>(relativePath).ToList();

            Assert.Single(result);
            Assert.Equal(1, result[0].Id);
        }
        finally
        {
            if (Directory.Exists(Path.GetDirectoryName(fullPath)))
                Directory.Delete(Path.GetDirectoryName(fullPath)!, true);
        }
    }

    #endregion

    #region 并发访问测试

    [Fact]
    public async Task MultipleReaders_SameFile_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "concurrent_read.xlsx");
        var data = Enumerable.Range(0, 100)
            .Select(i => new TestModels.SimpleModel { Id = i, Name = $"Name{i}", Age = i })
            .ToList();
        Excel.SaveAs(filePath, data);

        var tasks = Enumerable.Range(0, 5)
            .Select(_ => Task.Run(() => Excel.Query<TestModels.SimpleModel>(filePath).ToList()))
            .ToArray();

        var results = await Task.WhenAll(tasks);

        foreach (var result in results)
        {
            Assert.Equal(100, result.Count);
        }
    }

    #endregion
}
