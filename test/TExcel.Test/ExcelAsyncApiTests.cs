//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

namespace TUtility.Excel.Test;

public class ExcelAsyncApiTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), $"ExcelAsyncApiTests_{Guid.NewGuid():N}");

    public ExcelAsyncApiTests()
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

    #region SaveAsAsync - 实体列表

    [Fact]
    public async Task SaveAsAsync_EntityList_ToFile_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "async_entity_list.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Alice", Age = 30 },
            new() { Id = 2, Name = "Bob", Age = 25 },
        };

        await Excel.SaveAsAsync(file, data, "Users");

        var result = Excel.Query<TestModels.SimpleModel>(file, "Users").ToList();
        Assert.Equal(2, result.Count);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("Alice", result[0].Name);
        Assert.Equal(30, result[0].Age);
    }

    [Fact]
    public async Task SaveAsAsync_EntityList_ToStream_ShouldSucceed()
    {
        var ms = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 10, Name = "Stream", Age = 40 },
        };

        await Excel.SaveAsAsync(ms, data, "StreamSheet");
        ms.Position = 0;

        var result = Excel.Query<TestModels.SimpleModel>(ms, "StreamSheet").ToList();
        Assert.Single(result);
        Assert.Equal(10, result[0].Id);
    }

    [Fact]
    public async Task SaveAsAsync_EntityList_WithCancellationToken_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "async_cancel.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 },
        };

        using var cts = new CancellationTokenSource();
        await Excel.SaveAsAsync(file, data, cancellationToken: cts.Token);

        var result = Excel.Query<TestModels.SimpleModel>(file).ToList();
        Assert.Single(result);
    }

    [Fact]
    public async Task SaveAsAsync_EntityList_NoHeader_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "async_no_header.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "A", Age = 10 },
            new() { Id = 2, Name = "B", Age = 20 },
        };

        await Excel.SaveAsAsync(file, data, printHeader: false);

        var result = Excel.Query<TestModels.SimpleModel>(file, hasHeader: false).ToList();
        Assert.Equal(2, result.Count);
    }

    #endregion

    #region SaveAsAsync - 字典列表

    [Fact]
    public async Task SaveAsAsync_DictionaryList_ToFile_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "async_dict_list.xlsx");
        var data = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["Name"] = "Alice", ["Score"] = 95.5 },
            new Dictionary<string, object?> { ["Name"] = "Bob", ["Score"] = 88.0 },
        };

        await Excel.SaveAsAsync(file, data, "Scores");

        var result = Excel.QueryAsDictionary(file, "Scores").ToList();
        Assert.Equal(2, result.Count);
        Assert.Equal("Alice", result[0]["Name"]?.ToString());
    }

    [Fact]
    public async Task SaveAsAsync_DictionaryList_ToStream_ShouldSucceed()
    {
        var ms = new MemoryStream();
        var data = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["Key"] = "Value1" },
        };

        await Excel.SaveAsAsync(ms, data);
        ms.Position = 0;

        var result = Excel.QueryAsDictionary(ms).ToList();
        Assert.Single(result);
    }

    #endregion

    #region SaveAsAsync - 多列数据

    [Fact]
    public async Task SaveAsAsync_Columns_ToFile_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "async_columns.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["X"] = new object?[] { 1, 2, 3 },
            ["Y"] = new object?[] { 10, 20, 30 },
        };

        await Excel.SaveAsAsync(file, columns, "Data");

        var result = Excel.QueryAsDictionary(file, "Data").ToList();
        Assert.Equal(3, result.Count);
    }

    [Fact]
    public async Task SaveAsAsync_Columns_ToStream_ShouldSucceed()
    {
        var ms = new MemoryStream();
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["A"] = new object?[] { "a1", "a2" },
            ["B"] = new object?[] { "b1", "b2" },
        };

        await Excel.SaveAsAsync(ms, columns);
        ms.Position = 0;

        var result = Excel.QueryAsDictionary(ms).ToList();
        Assert.Equal(2, result.Count);
    }

    #endregion

    #region QueryAsync - 实体列表

    [Fact]
    public async Task QueryAsync_FromFile_ShouldReturnCorrectData()
    {
        var file = Path.Combine(_tempDir, "async_query.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "One", Age = 10 },
            new() { Id = 2, Name = "Two", Age = 20 },
            new() { Id = 3, Name = "Three", Age = 30 },
        };

        await Excel.SaveAsAsync(file, data);

        var result = new List<TestModels.SimpleModel>();
        await foreach (var item in Excel.QueryAsync<TestModels.SimpleModel>(file))
        {
            result.Add(item);
        }

        Assert.Equal(3, result.Count);
        Assert.Equal("One", result[0].Name);
        Assert.Equal("Three", result[2].Name);
    }

    [Fact]
    public async Task QueryAsync_FromStream_ShouldReturnCorrectData()
    {
        var ms = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 5, Name = "Five", Age = 50 },
        };

        await Excel.SaveAsAsync(ms, data);
        ms.Position = 0;

        var result = new List<TestModels.SimpleModel>();
        await foreach (var item in Excel.QueryAsync<TestModels.SimpleModel>(ms))
        {
            result.Add(item);
        }

        Assert.Single(result);
        Assert.Equal(5, result[0].Id);
    }

    [Fact]
    public async Task QueryAsync_WithCancellationToken_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "async_query_cancel.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 1 },
        };

        await Excel.SaveAsAsync(file, data);

        using var cts = new CancellationTokenSource();
        var result = new List<TestModels.SimpleModel>();
        await foreach (var item in Excel.QueryAsync<TestModels.SimpleModel>(file, cancellationToken: cts.Token))
        {
            result.Add(item);
        }

        Assert.Single(result);
    }

    [Fact]
    public async Task QueryAsync_NoHeader_ShouldReturnCorrectData()
    {
        var file = Path.Combine(_tempDir, "async_query_noheader.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "A", Age = 10 },
        };

        await Excel.SaveAsAsync(file, data, printHeader: false);

        var result = new List<TestModels.SimpleModel>();
        await foreach (var item in Excel.QueryAsync<TestModels.SimpleModel>(file, hasHeader: false))
        {
            result.Add(item);
        }

        Assert.Single(result);
    }

    #endregion

    #region QueryAsDictionaryAsync

    [Fact]
    public async Task QueryAsDictionaryAsync_FromFile_ShouldReturnCorrectData()
    {
        var file = Path.Combine(_tempDir, "async_dict_query.xlsx");
        var data = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["Col1"] = "Val1", ["Col2"] = 100 },
            new Dictionary<string, object?> { ["Col1"] = "Val2", ["Col2"] = 200 },
        };

        await Excel.SaveAsAsync(file, data);

        var result = new List<IDictionary<string, object?>>();
        await foreach (var item in Excel.QueryAsDictionaryAsync(file))
        {
            result.Add(item);
        }

        Assert.Equal(2, result.Count);
        Assert.Equal("Val1", result[0]["Col1"]?.ToString());
    }

    [Fact]
    public async Task QueryAsDictionaryAsync_FromStream_ShouldReturnCorrectData()
    {
        var ms = new MemoryStream();
        var data = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["X"] = "Y" },
        };

        await Excel.SaveAsAsync(ms, data);
        ms.Position = 0;

        var result = new List<IDictionary<string, object?>>();
        await foreach (var item in Excel.QueryAsDictionaryAsync(ms))
        {
            result.Add(item);
        }

        Assert.Single(result);
    }

    [Fact]
    public async Task QueryAsDictionaryAsync_NoHeader_ShouldUseColumnIndexAsKey()
    {
        var file = Path.Combine(_tempDir, "async_dict_noheader.xlsx");
        var data = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "1", ["B"] = "2" },
        };

        await Excel.SaveAsAsync(file, data);

        var result = new List<IDictionary<string, object?>>();
        await foreach (var item in Excel.QueryAsDictionaryAsync(file, hasHeader: false))
        {
            result.Add(item);
        }

        Assert.Equal(2, result.Count);
    }

    #endregion

    #region GetSheetsAsync

    [Fact]
    public async Task GetSheetsAsync_FromFile_ShouldReturnSheetList()
    {
        var file = Path.Combine(_tempDir, "async_sheets.xlsx");
        using (var writer = new ExcelWriter(file))
        {
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }, "SheetA");
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 2, Name = "B", Age = 20 } }, "SheetB");
            writer.Complete();
        }

        var sheets = await Excel.GetSheetsAsync(file);
        Assert.Equal(2, sheets.Count);
        Assert.Equal("SheetA", sheets[0].Name);
        Assert.Equal("SheetB", sheets[1].Name);
    }

    [Fact]
    public async Task GetSheetsAsync_FromStream_ShouldReturnSheetList()
    {
        var ms = new MemoryStream();
        using (var writer = new ExcelWriter(ms, leaveOpen: true))
        {
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }, "OnlySheet");
            writer.Complete();
        }

        ms.Position = 0;
        var sheets = await Excel.GetSheetsAsync(ms);
        Assert.Single(sheets);
        Assert.Equal("OnlySheet", sheets[0].Name);
    }

    #endregion

    #region ExcelReader Async APIs

    [Fact]
    public async Task ExcelReader_ReadSheetAsync_ShouldReturnAllRows()
    {
        var file = Path.Combine(_tempDir, "reader_async.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new()
            {
                IntValue = 42, LongValue = 123456789L, ShortValue = 100, ByteValue = 255,
                DoubleValue = 3.14, FloatValue = 2.71f, DecimalValue = 99.99m,
                BoolValue = true, DateTimeValue = new DateTime(2024, 1, 1),
                DateTimeOffsetValue = new DateTimeOffset(2024, 6, 15, 10, 30, 0, TimeSpan.FromHours(8)),
                GuidValue = Guid.Parse("12345678-1234-1234-1234-123456789abc"),
                StringValue = "Hello", NullableInt = null, NullableDouble = 1.5
            },
        };

        await Excel.SaveAsAsync(file, data);

        using var reader = new ExcelReader(file);
        var result = new List<TestModels.AllTypesModel>();
        await foreach (var item in reader.ReadSheetAsync<TestModels.AllTypesModel>())
        {
            result.Add(item);
        }

        Assert.Single(result);
        Assert.Equal(42, result[0].IntValue);
        Assert.Equal(123456789L, result[0].LongValue);
        Assert.Equal(3.14, result[0].DoubleValue, 0.001);
        Assert.True(result[0].BoolValue);
    }

    [Fact]
    public async Task ExcelReader_ReadSheetAsDictionaryAsync_ShouldReturnAllRows()
    {
        var file = Path.Combine(_tempDir, "reader_dict_async.xlsx");
        var data = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["Name"] = "Test", ["Value"] = 123 },
        };

        await Excel.SaveAsAsync(file, data);

        using var reader = new ExcelReader(file);
        var result = new List<IDictionary<string, object?>>();
        await foreach (var item in reader.ReadSheetAsDictionaryAsync())
        {
            result.Add(item);
        }

        Assert.Single(result);
        Assert.Equal("Test", result[0]["Name"]?.ToString());
    }

    [Fact]
    public async Task ExcelReader_ReadSheetAsArrayAsync_ShouldReturnAllRows()
    {
        var file = Path.Combine(_tempDir, "reader_array_async.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "A", Age = 10 },
            new() { Id = 2, Name = "B", Age = 20 },
        };

        await Excel.SaveAsAsync(file, data);

        using var reader = new ExcelReader(file);
        var result = new List<object?[]>();
        await foreach (var row in reader.ReadSheetAsArrayAsync())
        {
            result.Add(row);
        }

        Assert.Equal(2, result.Count);
        Assert.Equal(3, result[0].Length);
    }

    [Fact]
    public async Task ExcelReader_ReadSheetAsync_NamedSheet_ShouldReturnCorrectSheet()
    {
        var file = Path.Combine(_tempDir, "reader_named_async.xlsx");
        using (var writer = new ExcelWriter(file))
        {
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "First", Age = 10 } }, "FirstSheet");
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 2, Name = "Second", Age = 20 } }, "SecondSheet");
            writer.Complete();
        }

        using var reader = new ExcelReader(file);
        var result = new List<TestModels.SimpleModel>();
        await foreach (var item in reader.ReadSheetAsync<TestModels.SimpleModel>("SecondSheet"))
        {
            result.Add(item);
        }

        Assert.Single(result);
        Assert.Equal(2, result[0].Id);
        Assert.Equal("Second", result[0].Name);
    }

    #endregion

    #region ExcelWriter Async APIs

    [Fact]
    public async Task ExcelWriter_WriteSheetAsync_EntityList_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "writer_async_entity.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Async1", Age = 10 },
            new() { Id = 2, Name = "Async2", Age = 20 },
        };

        using (var writer = new ExcelWriter(file))
        {
            await writer.WriteSheetAsync(data, "AsyncSheet");
            await writer.CompleteAsync();
        }

        var result = Excel.Query<TestModels.SimpleModel>(file, "AsyncSheet").ToList();
        Assert.Equal(2, result.Count);
    }

    [Fact]
    public async Task ExcelWriter_WriteSheetAsync_DictionaryList_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "writer_async_dict.xlsx");
        var data = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["Key"] = "AsyncDict", ["Num"] = 42 },
        };

        using (var writer = new ExcelWriter(file))
        {
            await writer.WriteSheetAsync(data, "DictSheet");
            await writer.CompleteAsync();
        }

        var result = Excel.QueryAsDictionary(file, "DictSheet").ToList();
        Assert.Single(result);
        Assert.Equal("AsyncDict", result[0]["Key"]?.ToString());
    }

    [Fact]
    public async Task ExcelWriter_WriteSheetAsync_Columns_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "writer_async_columns.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["Col1"] = new object?[] { 1, 2 },
            ["Col2"] = new object?[] { "A", "B" },
        };

        using (var writer = new ExcelWriter(file))
        {
            await writer.WriteSheetAsync(columns, "ColSheet");
            await writer.CompleteAsync();
        }

        var result = Excel.QueryAsDictionary(file, "ColSheet").ToList();
        Assert.Equal(2, result.Count);
    }

    [Fact]
    public async Task ExcelWriter_WriteSheetAsync_MultipleSheets_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "writer_async_multi.xlsx");

        using (var writer = new ExcelWriter(file))
        {
            await writer.WriteSheetAsync(
                new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }, "Sheet1");
            await writer.WriteSheetAsync(
                new[] { new TestModels.SimpleModel { Id = 2, Name = "B", Age = 20 } }, "Sheet2");
            await writer.WriteSheetAsync(
                new[] { new TestModels.SimpleModel { Id = 3, Name = "C", Age = 30 } }, "Sheet3");
            await writer.CompleteAsync();
        }

        var sheets = Excel.GetSheets(file);
        Assert.Equal(3, sheets.Count);

        var sheet2Data = Excel.Query<TestModels.SimpleModel>(file, "Sheet2").ToList();
        Assert.Single(sheet2Data);
        Assert.Equal("B", sheet2Data[0].Name);
    }

    [Fact]
    public async Task ExcelWriter_WriteSheetAsync_NoHeader_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "writer_async_noheader.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "NoHeader", Age = 99 },
        };

        using (var writer = new ExcelWriter(file))
        {
            await writer.WriteSheetAsync(data, "Data", printHeader: false);
            await writer.CompleteAsync();
        }

        var result = Excel.Query<TestModels.SimpleModel>(file, "Data", hasHeader: false).ToList();
        Assert.Single(result);
    }

    [Fact]
    public async Task ExcelWriter_WriteSheetAsync_ToStream_LeaveOpen_ShouldSucceed()
    {
        var ms = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Stream", Age = 1 },
        };

        using (var writer = new ExcelWriter(ms, leaveOpen: true))
        {
            await writer.WriteSheetAsync(data, "StreamSheet");
            await writer.CompleteAsync();
        }

        Assert.True(ms.Length > 0);
        ms.Position = 0;

        var result = Excel.Query<TestModels.SimpleModel>(ms, "StreamSheet").ToList();
        Assert.Single(result);
    }

    [Fact]
    public async Task ExcelWriter_WriteSheetAsync_WithCancellationToken_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "writer_async_cancel.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Cancel", Age = 1 },
        };

        using var cts = new CancellationTokenSource();
        using (var writer = new ExcelWriter(file))
        {
            await writer.WriteSheetAsync(data, cancellationToken: cts.Token);
            await writer.CompleteAsync();
        }

        var result = Excel.Query<TestModels.SimpleModel>(file).ToList();
        Assert.Single(result);
    }

    #endregion

    #region DateTimeOffset Async Round-trip

    [Fact]
    public async Task DateTimeOffset_AsyncRoundTrip_ShouldPreserveValue()
    {
        var file = Path.Combine(_tempDir, "async_datetimeoffset.xlsx");
        var original = new DateTimeOffset(2024, 6, 15, 10, 30, 0, TimeSpan.FromHours(8));
        var data = new List<TestModels.AllTypesModel>
        {
            new()
            {
                IntValue = 1,
                DateTimeOffsetValue = original,
            },
        };

        await Excel.SaveAsAsync(file, data);

        var result = Excel.Query<TestModels.AllTypesModel>(file).First();
        Assert.Equal(original, result.DateTimeOffsetValue);
    }

    [Fact]
    public async Task DateTimeOffset_AsyncReaderRoundTrip_ShouldPreserveValue()
    {
        var file = Path.Combine(_tempDir, "async_reader_datetimeoffset.xlsx");
        var original = new DateTimeOffset(2025, 3, 20, 14, 0, 0, TimeSpan.FromHours(-5));
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DateTimeOffsetValue = original },
        };

        await Excel.SaveAsAsync(file, data);

        using var reader = new ExcelReader(file);
        var result = await reader.ReadSheetAsync<TestModels.AllTypesModel>().FirstAsync();
        Assert.Equal(original, result.DateTimeOffsetValue);
    }

    #endregion

    #region Multiple Data Types Async Round-trip

    [Fact]
    public async Task AllTypes_AsyncRoundTrip_ShouldPreserveAllValues()
    {
        var file = Path.Combine(_tempDir, "async_alltypes.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new()
            {
                IntValue = 42,
                LongValue = 9876543210L,
                ShortValue = 1234,
                ByteValue = 200,
                DoubleValue = 3.14159265358979,
                FloatValue = 2.71828f,
                DecimalValue = 1234.5678m,
                BoolValue = true,
                DateTimeValue = new DateTime(2024, 12, 25, 15, 30, 45),
                DateTimeOffsetValue = new DateTimeOffset(2024, 6, 15, 10, 30, 0, TimeSpan.FromHours(8)),
                GuidValue = Guid.NewGuid(),
                StringValue = "Async全类型测试",
                NullableInt = 99,
                NullableDouble = null,
            },
        };

        await Excel.SaveAsAsync(file, data);

        var result = Excel.Query<TestModels.AllTypesModel>(file).First();
        Assert.Equal(42, result.IntValue);
        Assert.Equal(9876543210L, result.LongValue);
        Assert.Equal(1234, result.ShortValue);
        Assert.Equal(200, result.ByteValue);
        Assert.Equal(3.14159265358979, result.DoubleValue, 0.0001);
        Assert.Equal(2.71828f, result.FloatValue, 0.001);
        Assert.Equal(1234.5678m, result.DecimalValue);
        Assert.True(result.BoolValue);
        Assert.Equal(new DateTime(2024, 12, 25, 15, 30, 45), result.DateTimeValue);
        Assert.Equal(data[0].DateTimeOffsetValue, result.DateTimeOffsetValue);
        Assert.Equal(data[0].GuidValue, result.GuidValue);
        Assert.Equal("Async全类型测试", result.StringValue);
        Assert.Equal(99, result.NullableInt);
        Assert.Null(result.NullableDouble);
    }

    #endregion

    #region Empty Data Async

    [Fact]
    public async Task SaveAsAsync_EmptyEntityList_ShouldCreateFile()
    {
        var file = Path.Combine(_tempDir, "async_empty_entity.xlsx");
        var data = Array.Empty<TestModels.SimpleModel>();

        await Excel.SaveAsAsync(file, data);

        Assert.True(File.Exists(file));
        var result = Excel.Query<TestModels.SimpleModel>(file).ToList();
        Assert.Empty(result);
    }

    [Fact]
    public async Task SaveAsAsync_EmptyDictionaryList_ShouldCreateFile()
    {
        var file = Path.Combine(_tempDir, "async_empty_dict.xlsx");
        var data = Array.Empty<IDictionary<string, object?>>();

        await Excel.SaveAsAsync(file, data);

        Assert.True(File.Exists(file));
    }

    #endregion

    #region Large Data Async

    [Fact]
    public async Task SaveAsAsync_LargeDataSet_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "async_large.xlsx");
        var data = Enumerable.Range(0, 1000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"Item_{i}",
            Age = i % 100,
        }).ToList();

        await Excel.SaveAsAsync(file, data);

        var result = Excel.Query<TestModels.SimpleModel>(file).ToList();
        Assert.Equal(1000, result.Count);
        Assert.Equal(0, result[0].Id);
        Assert.Equal("Item_0", result[0].Name);
        Assert.Equal(999, result[999].Id);
    }

    #endregion
}
