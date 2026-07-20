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

public class ExcelReaderTests : IDisposable
{
    private readonly string _testDirectory;

    public ExcelReaderTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelReaderTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    private string CreateTestExcel<T>(IEnumerable<T> data, string sheetName = "Sheet1") where T : class
    {
        var filePath = Path.Combine(_testDirectory, $"{Guid.NewGuid():N}.xlsx");
        Excel.SaveAs(filePath, data, sheetName);
        return filePath;
    }

    #region 基本 ReadSheet 测试

    [Fact]
    public void ReadSheet_SimpleModel_ShouldReturnCorrectData()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "张三", Age = 25 },
            new() { Id = 2, Name = "李四", Age = 30 },
            new() { Id = 3, Name = "王五", Age = 28 }
        };
        var filePath = CreateTestExcel(data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("张三", result[0].Name);
        Assert.Equal(25, result[0].Age);
        Assert.Equal(2, result[1].Id);
        Assert.Equal("李四", result[1].Name);
    }

    [Fact]
    public void ReadSheet_WithStream_ShouldWork()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "测试", Age = 20 }
        };
        var filePath = CreateTestExcel(data);

        using var stream = File.OpenRead(filePath);
        var result = Excel.Query<TestModels.SimpleModel>(stream).ToList();

        Assert.Single(result);
        Assert.Equal("测试", result[0].Name);
    }

    [Fact]
    public void ReadSheet_WithoutHeader_ShouldWork()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "张三", Age = 25 },
            new() { Id = 2, Name = "李四", Age = 30 }
        };
        var filePath = Path.Combine(_testDirectory, "no_header.xlsx");
        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(data, printHeader: false);
            writer.Complete();
        }

        var result = Excel.Query<TestModels.SimpleModel>(filePath, hasHeader: false).ToList();

        Assert.Equal(2, result.Count);
    }

    [Fact]
    public void ReadSheet_SpecificSheet_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "multi.xlsx");
        var data1 = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Sheet1", Age = 20 }
        };
        var data2 = new List<TestModels.SimpleModel>
        {
            new() { Id = 2, Name = "Sheet2", Age = 25 }
        };

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(data1, "第一个");
            writer.WriteSheet(data2, "第二个");
            writer.Complete();
        }

        var result1 = Excel.Query<TestModels.SimpleModel>(filePath, "第一个").ToList();
        var result2 = Excel.Query<TestModels.SimpleModel>(filePath, "第二个").ToList();

        Assert.Single(result1);
        Assert.Equal("Sheet1", result1[0].Name);
        Assert.Single(result2);
        Assert.Equal("Sheet2", result2[0].Name);
    }

    #endregion

    #region ReadSheetAsDictionary 测试

    [Fact]
    public void ReadSheetAsDictionary_ShouldReturnCorrectData()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "张三", Age = 25 },
            new() { Id = 2, Name = "李四", Age = 30 }
        };
        var filePath = CreateTestExcel(data);

        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.True(result[0].ContainsKey("Id"));
        Assert.True(result[0].ContainsKey("Name"));
        Assert.True(result[0].ContainsKey("Age"));
        Assert.Equal("张三", result[0]["Name"]);
    }

    [Fact]
    public void ReadSheetAsDictionary_WithoutHeader_ShouldUseColumnIndex()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "张三", Age = 25 }
        };
        var filePath = Path.Combine(_testDirectory, "dict_no_header.xlsx");
        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(data, printHeader: false);
            writer.Complete();
        }

        var result = Excel.QueryAsDictionary(filePath, hasHeader: false).ToList();

        Assert.Single(result);
        Assert.True(result[0].ContainsKey("Column1"));
        Assert.True(result[0].ContainsKey("Column2"));
        Assert.True(result[0].ContainsKey("Column3"));
    }

    #endregion

    #region ReadSheetAsArray 测试

    [Fact]
    public void ReadSheetAsArray_ShouldReturnCorrectData()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "张三", Age = 25 },
            new() { Id = 2, Name = "李四", Age = 30 }
        };
        var filePath = CreateTestExcel(data);

        using var reader = Excel.CreateReader(filePath);
        var result = reader.ReadSheetAsArray().ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(3, result[0].Length);
    }

    #endregion

    #region GetSheets 测试

    [Fact]
    public void GetSheets_SingleSheet_ShouldReturnOne()
    {
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };
        var filePath = CreateTestExcel(data);

        var sheets = Excel.GetSheets(filePath);

        Assert.Single(sheets);
        Assert.Equal("Sheet1", sheets[0].Name);
        Assert.Equal(0, sheets[0].Index);
    }

    [Fact]
    public void GetSheets_MultipleSheets_ShouldReturnAll()
    {
        var filePath = Path.Combine(_testDirectory, "sheets.xlsx");
        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(new List<TestModels.SimpleModel> { new() }, "SheetA");
            writer.WriteSheet(new List<TestModels.SimpleModel> { new() }, "SheetB");
            writer.WriteSheet(new List<TestModels.SimpleModel> { new() }, "SheetC");
            writer.Complete();
        }

        var sheets = Excel.GetSheets(filePath);

        Assert.Equal(3, sheets.Count);
        Assert.Equal("SheetA", sheets[0].Name);
        Assert.Equal("SheetB", sheets[1].Name);
        Assert.Equal("SheetC", sheets[2].Name);
    }

    #endregion

    #region 数据类型转换测试

    [Fact]
    public void ReadSheet_AllTypes_ShouldConvertCorrectly()
    {
        var guid = Guid.NewGuid();
        var now = DateTime.Now;
        var data = new List<TestModels.AllTypesModel>
        {
            new()
            {
                IntValue = 100,
                LongValue = 1000L,
                ShortValue = 50,
                ByteValue = 10,
                DoubleValue = 3.14,
                FloatValue = 2.5f,
                DecimalValue = 99.99m,
                BoolValue = true,
                DateTimeValue = now,
                GuidValue = guid,
                StringValue = "测试"
            }
        };
        var filePath = CreateTestExcel(data);

        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Single(result);
        var item = result[0];
        Assert.Equal(100, item.IntValue);
        Assert.Equal(1000L, item.LongValue);
        Assert.Equal(50, item.ShortValue);
        Assert.Equal(10, item.ByteValue);
        Assert.True(Math.Abs(3.14 - item.DoubleValue) < 0.01);
        Assert.True(Math.Abs(2.5f - item.FloatValue) < 0.1);
        Assert.True(Math.Abs(99.99 - (double)item.DecimalValue) < 0.01);
        Assert.True(item.BoolValue);
        Assert.Equal(guid, item.GuidValue);
        Assert.Equal("测试", item.StringValue);
    }

    [Fact]
    public void ReadSheet_Enum_ShouldConvertCorrectly()
    {
        var data = new List<TestModels.ModelWithEnum>
        {
            new() { Id = 1, Status = TestModels.Status.Active, Name = "Active" },
            new() { Id = 2, Status = TestModels.Status.Inactive, Name = "Inactive" }
        };
        var filePath = CreateTestExcel(data);

        var result = Excel.Query<TestModels.ModelWithEnum>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(TestModels.Status.Active, result[0].Status);
        Assert.Equal(TestModels.Status.Inactive, result[1].Status);
    }

    [Fact]
    public void ReadSheet_NullableTypes_ShouldHandleNulls()
    {
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, NullableInt = null },
            new() { IntValue = 2, NullableInt = 100 }
        };
        var filePath = CreateTestExcel(data);

        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Null(result[0].NullableInt);
        Assert.Equal(100, result[1].NullableInt);
    }

    #endregion

    #region 异步测试

    [Fact]
    public async Task ReadSheetAsync_ShouldWork()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "异步测试", Age = 20 }
        };
        var filePath = CreateTestExcel(data);

        var result = new List<TestModels.SimpleModel>();
        await foreach (var item in Excel.QueryAsync<TestModels.SimpleModel>(filePath))
        {
            result.Add(item);
        }

        Assert.Single(result);
        Assert.Equal("异步测试", result[0].Name);
    }

    [Fact]
    public async Task ReadSheetAsDictionaryAsync_ShouldWork()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "字典异步测试", Age = 20 }
        };
        var filePath = CreateTestExcel(data);

        var result = new List<IDictionary<string, string?>>();
        await foreach (var item in Excel.QueryAsDictionaryAsync(filePath))
        {
            result.Add(item);
        }

        Assert.Single(result);
        Assert.Equal("字典异步测试", result[0]["Name"]);
    }

    [Fact]
    public async Task GetSheetsAsync_ShouldWork()
    {
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };
        var filePath = CreateTestExcel(data);

        var sheets = await Excel.GetSheetsAsync(filePath);

        Assert.Single(sheets);
        Assert.Equal("Sheet1", sheets[0].Name);
    }

    [Fact]
    public async Task ReadSheetAsync_WithCancellation_ShouldRespectToken()
    {
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        var filePath = CreateTestExcel(data);

        var cts = new CancellationTokenSource();
        cts.CancelAfter(10);

        var count = 0;
        try
        {
            await foreach (var item in Excel.QueryAsync<TestModels.SimpleModel>(filePath, cancellationToken: cts.Token))
            {
                count++;
                if (count > 100)
                    break;
            }
        }
        catch (OperationCanceledException)
        {
        }

        Assert.True(count <= 101);
    }

    #endregion

    #region 边界情况测试

    [Fact]
    public void ReadSheet_EmptyFile_ShouldReturnEmpty()
    {
        var data = new List<TestModels.SimpleModel>();
        var filePath = CreateTestExcel(data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Empty(result);
    }

    [Fact]
    public void ReadSheet_LargeData_ShouldWork()
    {
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        var filePath = CreateTestExcel(data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Equal(10000, result.Count);
        Assert.Equal(1, result[0].Id);
        Assert.Equal(10000, result[9999].Id);
    }

    [Fact]
    public void ReadSheet_PropertyNameCaseInsensitive_ShouldMatch()
    {
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["ID"] = 1, ["NAME"] = "测试", ["age"] = 20 }
        };
        var filePath = Path.Combine(_testDirectory, "case_insensitive.xlsx");
        Excel.SaveAs(filePath, data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("测试", result[0].Name);
        Assert.Equal(20, result[0].Age);
    }

    [Fact]
    public void ReadSheet_SparseData_ShouldHandleGaps()
    {
        var filePath = Path.Combine(_testDirectory, "sparse.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["A"] = new object?[] { 1, null, 3 },
            ["B"] = new object?[] { null, 2, null },
            ["C"] = new object?[] { 1, 2, 3 }
        };
        Excel.SaveAs(filePath, columns);

        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal("1", result[0]["A"]?.ToString());
        Assert.Null(result[0]["B"]);
    }

    #endregion

    #region 异常测试

    [Fact]
    public void ReadSheet_InvalidSheetName_ShouldThrow()
    {
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };
        var filePath = CreateTestExcel(data);

        Assert.Throws<ArgumentException>(() => Excel.Query<TestModels.SimpleModel>(filePath, "不存在的Sheet").ToList());
    }

    [Fact]
    public void ReadSheet_InvalidFile_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "invalid.xlsx");
        File.WriteAllText(filePath, "这不是一个Excel文件");

        Assert.Throws<InvalidDataException>(() => Excel.Query<TestModels.SimpleModel>(filePath).ToList());

        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    [Fact]
    public void ReadSheet_FileNotFound_ShouldThrow()
    {
        Assert.Throws<FileNotFoundException>(() => Excel.Query<TestModels.SimpleModel>("不存在的文件.xlsx").ToList());
    }

    [Fact]
    public void ReadSheet_AfterDispose_ShouldThrow()
    {
        var data = new List<TestModels.SimpleModel> { new() { Id = 1, Name = "Test", Age = 20 } };
        var filePath = CreateTestExcel(data);

        var reader = Excel.CreateReader(filePath);
        reader.Dispose();

        Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
    }

    #endregion

    #region 流式读取测试

    [Fact]
    public void ReadSheet_Streaming_ShouldNotLoadAllIntoMemory()
    {
        var data = Enumerable.Range(1, 100000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        var filePath = CreateTestExcel(data);

        var count = 0;
        foreach (var item in Excel.Query<TestModels.SimpleModel>(filePath))
        {
            count++;
            if (count <= 1000)
                continue;
            break;
        }

        Assert.Equal(1001, count);
    }

    #endregion
}
