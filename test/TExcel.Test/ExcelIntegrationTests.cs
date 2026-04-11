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

public class ExcelIntegrationTests : IDisposable
{
    private readonly string _testDirectory;

    public ExcelIntegrationTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelIntegrationTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    [Fact]
    public void WriteAndRead_FullCycle_ShouldPreserveData()
    {
        var filePath = Path.Combine(_testDirectory, "full_cycle.xlsx");
        var originalData = new List<TestModels.AllTypesModel>
        {
            new()
            {
                IntValue = 100,
                LongValue = 1000000L,
                ShortValue = 500,
                ByteValue = 200,
                DoubleValue = 123.456,
                FloatValue = 78.9f,
                DecimalValue = 9999.99m,
                BoolValue = true,
                DateTimeValue = new DateTime(2024, 6, 15, 10, 30, 45),
                DateTimeOffsetValue = new DateTimeOffset(2024, 6, 15, 10, 30, 45, TimeSpan.FromHours(8)),
                GuidValue = Guid.Parse("12345678-1234-1234-1234-123456789ABC"),
                StringValue = "完整测试字符串",
                NullableInt = 42,
                NullableDouble = 3.14159
            }
        };

        Excel.SaveAs(filePath, originalData);
        var readData = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Single(readData);
        var original = originalData[0];
        var read = readData[0];

        Assert.Equal(original.IntValue, read.IntValue);
        Assert.Equal(original.LongValue, read.LongValue);
        Assert.Equal(original.ShortValue, read.ShortValue);
        Assert.Equal(original.ByteValue, read.ByteValue);
        Assert.True(Math.Abs(original.DoubleValue - read.DoubleValue) < 0.001);
        Assert.True(Math.Abs(original.FloatValue - read.FloatValue) < 0.01);
        Assert.True(Math.Abs((double)original.DecimalValue - (double)read.DecimalValue) < 0.001);
        Assert.Equal(original.BoolValue, read.BoolValue);
        Assert.Equal(original.GuidValue, read.GuidValue);
        Assert.Equal(original.StringValue, read.StringValue);
    }

    [Fact]
    public async Task WriteAndReadAsync_FullCycle_ShouldPreserveData()
    {
        var filePath = Path.Combine(_testDirectory, "full_cycle_async.xlsx");
        var originalData = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "异步完整测试", Age = 25 }
        };

        await Excel.SaveAsAsync(filePath, originalData);
        var readData = await Excel.QueryAsync<TestModels.SimpleModel>(filePath).ToListAsync();

        Assert.Single(readData);
        Assert.Equal(1, readData[0].Id);
        Assert.Equal("异步完整测试", readData[0].Name);
        Assert.Equal(25, readData[0].Age);
    }

    [Fact]
    public void MultipleOperations_SameFile_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "multi_ops.xlsx");

        var data1 = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "第一批", Age = 20 }
        };

        Excel.SaveAs(filePath, data1, "Sheet1");

        var sheets = Excel.GetSheets(filePath);
        Assert.Single(sheets);

        var read1 = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Single(read1);
    }

    [Fact]
    public void DictionaryRoundTrip_ShouldPreserveData()
    {
        var filePath = Path.Combine(_testDirectory, "dict_roundtrip.xlsx");
        var originalData = new List<Dictionary<string, object?>>
        {
            new() { ["姓名"] = "张三", ["年龄"] = 25, ["城市"] = "北京", ["薪资"] = 10000.50 },
            new() { ["姓名"] = "李四", ["年龄"] = 30, ["城市"] = "上海", ["薪资"] = 15000.75 }
        };

        Excel.SaveAs(filePath, originalData);
        var readData = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(2, readData.Count);
        Assert.Equal("张三", readData[0]["姓名"]);
        Assert.Equal("李四", readData[1]["姓名"]);
    }

    [Fact]
    public void ColumnsRoundTrip_ShouldPreserveData()
    {
        var filePath = Path.Combine(_testDirectory, "columns_roundtrip.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["产品"] = new[] { "产品A", "产品B", "产品C" },
            ["数量"] = new object[] { 100, 200, 300 },
            ["价格"] = new object[] { 10.5, 20.5, 30.5 }
        };

        Excel.SaveAs(filePath, columns);
        var readData = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, readData.Count);
        Assert.Equal("产品A", readData[0]["产品"]);
        Assert.Equal(100, int.Parse(readData[0]["数量"]?.ToString() ?? "0"));
    }

    [Fact]
    public void WriterReader_WithLeaveOpen_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "leave_open.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "测试", Age = 20 }
        };

        using (var fileStream = new FileStream(filePath, FileMode.Create, FileAccess.ReadWrite))
        {
            using (var writer = Excel.CreateWriter(fileStream, leaveOpen: true))
            {
                writer.WriteSheet(data);
                writer.Complete();
            }

            fileStream.Position = 0;

            using (var reader = Excel.CreateReader(fileStream, leaveOpen: true))
            {
                var result = reader.ReadSheet<TestModels.SimpleModel>().ToList();
                Assert.Single(result);
            }
        }
    }

    [Fact]
    public void MemoryStream_RoundTrip_ShouldWork()
    {
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "内存流测试", Age = 25 }
        };

        byte[] bytes;
        using (var memoryStream = new MemoryStream())
        {
            using (var writer = Excel.CreateWriter(memoryStream, leaveOpen: true))
            {
                writer.WriteSheet(data);
                writer.Complete();
            }
            bytes = memoryStream.ToArray();
        }

        using var readStream = new MemoryStream(bytes);
        var result = Excel.Query<TestModels.SimpleModel>(readStream).ToList();
        Assert.Single(result);
        Assert.Equal("内存流测试", result[0].Name);
    }

    [Fact]
    public void LargeDataset_RoundTrip_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "large_roundtrip.xlsx");
        var originalData = Enumerable.Range(1, 50000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        Excel.SaveAs(filePath, originalData);

        var readData = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(50000, readData.Count);

        for (var i = 0; i < 100; i++)
        {
            var index = Random.Shared.Next(0, 49999);
            Assert.Equal(index + 1, readData[index].Id);
            Assert.Equal($"用户{index + 1}", readData[index].Name);
        }
    }

    [Fact]
    public void MultipleSheets_DifferentDataTypes_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "multi_type.xlsx");

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(new List<TestModels.SimpleModel>
            {
                new() { Id = 1, Name = "简单类型", Age = 20 }
            }, "简单类型");

            writer.WriteSheet(new List<TestModels.AllTypesModel>
            {
                new() { IntValue = 100, DoubleValue = 3.14, BoolValue = true }
            }, "全类型");

            writer.WriteSheet(new List<Dictionary<string, object?>>
            {
                new() { ["动态列1"] = "值1", ["动态列2"] = 100 }
            }, "字典类型");

            writer.Complete();
        }

        var sheets = Excel.GetSheets(filePath);
        Assert.Equal(3, sheets.Count);

        var sheet1 = Excel.Query<TestModels.SimpleModel>(filePath, "简单类型").ToList();
        Assert.Single(sheet1);

        var sheet2 = Excel.Query<TestModels.AllTypesModel>(filePath, "全类型").ToList();
        Assert.Single(sheet2);

        var sheet3 = Excel.QueryAsDictionary(filePath, "字典类型").ToList();
        Assert.Single(sheet3);
    }

    [Fact]
    public void SpecialCharacters_RoundTrip_ShouldPreserve()
    {
        var filePath = Path.Combine(_testDirectory, "special_chars.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "<>&\"'特殊字符", Age = 20 },
            new() { Id = 2, Name = "换行\n制表\t回车\r", Age = 21 },
            new() { Id = 3, Name = "中文测试日本語한국어", Age = 22 },
            new() { Id = 4, Name = "Emoji😀🎉🚀", Age = 23 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Contains("<>&\"'特殊字符", result[0].Name);
        Assert.Contains("中文测试", result[2].Name);
    }

    [Fact]
    public void EmptyValues_RoundTrip_ShouldHandle()
    {
        var filePath = Path.Combine(_testDirectory, "empty_values.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["A"] = null, ["B"] = "", ["C"] = "值" },
            new() { ["A"] = "值", ["B"] = null, ["C"] = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Null(result[0]["A"]);
        Assert.Null(result[0]["B"]);
        Assert.Equal("值", result[0]["C"]);
    }

    [Fact]
    public void BooleanValues_RoundTrip_ShouldPreserve()
    {
        var filePath = Path.Combine(_testDirectory, "boolean.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, BoolValue = true },
            new() { IntValue = 2, BoolValue = false }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.True(result[0].BoolValue);
        Assert.False(result[1].BoolValue);
    }

    [Fact]
    public void DateTimeValues_RoundTrip_ShouldPreserve()
    {
        var filePath = Path.Combine(_testDirectory, "datetime.xlsx");
        var testDate = new DateTime(2024, 12, 25, 15, 30, 45);
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DateTimeValue = testDate }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(testDate, result[0].DateTimeValue);
    }
}
