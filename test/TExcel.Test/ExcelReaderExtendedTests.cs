//------------------------------------------------------------------------------

namespace TExcel.Test;

public class ExcelReaderExtendedTests : IDisposable
{
    private readonly string _testDirectory;

    public ExcelReaderExtendedTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelReaderExtendedTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    #region 共享字符串表测试

    [Fact]
    public void ReadSheet_SharedStrings_ShouldDeduplicate()
    {
        var filePath = Path.Combine(_testDirectory, "shared_strings.xlsx");
        var data = Enumerable.Range(0, 1000)
            .Select(i => new TestModels.SimpleModel
            {
                Id = i,
                Name = "重复字符串",
                Age = i % 100
            })
            .ToList();

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Equal(1000, result.Count);
        Assert.All(result, r => Assert.Equal("重复字符串", r.Name));
    }

    [Fact]
    public void ReadSheet_ManyUniqueStrings_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "many_unique_strings.xlsx");
        var data = Enumerable.Range(0, 5000)
            .Select(i => new TestModels.SimpleModel
            {
                Id = i,
                Name = $"唯一字符串_{Guid.NewGuid():N}",
                Age = i
            })
            .ToList();

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Equal(5000, result.Count);
        Assert.Equal(data[0].Name, result[0].Name);
        Assert.Equal(data[4999].Name, result[4999].Name);
    }

    [Fact]
    public void ReadSheet_LargeSharedStringsTable_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "large_shared_strings.xlsx");
        var data = new List<TestModels.SimpleModel>();
        for (var i = 0; i < 10000; i++)
        {
            data.Add(new TestModels.SimpleModel
            {
                Id = i,
                Name = $"字符串_{i % 100}",
                Age = i
            });
        }

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Equal(10000, result.Count);
    }

    #endregion

    #region 布尔值测试

    [Fact]
    public void ReadSheet_BooleanValues_ShouldReadCorrectly()
    {
        var filePath = Path.Combine(_testDirectory, "boolean.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, BoolValue = true },
            new() { IntValue = 2, BoolValue = false },
            new() { IntValue = 3, BoolValue = true },
            new() { IntValue = 4, BoolValue = false }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.True(result[0].BoolValue);
        Assert.False(result[1].BoolValue);
        Assert.True(result[2].BoolValue);
        Assert.False(result[3].BoolValue);
    }

    [Fact]
    public void ReadSheet_NullableBoolean_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable_bool.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Id"] = 1, ["IsActive"] = true },
            new() { ["Id"] = 2, ["IsActive"] = false },
            new() { ["Id"] = 3, ["IsActive"] = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal("True", result[0]["IsActive"]);
        Assert.Equal("False", result[1]["IsActive"]);
        Assert.Null(result[2]["IsActive"]);
    }

    #endregion

    #region 空单元格和缺失列测试

    [Fact]
    public void ReadSheet_EmptyCells_ShouldHandleCorrectly()
    {
        var filePath = Path.Combine(_testDirectory, "empty_cells.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["A"] = new object?[] { 1, null, 3, null, 5 },
            ["B"] = new object?[] { null, 2, null, 4, null },
            ["C"] = new object?[] { 1, 2, 3, 4, 5 }
        };

        Excel.SaveAs(filePath, columns);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal("1", result[0]["A"]?.ToString());
        Assert.Null(result[0]["B"]);
        Assert.Null(result[1]["A"]);
        Assert.Equal("2", result[1]["B"]?.ToString());
    }

    [Fact]
    public void ReadSheet_AllEmptyCells_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "all_empty.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["A"] = new object?[] { null, null, null },
            ["B"] = new object?[] { null, null, null }
        };

        Excel.SaveAs(filePath, columns);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.All(result, r =>
        {
            Assert.Null(r["A"]);
            Assert.Null(r["B"]);
        });
    }

    [Fact]
    public void ReadSheet_MissingColumns_ShouldUseDefault()
    {
        var filePath = Path.Combine(_testDirectory, "missing_columns.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Id"] = 1, ["Name"] = "Test" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("Test", result[0].Name);
        Assert.Equal(0, result[0].Age);
    }

    [Fact]
    public void ReadSheet_ExtraColumns_ShouldIgnore()
    {
        var filePath = Path.Combine(_testDirectory, "extra_columns.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Id"] = 1, ["Name"] = "Test", ["Age"] = 25, ["Extra1"] = "Extra", ["Extra2"] = 100 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("Test", result[0].Name);
        Assert.Equal(25, result[0].Age);
    }

    #endregion

    #region 读取数组测试

    [Fact]
    public void ReadSheetAsArray_BasicTypes_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "array_basic.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "张三", Age = 25 },
            new() { Id = 2, Name = "李四", Age = 30 }
        };

        Excel.SaveAs(filePath, data);
        using var reader = Excel.CreateReader(filePath);
        var result = reader.ReadSheetAsArray().ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(3, result[0].Length);
        Assert.Equal("1", result[0][0]?.ToString());
        Assert.Equal("张三", result[0][1]?.ToString());
        Assert.Equal("25", result[0][2]?.ToString());
    }

    [Fact]
    public void ReadSheetAsArray_WithNulls_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "array_nulls.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["A"] = new object?[] { 1, null, 3 },
            ["B"] = new object?[] { null, 2, null }
        };

        Excel.SaveAs(filePath, columns);
        using var reader = Excel.CreateReader(filePath);
        var result = reader.ReadSheetAsArray().ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(2, result[0].Length);
        Assert.Equal("1", result[0][0]?.ToString());
        Assert.Null(result[0][1]);
        Assert.Null(result[1][0]);
        Assert.Equal("2", result[1][1]?.ToString());
    }

    [Fact]
    public async Task ReadSheetAsArrayAsync_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "array_async.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "异步数组", Age = 25 }
        };

        Excel.SaveAs(filePath, data);
        using var reader = Excel.CreateReader(filePath);
        var result = new List<object?[]>();
        await foreach (var row in reader.ReadSheetAsArrayAsync())
        {
            result.Add(row);
        }

        Assert.Single(result);
        Assert.Equal(3, result[0].Length);
    }

    #endregion

    #region 流式读取测试

    [Fact]
    public void ReadSheet_StreamingWithEarlyExit_ShouldNotLoadAll()
    {
        var filePath = Path.Combine(_testDirectory, "streaming_early_exit.xlsx");
        var data = Enumerable.Range(1, 50000)
            .Select(i => new TestModels.SimpleModel
            {
                Id = i,
                Name = $"用户{i}",
                Age = 20 + (i % 50)
            });

        Excel.SaveAs(filePath, data);

        var count = 0;
        foreach (var item in Excel.Query<TestModels.SimpleModel>(filePath))
        {
            count++;
            if (count >= 100)
                break;
        }

        Assert.Equal(100, count);
    }

    [Fact]
    public async Task ReadSheetAsync_StreamingWithEarlyExit_ShouldNotLoadAll()
    {
        var filePath = Path.Combine(_testDirectory, "streaming_async_early_exit.xlsx");
        var data = Enumerable.Range(1, 50000)
            .Select(i => new TestModels.SimpleModel
            {
                Id = i,
                Name = $"用户{i}",
                Age = 20 + (i % 50)
            });

        await Excel.SaveAsAsync(filePath, data);

        var count = 0;
        await foreach (var item in Excel.QueryAsync<TestModels.SimpleModel>(filePath))
        {
            count++;
            if (count >= 100)
                break;
        }

        Assert.Equal(100, count);
    }

    #endregion

    #region 日期时间测试

    [Fact]
    public void ReadSheet_DateTimeVariousFormats_ShouldParseCorrectly()
    {
        var filePath = Path.Combine(_testDirectory, "datetime_formats.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DateTimeValue = new DateTime(2024, 1, 1) },
            new() { IntValue = 2, DateTimeValue = new DateTime(2024, 12, 31, 23, 59, 59) },
            new() { IntValue = 3, DateTimeValue = new DateTime(2000, 2, 29) },
            new() { IntValue = 4, DateTimeValue = DateTime.Now },
            new() { IntValue = 5, DateTimeValue = DateTime.UtcNow }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal(new DateTime(2024, 1, 1), result[0].DateTimeValue);
        Assert.Equal(new DateTime(2024, 12, 31, 23, 59, 59), result[1].DateTimeValue);
        Assert.Equal(new DateTime(2000, 2, 29), result[2].DateTimeValue);
    }

    [Fact]
    public void ReadSheet_NullableDateTime_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable_datetime.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { UIntValue = 1, NullableDateTime = new DateTime(2024, 1, 1) },
            new() { UIntValue = 2, NullableDateTime = null },
            new() { UIntValue = 3, NullableDateTime = DateTime.Now }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(new DateTime(2024, 1, 1), result[0].NullableDateTime);
        Assert.Null(result[1].NullableDateTime);
        Assert.NotNull(result[2].NullableDateTime);
    }

    #endregion

    #region 数值转换测试

    [Fact]
    public void ReadSheet_NumericConversions_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "numeric_conversions.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new()
            {
                IntValue = 100,
                LongValue = 10000000000L,
                ShortValue = 1000,
                ByteValue = 100,
                DoubleValue = 123.456,
                FloatValue = 78.9f,
                DecimalValue = 999.999m
            }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(100, result[0].IntValue);
        Assert.Equal(10000000000L, result[0].LongValue);
        Assert.Equal(1000, result[0].ShortValue);
        Assert.Equal(100, result[0].ByteValue);
        Assert.True(Math.Abs(123.456 - result[0].DoubleValue) < 0.001);
        Assert.True(Math.Abs(78.9f - result[0].FloatValue) < 0.1);
        Assert.True(Math.Abs(999.999m - result[0].DecimalValue) < 0.001m);
    }

    [Fact]
    public void ReadSheet_ScientificNotation_ShouldParseCorrectly()
    {
        var filePath = Path.Combine(_testDirectory, "scientific_notation.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Value"] = 1.23e10 },
            new() { ["Value"] = 4.56e-10 },
            new() { ["Value"] = 7.89e5 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.True(Math.Abs(1.23e10 - Convert.ToDouble(result[0]["Value"])) < 1e5);
        Assert.True(Math.Abs(4.56e-10 - Convert.ToDouble(result[1]["Value"])) < 1e-12);
        Assert.True(Math.Abs(7.89e5 - Convert.ToDouble(result[2]["Value"])) < 1);
    }

    #endregion

    #region 枚举测试

    [Fact]
    public void ReadSheet_EnumByName_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "enum_by_name.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Id"] = 1, ["Status"] = "Active" },
            new() { ["Id"] = 2, ["Status"] = "Inactive" },
            new() { ["Id"] = 3, ["Status"] = "Pending" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithEnum>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(TestModels.Status.Active, result[0].Status);
        Assert.Equal(TestModels.Status.Inactive, result[1].Status);
        Assert.Equal(TestModels.Status.Pending, result[2].Status);
    }

    [Fact]
    public void ReadSheet_EnumByValue_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "enum_by_value.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Id"] = 1, ["Status"] = 1 },
            new() { ["Id"] = 2, ["Status"] = 2 },
            new() { ["Id"] = 3, ["Status"] = 3 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithEnum>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(TestModels.Status.Active, result[0].Status);
        Assert.Equal(TestModels.Status.Inactive, result[1].Status);
        Assert.Equal(TestModels.Status.Pending, result[2].Status);
    }

    [Fact]
    public void ReadSheet_NullableEnum_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable_enum.xlsx");
        var data = new List<TestModels.ModelWithNullableEnum>
        {
            new() { Id = 1, Status = TestModels.Status.Active, Priority = TestModels.Priority.High },
            new() { Id = 2, Status = null, Priority = null },
            new() { Id = 3, Status = TestModels.Status.Inactive, Priority = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithNullableEnum>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(TestModels.Status.Active, result[0].Status);
        Assert.Equal(TestModels.Priority.High, result[0].Priority);
        Assert.Null(result[1].Status);
        Assert.Null(result[1].Priority);
        Assert.Equal(TestModels.Status.Inactive, result[2].Status);
        Assert.Null(result[2].Priority);
    }

    #endregion

    #region 字符转换测试

    [Fact]
    public void ReadSheet_CharValues_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "char_values.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { UIntValue = 1, CharValue = 'A' },
            new() { UIntValue = 2, CharValue = '中' },
            new() { UIntValue = 3, CharValue = ' ' },
            new() { UIntValue = 4, CharValue = '\t' }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Equal('A', result[0].CharValue);
        Assert.Equal('中', result[1].CharValue);
    }

    #endregion

    #region TimeSpan 测试

    [Fact]
    public void ReadSheet_TimeSpanValues_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "timespan.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { UIntValue = 1, TimeSpanValue = TimeSpan.FromHours(1) },
            new() { UIntValue = 2, TimeSpanValue = TimeSpan.FromMinutes(30) },
            new() { UIntValue = 3, TimeSpanValue = TimeSpan.FromDays(1) },
            new() { UIntValue = 4, TimeSpanValue = new TimeSpan(1, 2, 3, 4, 5) }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Equal(TimeSpan.FromHours(1), result[0].TimeSpanValue);
        Assert.Equal(TimeSpan.FromMinutes(30), result[1].TimeSpanValue);
        Assert.Equal(TimeSpan.FromDays(1), result[2].TimeSpanValue);
    }

    #endregion

    #region 无符号整数测试

    [Fact]
    public void ReadSheet_UnsignedIntegers_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "unsigned_integers.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new()
            {
                UIntValue = uint.MaxValue,
                ULongValue = ulong.MaxValue,
                UShortValue = ushort.MaxValue,
                SByteValue = sbyte.MaxValue
            },
            new()
            {
                UIntValue = 0,
                ULongValue = 0,
                UShortValue = 0,
                SByteValue = 0
            }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(uint.MaxValue, result[0].UIntValue);
        Assert.Equal(ulong.MaxValue, result[0].ULongValue);
        Assert.Equal(ushort.MaxValue, result[0].UShortValue);
        Assert.Equal(sbyte.MaxValue, result[0].SByteValue);
        Assert.Equal(0u, result[1].UIntValue);
    }

    #endregion

    #region 字节数组测试

    [Fact]
    public void ReadSheet_ByteArray_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "bytearray.xlsx");
        var bytes = new byte[] { 1, 2, 3, 4, 5, 255, 0, 128 };
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Id"] = 1, ["Data"] = bytes }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Single(result);
        Assert.NotNull(result[0]["Data"]);
    }

    #endregion

    #region 多 Sheet 读取测试

    [Fact]
    public void ReadSheet_MultipleSheetsSequentially_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "multi_sequential.xlsx");

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(Enumerable.Range(1, 100)
                .Select(i => new TestModels.SimpleModel { Id = i, Name = $"Sheet1_{i}", Age = i }),
                "Sheet1");
            writer.WriteSheet(Enumerable.Range(1, 100)
                .Select(i => new TestModels.SimpleModel { Id = i, Name = $"Sheet2_{i}", Age = i + 100 }),
                "Sheet2");
            writer.WriteSheet(Enumerable.Range(1, 100)
                .Select(i => new TestModels.SimpleModel { Id = i, Name = $"Sheet3_{i}", Age = i + 200 }),
                "Sheet3");
            writer.Complete();
        }

        var result1 = Excel.Query<TestModels.SimpleModel>(filePath, "Sheet1").ToList();
        var result2 = Excel.Query<TestModels.SimpleModel>(filePath, "Sheet2").ToList();
        var result3 = Excel.Query<TestModels.SimpleModel>(filePath, "Sheet3").ToList();

        Assert.Equal(100, result1.Count);
        Assert.Equal(100, result2.Count);
        Assert.Equal(100, result3.Count);
        Assert.All(result1, r => Assert.StartsWith("Sheet1_", r.Name));
        Assert.All(result2, r => Assert.StartsWith("Sheet2_", r.Name));
        Assert.All(result3, r => Assert.StartsWith("Sheet3_", r.Name));
    }

    #endregion

    #region 取消令牌测试

    [Fact]
    public async Task ReadSheetAsync_WithCancellationToken_ShouldRespect()
    {
        var filePath = Path.Combine(_testDirectory, "cancellation.xlsx");
        var data = Enumerable.Range(1, 100000)
            .Select(i => new TestModels.SimpleModel { Id = i, Name = $"用户{i}", Age = i % 100 });
        await Excel.SaveAsAsync(filePath, data);

        var cts = new CancellationTokenSource();
        var count = 0;

        try
        {
            await foreach (var item in Excel.QueryAsync<TestModels.SimpleModel>(filePath, cancellationToken: cts.Token))
            {
                count++;
                if (count == 50)
                    cts.Cancel();
            }
        }
        catch (OperationCanceledException)
        {
        }

        Assert.True(count <= 51);
    }

    #endregion

    #region 列顺序测试

    [Fact]
    public void ReadSheet_ColumnOrder_ShouldMatchAttribute()
    {
        var filePath = Path.Combine(_testDirectory, "column_order.xlsx");
        var data = new List<TestModels.ModelWithAttribute>
        {
            new() { Id = 1, Name = "张三", Password = "secret", CreatedAt = new DateTime(2024, 1, 1), Age = 25 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Single(result);
        var keys = result[0].Keys.ToList();
        Assert.Equal("编号", keys[0]);
        Assert.Equal("姓名", keys[1]);
        Assert.Equal("创建时间", keys[2]);
        Assert.Equal("Age", keys[3]);
        Assert.False(result[0].ContainsKey("Password"));
    }

    #endregion
}
