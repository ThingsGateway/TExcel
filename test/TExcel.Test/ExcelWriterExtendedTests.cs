//------------------------------------------------------------------------------

namespace TExcel.Test;

public class ExcelWriterExtendedTests : IDisposable
{
    private readonly string _testDirectory;

    public ExcelWriterExtendedTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelWriterExtendedTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    #region 共享字符串表测试

    [Fact]
    public void WriteSheet_DuplicateStrings_ShouldDeduplicate()
    {
        var filePath = Path.Combine(_testDirectory, "duplicate_strings.xlsx");
        var data = Enumerable.Range(0, 1000)
            .Select(_ => new TestModels.SimpleModel
            {
                Id = 1,
                Name = "重复的字符串",
                Age = 25
            })
            .ToList();

        Excel.SaveAs(filePath, data);

        var fileInfo = new FileInfo(filePath);
        Assert.True(fileInfo.Exists);
        Assert.True(fileInfo.Length < 100 * 1024);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(1000, result.Count);
        Assert.All(result, r => Assert.Equal("重复的字符串", r.Name));
    }

    [Fact]
    public void WriteSheet_ManyUniqueStrings_ShouldHandleLargeSharedStringsTable()
    {
        var filePath = Path.Combine(_testDirectory, "many_unique_strings.xlsx");
        var data = Enumerable.Range(0, 10000)
            .Select(i => new TestModels.SimpleModel
            {
                Id = i,
                Name = $"唯一字符串_{i}_{Guid.NewGuid():N}",
                Age = i
            })
            .ToList();

        Excel.SaveAs(filePath, data);

        Assert.True(File.Exists(filePath));
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(10000, result.Count);
    }

    [Fact]
    public void WriteSheet_LongSharedStrings_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "long_shared_strings.xlsx");
        var longString = new string('A', 1000) + new string('B', 1000) + new string('C', 1000);
        var data = Enumerable.Range(0, 100)
            .Select(i => new TestModels.SimpleModel
            {
                Id = i,
                Name = longString,
                Age = i
            })
            .ToList();

        Excel.SaveAs(filePath, data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(100, result.Count);
        Assert.All(result, r => Assert.Equal(longString, r.Name));
    }

    #endregion

    #region 特殊数值测试

    [Fact]
    public void WriteSheet_SpecialDoubleValues_ShouldHandle()
    {
        var filePath = Path.Combine(_testDirectory, "special_doubles.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Value"] = double.NaN },
            new() { ["Value"] = double.PositiveInfinity },
            new() { ["Value"] = double.NegativeInfinity },
            new() { ["Value"] = double.Epsilon },
            new() { ["Value"] = double.MaxValue },
            new() { ["Value"] = double.MinValue }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(6, result.Count);
        Assert.NotNull(result[0]["Value"]);
        Assert.NotNull(result[1]["Value"]);
        Assert.NotNull(result[2]["Value"]);
    }

    [Fact]
    public void WriteSheet_SpecialDecimalValues_ShouldHandle()
    {
        var filePath = Path.Combine(_testDirectory, "special_decimals.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Value"] = decimal.MaxValue },
            new() { ["Value"] = decimal.MinValue },
            new() { ["Value"] = 0m },
            new() { ["Value"] = -123.456m },
            new() { ["Value"] = 999999999999999.9999m }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(5, result.Count);
    }

    #endregion

    #region 布尔值写入测试

    [Fact]
    public void WriteSheet_BooleanValues_ShouldWriteCorrectly()
    {
        var filePath = Path.Combine(_testDirectory, "booleans.xlsx");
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

    #endregion

    #region 空值处理测试

    [Fact]
    public void WriteSheet_AllNullValues_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "all_nulls.xlsx");
        var data = new List<TestModels.ModelWithAllNullable>
        {
            new() { Id = null, Name = null, CreatedAt = null, IsActive = null, Score = null, Amount = null, UniqueId = null, Count = null },
            new() { Id = null, Name = null, CreatedAt = null, IsActive = null, Score = null, Amount = null, UniqueId = null, Count = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithAllNullable>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.All(result, r =>
        {
            Assert.Null(r.Id);
            Assert.Null(r.Name);
            Assert.Null(r.CreatedAt);
        });
    }

    [Fact]
    public void WriteSheet_MixedNullAndValues_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "mixed_nulls.xlsx");
        var data = new List<TestModels.ModelWithAllNullable>
        {
            new() { Id = 1, Name = "Test", CreatedAt = DateTime.Now, IsActive = true, Score = 99.9, Amount = 100m, UniqueId = Guid.NewGuid(), Count = 1000L },
            new() { Id = null, Name = null, CreatedAt = null, IsActive = null, Score = null, Amount = null, UniqueId = null, Count = null },
            new() { Id = 2, Name = "Test2", CreatedAt = DateTime.Now, IsActive = false, Score = 88.8, Amount = 200m, UniqueId = Guid.NewGuid(), Count = 2000L }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithAllNullable>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(1, result[0].Id);
        Assert.Null(result[1].Id);
        Assert.Equal(2, result[2].Id);
    }

    #endregion

    #region 大数据量测试

    [Fact]
    public void WriteSheet_VeryLargeData_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "very_large.xlsx");
        var data = Enumerable.Range(0, 50000)
            .Select(i => new TestModels.SimpleModel
            {
                Id = i,
                Name = $"用户{i}",
                Age = 20 + (i % 50)
            });

        Excel.SaveAs(filePath, data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(50000, result.Count);
    }

    [Fact]
    public void WriteSheet_ManyColumns_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "many_columns.xlsx");
        var dict = new Dictionary<string, object?>();
        for (var i = 0; i < 200; i++)
        {
            dict[$"Column{i}"] = $"Value{i}";
        }
        var data = new List<Dictionary<string, object?>> { dict };

        Excel.SaveAs(filePath, data);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Single(result);
        Assert.Equal(200, result[0].Count);
    }

    [Fact]
    public void WriteSheet_ManyRowsAndColumns_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "many_rows_columns.xlsx");
        var data = new List<Dictionary<string, object?>>();

        for (var row = 0; row < 1000; row++)
        {
            var dict = new Dictionary<string, object?>();
            for (var col = 0; col < 50; col++)
            {
                dict[$"Col{col}"] = $"R{row}C{col}";
            }
            data.Add(dict);
        }

        Excel.SaveAs(filePath, data);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Equal(1000, result.Count);
        Assert.Equal(50, result[0].Count);
    }

    #endregion

    #region 特殊字符写入测试

    [Fact]
    public void WriteSheet_XmlSpecialCharsInColumnNames_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "xml_column_names.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["<Tag>"] = 1, ["A&B"] = 2, ["\"Quote\""] = 3, ["'Apos'"] = 4 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(1, Convert.ToInt32(result[0]["<Tag>"]));
        Assert.Equal(2, Convert.ToInt32(result[0]["A&B"]));
    }

    [Fact]
    public void WriteSheet_ControlCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "control_chars.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Text"] = "Line1\nLine2" },
            new() { ["Text"] = "Tab\tSeparated" },
            new() { ["Text"] = "Carriage\rReturn" },
            new() { ["Text"] = "All\n\t\rTogether" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Equal("Line1\nLine2", result[0]["Text"]);
        Assert.Equal("Tab\tSeparated", result[1]["Text"]);
    }

    #endregion

    #region 日期时间写入测试

    [Fact]
    public void WriteSheet_DateTimeWithDifferentKinds_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "datetime_kinds.xlsx");
        var local = DateTime.Now;
        var utc = DateTime.UtcNow;
        var unspecified = new DateTime(2024, 6, 15, 10, 30, 0, DateTimeKind.Unspecified);

        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DateTimeValue = local },
            new() { IntValue = 2, DateTimeValue = utc },
            new() { IntValue = 3, DateTimeValue = unspecified }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(local.Date, result[0].DateTimeValue.Date);
        Assert.Equal(local.Date, result[1].DateTimeValue.Date);
        Assert.Equal(unspecified, result[2].DateTimeValue);
    }

    [Fact]
    public void WriteSheet_DateTimeOffset_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "datetimeoffset.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DateTimeOffsetValue = DateTimeOffset.Now },
            new() { IntValue = 2, DateTimeOffsetValue = DateTimeOffset.UtcNow },
            new() { IntValue = 3, DateTimeOffsetValue = new DateTimeOffset(2024, 6, 15, 10, 30, 0, TimeSpan.FromHours(8)) },
            new() { IntValue = 4, DateTimeOffsetValue = new DateTimeOffset(2024, 6, 15, 10, 30, 0, TimeSpan.FromHours(-5)) }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Equal(new DateTimeOffset(2024, 6, 15, 10, 30, 0, TimeSpan.FromHours(8)), result[2].DateTimeOffsetValue);
        Assert.Equal(new DateTimeOffset(2024, 6, 15, 10, 30, 0, TimeSpan.FromHours(-5)), result[3].DateTimeOffsetValue);
    }

    #endregion

    #region Guid 写入测试

    [Fact]
    public void WriteSheet_GuidValues_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "guids.xlsx");
        var guid1 = Guid.NewGuid();
        var guid2 = Guid.NewGuid();
        var guid3 = Guid.Empty;

        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, GuidValue = guid1 },
            new() { IntValue = 2, GuidValue = guid2 },
            new() { IntValue = 3, GuidValue = guid3 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(guid1, result[0].GuidValue);
        Assert.Equal(guid2, result[1].GuidValue);
        Assert.Equal(guid3, result[2].GuidValue);
    }

    #endregion

    #region 字典写入测试

    [Fact]
    public void WriteSheet_DictionaryWithComplexValues_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "dict_complex.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new()
            {
                ["Int"] = 123,
                ["Double"] = 123.456,
                ["Bool"] = true,
                ["DateTime"] = DateTime.Now,
                ["Guid"] = Guid.NewGuid(),
                ["String"] = "测试字符串"
            }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Single(result);
        Assert.Equal("123", result[0]["Int"]);
        Assert.NotNull(result[0]["Double"]);
    }

    [Fact]
    public void WriteSheet_DictionaryWithInconsistentKeys_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "dict_inconsistent.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["A"] = 1, ["B"] = 2, ["C"] = 3 },
            new() { ["A"] = 4, ["B"] = 5 },
            new() { ["A"] = 6, ["C"] = 7 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal("1", result[0]["A"]);
        Assert.Equal("2", result[0]["B"]);
        Assert.Equal("3", result[0]["C"]);
    }

    #endregion

    #region 列数据写入测试

    [Fact]
    public void WriteSheet_ColumnsWithNulls_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "columns_nulls.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["A"] = new object?[] { 1, null, 3, null, 5 },
            ["B"] = new object?[] { null, 2, null, 4, null },
            ["C"] = new object?[] { "X", "Y", "Z", null, "W" }
        };

        Excel.SaveAs(filePath, columns);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal("1", result[0]["A"]);
        Assert.Null(result[0]["B"]);
        Assert.Equal("X", result[0]["C"]);
    }

    [Fact]
    public void WriteSheet_ColumnsWithDifferentTypes_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "columns_types.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["Integers"] = new object[] { 1, 2, 3 },
            ["Doubles"] = new object[] { 1.1, 2.2, 3.3 },
            ["Strings"] = new object[] { "A", "B", "C" },
            ["Booleans"] = new object[] { true, false, true },
            ["Dates"] = new object[] { DateTime.Now, DateTime.Today, DateTime.UtcNow }
        };

        Excel.SaveAs(filePath, columns);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(5, result[0].Count);
    }

    #endregion

    #region 多 Sheet 写入测试

    [Fact]
    public void WriteSheet_ManySheets_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "many_sheets.xlsx");

        using (var writer = Excel.CreateWriter(filePath))
        {
            for (var i = 0; i < 20; i++)
            {
                var data = Enumerable.Range(0, 100)
                    .Select(j => new TestModels.SimpleModel
                    {
                        Id = j,
                        Name = $"Sheet{i}_Row{j}",
                        Age = j
                    });
                writer.WriteSheet(data, $"Sheet{i}");
            }
            writer.Complete();
        }

        var sheets = Excel.GetSheets(filePath);
        Assert.Equal(20, sheets.Count);

        for (var i = 0; i < 20; i++)
        {
            var result = Excel.Query<TestModels.SimpleModel>(filePath, $"Sheet{i}").ToList();
            Assert.Equal(100, result.Count);
        }
    }

    [Fact]
    public void WriteSheet_SheetsWithDifferentTypes_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "different_types_sheets.xlsx");

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(new List<TestModels.SimpleModel>
            {
                new() { Id = 1, Name = "Simple", Age = 20 }
            }, "Simple");

            writer.WriteSheet(new List<TestModels.AllTypesModel>
            {
                new() { IntValue = 1, DoubleValue = 1.1, BoolValue = true }
            }, "AllTypes");

            writer.WriteSheet(new List<TestModels.ExtendedTypesModel>
            {
                new() { UIntValue = 1, CharValue = 'A' }
            }, "Extended");

            writer.WriteSheet(new List<Dictionary<string, object?>>
            {
                new() { ["Key"] = "Value" }
            }, "Dictionary");

            writer.Complete();
        }

        var sheets = Excel.GetSheets(filePath);
        Assert.Equal(4, sheets.Count);
    }

    #endregion

    #region 异步写入测试

    [Fact]
    public async Task WriteSheetAsync_LargeData_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "async_large.xlsx");
        var data = Enumerable.Range(0, 10000)
            .Select(i => new TestModels.SimpleModel
            {
                Id = i,
                Name = $"异步用户{i}",
                Age = 20 + (i % 50)
            });

        await Excel.SaveAsAsync(filePath, data);

        var result = await Excel.QueryAsync<TestModels.SimpleModel>(filePath).ToListAsync();
        Assert.Equal(10000, result.Count);
    }

    [Fact]
    public async Task WriteSheetAsync_MultipleSheets_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "async_multi_sheets.xlsx");

        using (var writer = Excel.CreateWriter(filePath))
        {
            for (var i = 0; i < 5; i++)
            {
                var data = Enumerable.Range(0, 100)
                    .Select(j => new TestModels.SimpleModel
                    {
                        Id = j,
                        Name = $"AsyncSheet{i}_Row{j}",
                        Age = j
                    });
                await writer.WriteSheetAsync(data, $"AsyncSheet{i}");
            }
            await writer.CompleteAsync();
        }

        var sheets = await Excel.GetSheetsAsync(filePath);
        Assert.Equal(5, sheets.Count);
    }

    [Fact]
    public async Task WriteSheetAsync_WithCancellation_ShouldRespect()
    {
        var filePath = Path.Combine(_testDirectory, "async_cancellation.xlsx");
        var cts = new CancellationTokenSource();
        cts.CancelAfter(100);

        var data = Enumerable.Range(0, 100000)
            .Select(i => new TestModels.SimpleModel { Id = i, Name = $"用户{i}", Age = i });

        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        {
            using var writer = Excel.CreateWriter(filePath);
            await writer.WriteSheetAsync(data, "Sheet1", cancellationToken: cts.Token);
        });
    }

    #endregion

    #region 流写入测试

    [Fact]
    public void WriteSheet_ToMemoryStream_ShouldWork()
    {
        using var memoryStream = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "内存流测试", Age = 25 }
        };

        using (var writer = new ExcelWriter(memoryStream, leaveOpen: true))
        {
            writer.WriteSheet(data);
            writer.Complete();
        }

        memoryStream.Position = 0;
        var result = Excel.Query<TestModels.SimpleModel>(memoryStream).ToList();

        Assert.Single(result);
        Assert.Equal("内存流测试", result[0].Name);
    }

    [Fact]
    public async Task WriteSheetAsync_ToMemoryStream_ShouldWork()
    {
        using var memoryStream = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "异步内存流测试", Age = 25 }
        };

        using (var writer = new ExcelWriter(memoryStream, leaveOpen: true))
        {
            await writer.WriteSheetAsync(data);
            await writer.CompleteAsync();
        }

        memoryStream.Position = 0;
        var result = await Excel.QueryAsync<TestModels.SimpleModel>(memoryStream).ToListAsync();

        Assert.Single(result);
        Assert.Equal("异步内存流测试", result[0].Name);
    }

    #endregion

    #region 特性测试

    [Fact]
    public void WriteSheet_WithIgnoreAttribute_ShouldExcludeColumn()
    {
        var filePath = Path.Combine(_testDirectory, "ignore_attribute.xlsx");
        var data = new List<TestModels.ModelWithAttribute>
        {
            new() { Id = 1, Name = "测试", Password = "secret123", CreatedAt = DateTime.Now, Age = 25 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Single(result);
        Assert.False(result[0].ContainsKey("Password"));
        Assert.True(result[0].ContainsKey("编号"));
        Assert.True(result[0].ContainsKey("姓名"));
    }

    #endregion

    #region 默认值测试

    [Fact]
    public void WriteSheet_ModelWithDefaultValues_ShouldWriteActualValues()
    {
        var filePath = Path.Combine(_testDirectory, "default_values.xlsx");
        var data = new List<TestModels.ModelWithDefaultValues>
        {
            new() { Id = 1, Name = "自定义", CreatedAt = new DateTime(2024, 1, 1), IsActive = false, Score = 50.0 },
            new()
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithDefaultValues>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("自定义", result[0].Name);
        Assert.False(result[0].IsActive);
    }

    #endregion
}
