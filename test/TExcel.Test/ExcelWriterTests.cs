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

public class ExcelWriterTests : IDisposable
{
    private readonly string _testDirectory;

    public ExcelWriterTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelWriterTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    #region 基本写入测试

    [Fact]
    public void WriteSheet_SimpleModel_ShouldCreateValidExcel()
    {
        var filePath = Path.Combine(_testDirectory, "simple.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "张三", Age = 25 },
            new() { Id = 2, Name = "李四", Age = 30 },
            new() { Id = 3, Name = "王五", Age = 28 }
        };

        Excel.SaveAs(filePath, data);

        Assert.True(File.Exists(filePath));

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(3, result.Count);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("张三", result[0].Name);
        Assert.Equal(25, result[0].Age);
    }

    [Fact]
    public void WriteSheet_WithStream_ShouldCreateValidExcel()
    {
        var memoryStream = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 }
        };

        using (var writer = new ExcelWriter(memoryStream, leaveOpen: true))
        {
            writer.WriteSheet(data);
            writer.Complete();
        }

        memoryStream.Position = 0;
        var result = Excel.Query<TestModels.SimpleModel>(memoryStream).ToList();
        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
    }

    [Fact]
    public void WriteSheet_WithoutHeader_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "no_header.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "张三", Age = 25 },
            new() { Id = 2, Name = "李四", Age = 30 }
        };

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(data, "Sheet1", printHeader: false);
            writer.Complete();
        }

        var result = Excel.Query<TestModels.SimpleModel>(filePath, hasHeader: false).ToList();
        Assert.Equal(2, result.Count);
    }

    [Fact]
    public void WriteSheet_CustomSheetName_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "custom_sheet.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 }
        };

        Excel.SaveAs(filePath, data, "自定义Sheet");

        var sheets = Excel.GetSheets(filePath);
        Assert.Single(sheets);
        Assert.Equal("自定义Sheet", sheets[0].Name);
    }

    #endregion

    #region 多 Sheet 测试

    [Fact]
    public void WriteMultipleSheets_ShouldCreateAllSheets()
    {
        var filePath = Path.Combine(_testDirectory, "multi_sheet.xlsx");

        var data1 = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Sheet1数据", Age = 20 }
        };

        var data2 = new List<TestModels.SimpleModel>
        {
            new() { Id = 2, Name = "Sheet2数据", Age = 25 }
        };

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(data1, "第一个Sheet");
            writer.WriteSheet(data2, "第二个Sheet");
            writer.Complete();
        }

        var sheets = Excel.GetSheets(filePath);
        Assert.Equal(2, sheets.Count);
        Assert.Equal("第一个Sheet", sheets[0].Name);
        Assert.Equal("第二个Sheet", sheets[1].Name);

        var result1 = Excel.Query<TestModels.SimpleModel>(filePath, "第一个Sheet").ToList();
        Assert.Single(result1);
        Assert.Equal("Sheet1数据", result1[0].Name);

        var result2 = Excel.Query<TestModels.SimpleModel>(filePath, "第二个Sheet").ToList();
        Assert.Single(result2);
        Assert.Equal("Sheet2数据", result2[0].Name);
    }

    [Fact]
    public void WriteMultipleSheets_DifferentTypes_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "multi_type_sheet.xlsx");

        var simpleData = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "简单数据", Age = 20 }
        };

        var allTypesData = new List<TestModels.AllTypesModel>
        {
            new()
            {
                IntValue = 100,
                LongValue = 1000L,
                DoubleValue = 3.14,
                BoolValue = true,
                DateTimeValue = new DateTime(2024, 1, 1),
                GuidValue = Guid.NewGuid()
            }
        };

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(simpleData, "简单类型");
            writer.WriteSheet(allTypesData, "全类型");
            writer.Complete();
        }

        var result1 = Excel.Query<TestModels.SimpleModel>(filePath, "简单类型").ToList();
        Assert.Single(result1);

        var result2 = Excel.Query<TestModels.AllTypesModel>(filePath, "全类型").ToList();
        Assert.Single(result2);
        Assert.Equal(100, result2[0].IntValue);
    }

    #endregion

    #region 字典写入测试

    [Fact]
    public void WriteSheet_Dictionary_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "dictionary.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["姓名"] = "张三", ["年龄"] = 25, ["城市"] = "北京" },
            new() { ["姓名"] = "李四", ["年龄"] = 30, ["城市"] = "上海" }
        };

        Excel.SaveAs(filePath, data);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Equal(2, result.Count);
        Assert.Equal("张三", result[0]["姓名"]);
        Assert.Equal("25", result[0]["年龄"]?.ToString());
    }

    [Fact]
    public void WriteSheet_DictionaryWithNullValues_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "dictionary_null.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["姓名"] = "张三", ["年龄"] = null },
            new() { ["姓名"] = "李四", ["年龄"] = 30 }
        };

        Excel.SaveAs(filePath, data);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Equal(2, result.Count);
        Assert.Null(result[0]["年龄"]);
    }

    #endregion

    #region 列数据写入测试

    [Fact]
    public void WriteSheet_Columns_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "columns.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["姓名"] = new[] { "张三", "李四", "王五" },
            ["年龄"] = new object?[] { 25, 30, 28 },
            ["城市"] = new[] { "北京", "上海", "广州" }
        };

        Excel.SaveAs(filePath, columns);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Equal(3, result.Count);
        Assert.Equal("张三", result[0]["姓名"]);
        Assert.Equal("北京", result[0]["城市"]);
    }

    [Fact]
    public void WriteSheet_ColumnsWithDifferentLengths_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "columns_diff_length.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["列A"] = new object?[] { 1, 2, 3, 4, 5 },
            ["列B"] = new object?[] { "A", "B" }
        };

        Excel.SaveAs(filePath, columns);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Equal(5, result.Count);
        Assert.Equal("A", result[0]["列B"]);
        Assert.Null(result[2]["列B"]);
    }

    #endregion

    #region 数据类型测试

    [Fact]
    public void WriteSheet_AllTypes_ShouldPreserveTypes()
    {
        var filePath = Path.Combine(_testDirectory, "all_types.xlsx");
        var guid = Guid.NewGuid();
        var now = DateTime.Now;
        var nowOffset = DateTimeOffset.Now;

        var data = new List<TestModels.AllTypesModel>
        {
            new()
            {
                IntValue = int.MaxValue,
                LongValue = long.MaxValue,
                ShortValue = short.MaxValue,
                ByteValue = byte.MaxValue,
                DoubleValue = 3.14159265358979,
                FloatValue = 3.14f,
                DecimalValue = 123456.789m,
                BoolValue = true,
                DateTimeValue = now,
                DateTimeOffsetValue = nowOffset,
                GuidValue = guid,
                StringValue = "测试字符串",
                NullableInt = 100,
                NullableDouble = 99.99
            }
        };

        Excel.SaveAs(filePath, data);

        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();
        Assert.Single(result);

        var item = result[0];
        Assert.Equal(int.MaxValue, item.IntValue);
        Assert.Equal(long.MaxValue, item.LongValue);
        Assert.Equal(short.MaxValue, item.ShortValue);
        Assert.Equal(byte.MaxValue, item.ByteValue);
        Assert.True(Math.Abs(3.14159265358979 - item.DoubleValue) < 0.0001);
        Assert.True(Math.Abs(3.14f - item.FloatValue) < 0.01);
        Assert.Equal(123456.789m, item.DecimalValue);
        Assert.True(item.BoolValue);
        Assert.Equal(guid, item.GuidValue);
        Assert.Equal("测试字符串", item.StringValue);
    }

    [Fact]
    public void WriteSheet_NullableTypes_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, NullableInt = null, NullableDouble = null },
            new() { IntValue = 2, NullableInt = 100, NullableDouble = 99.99 }
        };

        Excel.SaveAs(filePath, data);

        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();
        Assert.Equal(2, result.Count);
        Assert.Null(result[0].NullableInt);
        Assert.Equal(100, result[1].NullableInt);
    }

    [Fact]
    public void WriteSheet_SpecialCharacters_ShouldEscapeCorrectly()
    {
        var filePath = Path.Combine(_testDirectory, "special_chars.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "<script>alert('xss')</script>", Age = 20 },
            new() { Id = 2, Name = "包含&特殊<字符>\"测试\"", Age = 21 },
            new() { Id = 3, Name = "换行\n制表符\t测试", Age = 22 }
        };

        Excel.SaveAs(filePath, data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(3, result.Count);
        Assert.Contains("script", result[0].Name);
        Assert.Contains("&", result[1].Name);
    }

    #endregion

    #region 特性测试

    [Fact]
    public void WriteSheet_WithColumnAttribute_ShouldUseCustomNames()
    {
        var filePath = Path.Combine(_testDirectory, "attribute.xlsx");
        var data = new List<TestModels.ModelWithAttribute>
        {
            new()
            {
                Id = 1,
                Name = "张三",
                Password = "secret123",
                CreatedAt = new DateTime(2024, 1, 1),
                Age = 25
            }
        };

        Excel.SaveAs(filePath, data);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Single(result);
        Assert.True(result[0].ContainsKey("编号"));
        Assert.True(result[0].ContainsKey("姓名"));
        Assert.True(result[0].ContainsKey("创建时间"));
        Assert.False(result[0].ContainsKey("Password"));
    }

    #endregion

    #region 异步测试

    [Fact]
    public async Task WriteSheetAsync_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "async.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "异步测试", Age = 20 }
        };

        await Excel.SaveAsAsync(filePath, data);

        Assert.True(File.Exists(filePath));
        var result = (await Excel.QueryAsync<TestModels.SimpleModel>(filePath).ToListAsync()).First();
        Assert.Equal("异步测试", result.Name);
    }

    [Fact]
    public async Task WriteMultipleSheetsAsync_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "async_multi.xlsx");

        using (var writer = Excel.CreateWriter(filePath))
        {
            await writer.WriteSheetAsync(new List<TestModels.SimpleModel>
            {
                new() { Id = 1, Name = "Sheet1", Age = 20 }
            }, "Sheet1");
            await writer.WriteSheetAsync(new List<TestModels.SimpleModel>
            {
                new() { Id = 2, Name = "Sheet2", Age = 25 }
            }, "Sheet2");
            await writer.CompleteAsync();
        }

        var sheets = await Excel.GetSheetsAsync(filePath);
        Assert.Equal(2, sheets.Count);
    }

    #endregion

    #region 边界情况测试

    [Fact]
    public void WriteSheet_EmptyList_ShouldCreateFileWithHeaderOnly()
    {
        var filePath = Path.Combine(_testDirectory, "empty.xlsx");
        var data = new List<TestModels.SimpleModel>();

        Excel.SaveAs(filePath, data);

        Assert.True(File.Exists(filePath));
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Empty(result);
    }

    [Fact]
    public void WriteSheet_LargeData_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "large.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        Excel.SaveAs(filePath, data);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(10000, result.Count);
    }

    [Fact]
    public void WriteSheet_LongColumnName_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "long_column.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["这是一个非常非常非常非常非常非常长的列名用于测试边界情况"] = "测试值" }
        };

        Excel.SaveAs(filePath, data);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Single(result);
        Assert.True(result[0].ContainsKey("这是一个非常非常非常非常非常非常长的列名用于测试边界情况"));
    }

    [Fact]
    public void WriteSheet_ManyColumns_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "many_columns.xlsx");
        var dict = new Dictionary<string, object?>();
        for (var i = 0; i < 100; i++)
        {
            dict[$"列{i}"] = $"值{i}";
        }
        var data = new List<Dictionary<string, object?>> { dict };

        Excel.SaveAs(filePath, data);

        var result = Excel.QueryAsDictionary(filePath).ToList();
        Assert.Single(result);
        Assert.Equal(100, result[0].Count);
    }

    #endregion

    #region AppendSheet 测试

    [Fact]
    public void AppendSheet_ShouldAppendDataToSameSheet()
    {
        var filePath = Path.Combine(_testDirectory, "append.xlsx");
        var data1 = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "第一批1", Age = 20 },
            new() { Id = 2, Name = "第一批2", Age = 21 }
        };
        var data2 = new List<TestModels.SimpleModel>
        {
            new() { Id = 3, Name = "第二批1", Age = 22 },
            new() { Id = 4, Name = "第二批2", Age = 23 }
        };

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(data1, "合并数据");
            writer.AppendSheet(data2);
            writer.Complete();
        }

        var sheets = Excel.GetSheets(filePath);
        Assert.Single(sheets);
        Assert.Equal("合并数据", sheets[0].Name);

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(4, result.Count);
        Assert.Equal("第一批1", result[0].Name);
        Assert.Equal("第一批2", result[1].Name);
        Assert.Equal("第二批1", result[2].Name);
        Assert.Equal("第二批2", result[3].Name);
    }

    [Fact]
    public void AppendSheet_MultipleAppends_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "append_multi.xlsx");

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(new List<TestModels.SimpleModel>
            {
                new() { Id = 1, Name = "批次1", Age = 10 }
            }, "数据");

            for (var i = 2; i <= 5; i++)
            {
                writer.AppendSheet(new List<TestModels.SimpleModel>
                {
                    new() { Id = i, Name = $"批次{i}", Age = 10 * i }
                });
            }

            writer.Complete();
        }

        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        Assert.Equal(5, result.Count);
        for (var i = 0; i < 5; i++)
        {
            Assert.Equal(i + 1, result[i].Id);
            Assert.Equal($"批次{i + 1}", result[i].Name);
        }
    }

    [Fact]
    public async Task AppendSheetAsync_ShouldAppendDataToSameSheet()
    {
        var filePath = Path.Combine(_testDirectory, "append_async.xlsx");
        var data1 = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "异步1", Age = 20 }
        };
        var data2 = new List<TestModels.SimpleModel>
        {
            new() { Id = 2, Name = "异步2", Age = 25 }
        };

        using (var writer = Excel.CreateWriter(filePath))
        {
            await writer.WriteSheetAsync(data1, "异步合并");
            await writer.AppendSheetAsync(data2);
            await writer.CompleteAsync();
        }

        var result = (await Excel.QueryAsync<TestModels.SimpleModel>(filePath).ToListAsync());
        Assert.Equal(2, result.Count);
        Assert.Equal("异步1", result[0].Name);
        Assert.Equal("异步2", result[1].Name);
    }

    [Fact]
    public async Task AppendSheetAsync_WithAsyncEnumerable_ShouldAppendData()
    {
        var filePath = Path.Combine(_testDirectory, "append_async_enum.xlsx");

        async IAsyncEnumerable<TestModels.SimpleModel> GetData(int startId, [System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken ct = default)
        {
            for (var i = 0; i < 3; i++)
            {
                ct.ThrowIfCancellationRequested();
                await Task.Delay(1, ct);
                yield return new TestModels.SimpleModel { Id = startId + i, Name = $"异步枚举{startId + i}", Age = 20 + i };
            }
        }

        using (var writer = Excel.CreateWriter(filePath))
        {
            await writer.WriteSheetAsync(GetData(1), "异步枚举Sheet");
            await writer.AppendSheetAsync(GetData(4));
            await writer.CompleteAsync();
        }

        var result = (await Excel.QueryAsync<TestModels.SimpleModel>(filePath).ToListAsync());
        Assert.Equal(6, result.Count);
        Assert.Equal("异步枚举1", result[0].Name);
        Assert.Equal("异步枚举4", result[3].Name);
    }

    [Fact]
    public void AppendSheet_WithoutPriorWriteSheet_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "append_no_sheet.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 }
        };

        var writer = Excel.CreateWriter(filePath);
        Assert.Throws<InvalidOperationException>(() => writer.AppendSheet(data));
        writer.Dispose();
    }

    [Fact]
    public void AppendSheet_AfterComplete_ShouldThrow()
    {
        var filePath = Path.Combine(_testDirectory, "append_after_complete.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 }
        };

        var writer = Excel.CreateWriter(filePath);
        writer.WriteSheet(data);
        writer.Complete();

        Assert.Throws<InvalidOperationException>(() => writer.AppendSheet(data));
        writer.Dispose();
    }

    [Fact]
    public void AppendSheet_ThenWriteNewSheet_ShouldClosePreviousAndCreateNew()
    {
        var filePath = Path.Combine(_testDirectory, "append_then_new_sheet.xlsx");

        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(new List<TestModels.SimpleModel>
            {
                new() { Id = 1, Name = "Sheet1数据", Age = 20 }
            }, "Sheet1");
            writer.AppendSheet(new List<TestModels.SimpleModel>
            {
                new() { Id = 2, Name = "Sheet1追加", Age = 21 }
            });

            writer.WriteSheet(new List<TestModels.SimpleModel>
            {
                new() { Id = 3, Name = "Sheet2数据", Age = 22 }
            }, "Sheet2");

            writer.Complete();
        }

        var sheets = Excel.GetSheets(filePath);
        Assert.Equal(2, sheets.Count);

        var result1 = Excel.Query<TestModels.SimpleModel>(filePath, "Sheet1").ToList();
        Assert.Equal(2, result1.Count);
        Assert.Equal("Sheet1追加", result1[1].Name);

        var result2 = Excel.Query<TestModels.SimpleModel>(filePath, "Sheet2").ToList();
        Assert.Single(result2);
        Assert.Equal("Sheet2数据", result2[0].Name);
    }

    #endregion

    #region 异常测试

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
    public void WriteSheet_NullPath_ShouldThrow()
    {
        Assert.Throws<ArgumentNullException>(() => Excel.CreateWriter((string)null!));
    }

    [Fact]
    public void WriteSheet_NullStream_ShouldThrow()
    {
        Assert.Throws<ArgumentNullException>(() => Excel.CreateWriter((Stream)null!));
    }

    #endregion
}
