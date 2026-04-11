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

public class ExcelArrayReadTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), $"ExcelArrayReadTests_{Guid.NewGuid():N}");

    public ExcelArrayReadTests()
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

    #region ReadSheetAsArray - 基本功能

    [Fact]
    public void ReadSheetAsArray_WithHeader_ShouldSkipHeaderRow()
    {
        var file = Path.Combine(_tempDir, "array_header.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Alice", Age = 30 },
            new() { Id = 2, Name = "Bob", Age = 25 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Equal(2, rows.Count);
        Assert.Equal(3, rows[0].Length);
    }

    [Fact]
    public void ReadSheetAsArray_NoHeader_ShouldIncludeAllRows()
    {
        var file = Path.Combine(_tempDir, "array_noheader.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Alice", Age = 30 },
            new() { Id = 2, Name = "Bob", Age = 25 },
        };

        Excel.SaveAs(file, data, printHeader: false);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray(hasHeader: false).ToList();

        Assert.Equal(2, rows.Count);
    }

    [Fact]
    public void ReadSheetAsArray_NamedSheet_ShouldReturnCorrectSheet()
    {
        var file = Path.Combine(_tempDir, "array_named.xlsx");
        using (var writer = new ExcelWriter(file))
        {
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }, "First");
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 2, Name = "B", Age = 20 } }, "Second");
            writer.Complete();
        }

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray("Second").ToList();

        Assert.Single(rows);
    }

    [Fact]
    public void ReadSheetAsArray_FromStream_ShouldSucceed()
    {
        var ms = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Stream", Age = 99 },
        };

        Excel.SaveAs(ms, data);
        ms.Position = 0;

        using var reader = new ExcelReader(ms);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Single(rows);
    }

    #endregion

    #region ReadSheetAsArray - 数据类型验证

    [Fact]
    public void ReadSheetAsArray_IntegerValues_ShouldBePreserved()
    {
        var file = Path.Combine(_tempDir, "array_int.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 42, Name = "Test", Age = 100 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Single(rows);
        var idStr = rows[0][0]?.ToString();
        Assert.Equal("42", idStr);
    }

    [Fact]
    public void ReadSheetAsArray_BoolValues_ShouldBePreserved()
    {
        var file = Path.Combine(_tempDir, "array_bool.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, BoolValue = true, StringValue = "true_test" },
            new() { IntValue = 2, BoolValue = false, StringValue = "false_test" },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Equal(2, rows.Count);
        Assert.Equal("True", rows[0][7]?.ToString());
        Assert.Equal("False", rows[1][7]?.ToString());
    }

    [Fact]
    public void ReadSheetAsArray_NullValues_ShouldBeNull()
    {
        var file = Path.Combine(_tempDir, "array_null.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, NullableInt = null, NullableDouble = null },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Single(rows);
        Assert.Null(rows[0][12]);
        Assert.Null(rows[0][13]);
    }

    [Fact]
    public void ReadSheetAsArray_DateTimeValues_ShouldBePreserved()
    {
        var file = Path.Combine(_tempDir, "array_datetime.xlsx");
        var dt = new DateTime(2024, 6, 15, 10, 30, 0);
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DateTimeValue = dt },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Single(rows);
        Assert.NotNull(rows[0][8]);
    }

    [Fact]
    public void ReadSheetAsArray_DictionaryData_ShouldReturnAllColumns()
    {
        var file = Path.Combine(_tempDir, "array_dict.xlsx");
        var data = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["Col1"] = "A", ["Col2"] = 1, ["Col3"] = true },
            new Dictionary<string, object?> { ["Col1"] = "B", ["Col2"] = 2, ["Col3"] = false },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Equal(2, rows.Count);
        Assert.Equal(3, rows[0].Length);
        Assert.Equal("A", rows[0][0]?.ToString());
        Assert.Equal("B", rows[1][0]?.ToString());
    }

    #endregion

    #region ReadSheetAsArray - 边界情况

    [Fact]
    public void ReadSheetAsArray_EmptySheet_ShouldReturnEmptyList()
    {
        var file = Path.Combine(_tempDir, "array_empty.xlsx");
        var data = Array.Empty<TestModels.SimpleModel>();

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Empty(rows);
    }

    [Fact]
    public void ReadSheetAsArray_SingleRow_ShouldReturnOneRow()
    {
        var file = Path.Combine(_tempDir, "array_single.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Only", Age = 1 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Single(rows);
        Assert.Equal(3, rows[0].Length);
    }

    [Fact]
    public void ReadSheetAsArray_ManyColumns_ShouldReturnAllColumns()
    {
        var file = Path.Combine(_tempDir, "array_many_cols.xlsx");
        var data = new List<TestModels.ModelWithManyColumns>
        {
            new()
            {
                Col1 = 1, Col2 = 2, Col3 = 3, Col4 = 4, Col5 = 5,
                Col6 = 6, Col7 = 7, Col8 = 8, Col9 = 9, Col10 = 10,
                Col11 = 11, Col12 = 12, Col13 = 13, Col14 = 14, Col15 = 15,
                Col16 = 16, Col17 = 17, Col18 = 18, Col19 = 19, Col20 = 20,
            },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Single(rows);
        Assert.Equal(20, rows[0].Length);
    }

    [Fact]
    public void ReadSheetAsArray_MultipleRows_ShouldReturnAllRows()
    {
        var file = Path.Combine(_tempDir, "array_multi_rows.xlsx");
        var data = Enumerable.Range(0, 50).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"Row_{i}",
            Age = i + 20,
        }).ToList();

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsArray().ToList();

        Assert.Equal(50, rows.Count);
    }

    #endregion

    #region ReadSheetAsArrayAsync

    [Fact]
    public async Task ReadSheetAsArrayAsync_WithHeader_ShouldSkipHeaderRow()
    {
        var file = Path.Combine(_tempDir, "array_async_header.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Async1", Age = 10 },
            new() { Id = 2, Name = "Async2", Age = 20 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = new List<object?[]>();
        await foreach (var row in reader.ReadSheetAsArrayAsync())
        {
            rows.Add(row);
        }

        Assert.Equal(2, rows.Count);
    }

    [Fact]
    public async Task ReadSheetAsArrayAsync_NoHeader_ShouldIncludeAllRows()
    {
        var file = Path.Combine(_tempDir, "array_async_noheader.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "A", Age = 10 },
        };

        Excel.SaveAs(file, data, printHeader: false);

        using var reader = new ExcelReader(file);
        var rows = new List<object?[]>();
        await foreach (var row in reader.ReadSheetAsArrayAsync(hasHeader: false))
        {
            rows.Add(row);
        }

        Assert.Single(rows);
    }

    [Fact]
    public async Task ReadSheetAsArrayAsync_NamedSheet_ShouldReturnCorrectSheet()
    {
        var file = Path.Combine(_tempDir, "array_async_named.xlsx");
        using (var writer = new ExcelWriter(file))
        {
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }, "Target");
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 2, Name = "B", Age = 20 } }, "Other");
            writer.Complete();
        }

        using var reader = new ExcelReader(file);
        var rows = new List<object?[]>();
        await foreach (var row in reader.ReadSheetAsArrayAsync("Target"))
        {
            rows.Add(row);
        }

        Assert.Single(rows);
    }

    [Fact]
    public async Task ReadSheetAsArrayAsync_FromStream_ShouldSucceed()
    {
        var ms = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Stream", Age = 1 },
        };

        Excel.SaveAs(ms, data);
        ms.Position = 0;

        using var reader = new ExcelReader(ms);
        var rows = new List<object?[]>();
        await foreach (var row in reader.ReadSheetAsArrayAsync())
        {
            rows.Add(row);
        }

        Assert.Single(rows);
    }

    [Fact]
    public async Task ReadSheetAsArrayAsync_WithCancellationToken_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "array_async_cancel.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Cancel", Age = 1 },
        };

        Excel.SaveAs(file, data);

        using var cts = new CancellationTokenSource();
        using var reader = new ExcelReader(file);
        var rows = new List<object?[]>();
        await foreach (var row in reader.ReadSheetAsArrayAsync(cancellationToken: cts.Token))
        {
            rows.Add(row);
        }

        Assert.Single(rows);
    }

    [Fact]
    public async Task ReadSheetAsArrayAsync_LargeDataSet_ShouldSucceed()
    {
        var file = Path.Combine(_tempDir, "array_async_large.xlsx");
        var data = Enumerable.Range(0, 500).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"Row_{i}",
            Age = i % 100,
        }).ToList();

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = new List<object?[]>();
        await foreach (var row in reader.ReadSheetAsArrayAsync())
        {
            rows.Add(row);
        }

        Assert.Equal(500, rows.Count);
    }

    #endregion

    #region ReadSheetAsArray vs ReadSheet 一致性

    [Fact]
    public void ReadSheetAsArray_ShouldMatchReadSheet_RowCount()
    {
        var file = Path.Combine(_tempDir, "array_vs_read.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "A", Age = 10 },
            new() { Id = 2, Name = "B", Age = 20 },
            new() { Id = 3, Name = "C", Age = 30 },
        };

        Excel.SaveAs(file, data);

        using var reader1 = new ExcelReader(file);
        var entityRows = reader1.ReadSheet<TestModels.SimpleModel>().ToList();

        using var reader2 = new ExcelReader(file);
        var arrayRows = reader2.ReadSheetAsArray().ToList();

        Assert.Equal(entityRows.Count, arrayRows.Count);
    }

    [Fact]
    public void ReadSheetAsArray_ShouldMatchReadSheetAsDictionary_RowCount()
    {
        var file = Path.Combine(_tempDir, "array_vs_dict.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "A", Age = 10 },
            new() { Id = 2, Name = "B", Age = 20 },
        };

        Excel.SaveAs(file, data);

        using var reader1 = new ExcelReader(file);
        var dictRows = reader1.ReadSheetAsDictionary().ToList();

        using var reader2 = new ExcelReader(file);
        var arrayRows = reader2.ReadSheetAsArray().ToList();

        Assert.Equal(dictRows.Count, arrayRows.Count);
    }

    #endregion
}
