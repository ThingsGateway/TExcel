

namespace TExcel.Test;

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

    /// <summary>行快照保留稀疏工作表位置，继续枚举不会覆盖已经返回的单元格，取消后停止读取。</summary>
    [Fact]
    public void ReadSheetRows_ShouldPreserveSparseRowNumbersAndSnapshotOwnership()
    {
        using var workbook = new MemoryStream();
        Excel.SaveAs(workbook, new[] { new Dictionary<string, object?> { ["Value"] = "First" }, new Dictionary<string, object?> { ["Value"] = "Second" } });
        workbook.Position = 0;
        using (var zip = new System.IO.Compression.ZipArchive(workbook, System.IO.Compression.ZipArchiveMode.Update, true))
        {
            var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
            System.Xml.Linq.XDocument document;
            using (var input = entry.Open()) document = System.Xml.Linq.XDocument.Load(input);
            var ns = document.Root!.Name.Namespace;
            var rows = document.Descendants(ns + "row").ToArray();
            rows[1].SetAttributeValue("r", 7);
            rows[2].SetAttributeValue("r", 10);
            rows[1].Elements(ns + "c").Single().SetAttributeValue("r", "A7");
            rows[2].Elements(ns + "c").Single().SetAttributeValue("r", "A10");
            rows[1].AddBeforeSelf(new System.Xml.Linq.XElement(ns + "row", new System.Xml.Linq.XAttribute("r", 4)));
            using var output = entry.Open();
            output.SetLength(0);
            document.Save(output);
        }
        workbook.Position = 0;
        using IExcelReader reader = new ExcelReader(workbook, leaveOpen: true);
        var snapshots = reader.ReadSheetRows(hasHeader: false).ToArray();
        Assert.Equal(new[] { 1, 7, 10 }, snapshots.Select(row => row.Number));
        Assert.Equal("First", snapshots[1].Values[0]);
        Assert.Equal("Second", snapshots[2].Values[0]);
        var arrays = reader.ReadSheetAsArray().ToArray();
        Assert.Equal(snapshots[1].Values, arrays[0]);
        Assert.Equal(snapshots[2].Values, arrays[1]);
        using var cancellation = new CancellationTokenSource();
        using var enumerator = reader.ReadSheetRows(cancellationToken: cancellation.Token).GetEnumerator();
        Assert.True(enumerator.MoveNext());
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() => enumerator.MoveNext());
    }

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
