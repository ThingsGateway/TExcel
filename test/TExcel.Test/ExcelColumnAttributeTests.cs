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

public class ExcelColumnAttributeTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), $"ExcelColumnAttrTests_{Guid.NewGuid():N}");

    public ExcelColumnAttributeTests()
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

    #region ExcelColumn Name 属性

    private class ModelWithCustomName
    {
        [ExcelColumn("员工编号")]
        public int Id { get; set; }

        [ExcelColumn("员工姓名")]
        public string Name { get; set; } = string.Empty;

        [ExcelColumn("薪资")]
        public decimal Salary { get; set; }
    }

    [Fact]
    public void ExcelColumn_Name_ShouldUseCustomColumnHeader()
    {
        var file = Path.Combine(_tempDir, "custom_name.xlsx");
        var data = new List<ModelWithCustomName>
        {
            new() { Id = 1, Name = "Alice", Salary = 5000m },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var dictRows = reader.ReadSheetAsDictionary().ToList();

        Assert.Single(dictRows);
        Assert.True(dictRows[0].ContainsKey("员工编号"));
        Assert.True(dictRows[0].ContainsKey("员工姓名"));
        Assert.True(dictRows[0].ContainsKey("薪资"));
    }

    [Fact]
    public void ExcelColumn_Name_RoundTrip_ShouldPreserveData()
    {
        var file = Path.Combine(_tempDir, "custom_name_rt.xlsx");
        var data = new List<ModelWithCustomName>
        {
            new() { Id = 42, Name = "Bob", Salary = 8888.88m },
        };

        Excel.SaveAs(file, data);

        var result = Excel.Query<ModelWithCustomName>(file).First();
        Assert.Equal(42, result.Id);
        Assert.Equal("Bob", result.Name);
        Assert.True(Math.Abs(result.Salary - 8888.88m) < 0.01m);
    }

    #endregion

    #region ExcelColumn Order 属性

    private class ModelWithCustomOrder
    {
        [ExcelColumn(Order = 2)]
        public string Name { get; set; } = string.Empty;

        [ExcelColumn(Order = 0)]
        public int Id { get; set; }

        [ExcelColumn(Order = 1)]
        public int Age { get; set; }
    }

    [Fact]
    public void ExcelColumn_Order_ShouldReorderColumns()
    {
        var file = Path.Combine(_tempDir, "custom_order.xlsx");
        var data = new List<ModelWithCustomOrder>
        {
            new() { Id = 1, Name = "Alice", Age = 30 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsDictionary().ToList();

        Assert.Single(rows);
        var keys = rows[0].Keys.ToList();
        Assert.Equal("Id", keys[0]);
        Assert.Equal("Age", keys[1]);
        Assert.Equal("Name", keys[2]);
    }

    private class ModelWithMixedOrder
    {
        public string UnorderedFirst { get; set; } = string.Empty;

        [ExcelColumn(Order = 0)]
        public int OrderedFirst { get; set; }

        public string UnorderedSecond { get; set; } = string.Empty;

        [ExcelColumn(Order = 1)]
        public int OrderedSecond { get; set; }
    }

    [Fact]
    public void ExcelColumn_Order_MixedWithUnordered_ShouldPlaceOrderedFirst()
    {
        var file = Path.Combine(_tempDir, "mixed_order.xlsx");
        var data = new List<ModelWithMixedOrder>
        {
            new() { UnorderedFirst = "U1", OrderedFirst = 1, UnorderedSecond = "U2", OrderedSecond = 2 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var rows = reader.ReadSheetAsDictionary().ToList();

        Assert.Single(rows);
        var keys = rows[0].Keys.ToList();
        Assert.Equal("OrderedFirst", keys[0]);
        Assert.Equal("OrderedSecond", keys[1]);
    }

    #endregion

    #region ExcelColumn Ignore 属性

    private class ModelWithIgnore
    {
        public int Id { get; set; }

        public string Name { get; set; } = string.Empty;

        [ExcelColumn(Ignore = true)]
        public string SecretField { get; set; } = string.Empty;

        [ExcelColumn(Ignore = true)]
        public string Password { get; set; } = string.Empty;

        public int Age { get; set; }
    }

    [Fact]
    public void ExcelColumn_Ignore_ShouldExcludeColumnFromOutput()
    {
        var file = Path.Combine(_tempDir, "ignore_column.xlsx");
        var data = new List<ModelWithIgnore>
        {
            new() { Id = 1, Name = "Alice", SecretField = "secret", Password = "pwd123", Age = 30 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var dictRows = reader.ReadSheetAsDictionary().ToList();

        Assert.Single(dictRows);
        Assert.False(dictRows[0].ContainsKey("SecretField"));
        Assert.False(dictRows[0].ContainsKey("Password"));
        Assert.True(dictRows[0].ContainsKey("Id"));
        Assert.True(dictRows[0].ContainsKey("Name"));
        Assert.True(dictRows[0].ContainsKey("Age"));
    }

    [Fact]
    public void ExcelColumn_Ignore_RoundTrip_ShouldNotPreserveIgnoredData()
    {
        var file = Path.Combine(_tempDir, "ignore_rt.xlsx");
        var data = new List<ModelWithIgnore>
        {
            new() { Id = 1, Name = "Test", SecretField = "ShouldBeIgnored", Password = "AlsoIgnored", Age = 25 },
        };

        Excel.SaveAs(file, data);

        var result = Excel.Query<ModelWithIgnore>(file).First();
        Assert.Equal(1, result.Id);
        Assert.Equal("Test", result.Name);
        Assert.Equal(25, result.Age);
        Assert.NotEqual("ShouldBeIgnored", result.SecretField);
        Assert.NotEqual("AlsoIgnored", result.Password);
    }

    #endregion

    #region ExcelColumn Name + Order 组合

    private class ModelWithNameAndOrder
    {
        [ExcelColumn("创建时间", 2)]
        public DateTime CreatedAt { get; set; }

        [ExcelColumn("编号", 0)]
        public int Id { get; set; }

        [ExcelColumn("名称", 1)]
        public string Name { get; set; } = string.Empty;

        [ExcelColumn(Ignore = true)]
        public string InternalNote { get; set; } = string.Empty;
    }

    [Fact]
    public void ExcelColumn_NameAndOrder_Combined_ShouldWorkCorrectly()
    {
        var file = Path.Combine(_tempDir, "name_order_combined.xlsx");
        var data = new List<ModelWithNameAndOrder>
        {
            new() { Id = 1, Name = "Test", CreatedAt = new DateTime(2024, 1, 1), InternalNote = "hidden" },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var dictRows = reader.ReadSheetAsDictionary().ToList();

        Assert.Single(dictRows);
        var keys = dictRows[0].Keys.ToList();
        Assert.Equal("编号", keys[0]);
        Assert.Equal("名称", keys[1]);
        Assert.Equal("创建时间", keys[2]);
        Assert.False(dictRows[0].ContainsKey("InternalNote"));
    }

    [Fact]
    public void ExcelColumn_NameAndOrder_RoundTrip_ShouldPreserveData()
    {
        var file = Path.Combine(_tempDir, "name_order_rt.xlsx");
        var data = new List<ModelWithNameAndOrder>
        {
            new() { Id = 99, Name = "RoundTrip", CreatedAt = new DateTime(2024, 6, 15), InternalNote = "ignored" },
        };

        Excel.SaveAs(file, data);

        var result = Excel.Query<ModelWithNameAndOrder>(file).First();
        Assert.Equal(99, result.Id);
        Assert.Equal("RoundTrip", result.Name);
        Assert.Equal(new DateTime(2024, 6, 15), result.CreatedAt);
    }

    #endregion

    #region ExcelColumn Format 属性

    private class ModelWithFormat
    {
        public int Id { get; set; }

        [ExcelColumn(Format = "yyyy-MM-dd")]
        public DateTime DateValue { get; set; }

        [ExcelColumn(Format = "N2")]
        public decimal Amount { get; set; }
    }

    [Fact]
    public void ExcelColumn_Format_ShouldBeApplied()
    {
        var file = Path.Combine(_tempDir, "format_column.xlsx");
        var data = new List<ModelWithFormat>
        {
            new() { Id = 1, DateValue = new DateTime(2024, 6, 15), Amount = 1234.5678m },
        };

        Excel.SaveAs(file, data);

        var result = Excel.Query<ModelWithFormat>(file).First();
        Assert.Equal(1, result.Id);
        Assert.Equal(new DateTime(2024, 6, 15), result.DateValue);
        Assert.Equal(1234.5678m, result.Amount);
    }

    #endregion

    #region 无 ExcelColumn 特性的模型

    private class ModelWithoutAttribute
    {
        public int Id { get; set; }
        public string Name { get; set; } = string.Empty;
        public double Score { get; set; }
    }

    [Fact]
    public void NoExcelColumn_ShouldUsePropertyNamesAsHeaders()
    {
        var file = Path.Combine(_tempDir, "no_attribute.xlsx");
        var data = new List<ModelWithoutAttribute>
        {
            new() { Id = 1, Name = "Test", Score = 95.5 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var dictRows = reader.ReadSheetAsDictionary().ToList();

        Assert.Single(dictRows);
        Assert.True(dictRows[0].ContainsKey("Id"));
        Assert.True(dictRows[0].ContainsKey("Name"));
        Assert.True(dictRows[0].ContainsKey("Score"));
    }

    [Fact]
    public void NoExcelColumn_RoundTrip_ShouldPreserveData()
    {
        var file = Path.Combine(_tempDir, "no_attribute_rt.xlsx");
        var data = new List<ModelWithoutAttribute>
        {
            new() { Id = 42, Name = "NoAttr", Score = 88.8 },
        };

        Excel.SaveAs(file, data);

        var result = Excel.Query<ModelWithoutAttribute>(file).First();
        Assert.Equal(42, result.Id);
        Assert.Equal("NoAttr", result.Name);
        Assert.Equal(88.8, result.Score, 0.01);
    }

    #endregion

    #region 全部忽略的模型

    private class ModelWithAllIgnored
    {
        [ExcelColumn(Ignore = true)]
        public int Id { get; set; }

        [ExcelColumn(Ignore = true)]
        public string Name { get; set; } = string.Empty;
    }

    [Fact]
    public void AllColumnsIgnored_ShouldCreateFileWithNoDataColumns()
    {
        var file = Path.Combine(_tempDir, "all_ignored.xlsx");
        var data = new List<ModelWithAllIgnored>
        {
            new() { Id = 1, Name = "Hidden" },
        };

        Excel.SaveAs(file, data);

        Assert.True(File.Exists(file));
    }

    #endregion

    #region 大量列的 Order 排序

    private class ModelWithManyOrderedColumns
    {
        [ExcelColumn("Z列", 25)]
        public int Z { get; set; }

        [ExcelColumn("A列", 0)]
        public int A { get; set; }

        [ExcelColumn("M列", 12)]
        public int M { get; set; }

        [ExcelColumn("B列", 1)]
        public int B { get; set; }
    }

    [Fact]
    public void ManyOrderedColumns_ShouldSortCorrectly()
    {
        var file = Path.Combine(_tempDir, "many_ordered.xlsx");
        var data = new List<ModelWithManyOrderedColumns>
        {
            new() { A = 1, B = 2, M = 13, Z = 26 },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var dictRows = reader.ReadSheetAsDictionary().ToList();

        Assert.Single(dictRows);
        var keys = dictRows[0].Keys.ToList();
        Assert.Equal("A列", keys[0]);
        Assert.Equal("B列", keys[1]);
        Assert.Equal("M列", keys[2]);
        Assert.Equal("Z列", keys[3]);
    }

    #endregion

    #region 异步 API 与特性组合

    [Fact]
    public async Task AsyncSaveWithAttribute_ShouldRespectColumnSettings()
    {
        var file = Path.Combine(_tempDir, "async_attribute.xlsx");
        var data = new List<ModelWithNameAndOrder>
        {
            new() { Id = 1, Name = "Async", CreatedAt = new DateTime(2024, 1, 1), InternalNote = "hidden" },
        };

        await Excel.SaveAsAsync(file, data);

        using var reader = new ExcelReader(file);
        var dictRows = reader.ReadSheetAsDictionary().ToList();

        Assert.Single(dictRows);
        Assert.True(dictRows[0].ContainsKey("编号"));
        Assert.True(dictRows[0].ContainsKey("名称"));
        Assert.False(dictRows[0].ContainsKey("InternalNote"));
    }

    #endregion
}
