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

public class BoundaryValuesTests : IDisposable
{
    private readonly string _testDirectory;

    public BoundaryValuesTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelBoundaryTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    #region 整数边界值测试

    [Fact]
    public void WriteAndRead_IntBoundaries_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "int_boundaries.xlsx");
        var data = new List<TestModels.BoundaryValuesModel>
        {
            new() { MaxInt = int.MaxValue, MinInt = int.MinValue },
            new() { MaxInt = 0, MinInt = 0 },
            new() { MaxInt = -1, MinInt = 1 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.BoundaryValuesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(int.MaxValue, result[0].MaxInt);
        Assert.Equal(int.MinValue, result[0].MinInt);
        Assert.Equal(0, result[1].MaxInt);
        Assert.Equal(0, result[1].MinInt);
        Assert.Equal(-1, result[2].MaxInt);
        Assert.Equal(1, result[2].MinInt);
    }

    [Fact]
    public void WriteAndRead_LongBoundaries_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "long_boundaries.xlsx");
        var data = new List<TestModels.BoundaryValuesModel>
        {
            new() { MaxLong = long.MaxValue, MinLong = long.MinValue },
            new() { MaxLong = 0, MinLong = 0 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.BoundaryValuesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(long.MaxValue, result[0].MaxLong);
        Assert.Equal(long.MinValue, result[0].MinLong);
        Assert.Equal(0L, result[1].MaxLong);
        Assert.Equal(0L, result[1].MinLong);
    }

    #endregion

    #region 浮点数边界值测试

    [Fact]
    public void WriteAndRead_DoubleBoundaries_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "double_boundaries.xlsx");
        var data = new List<TestModels.BoundaryValuesModel>
        {
            new() { MaxDouble = double.MaxValue, MinDouble = double.MinValue },
            new() { MaxDouble = 0.0, MinDouble = 0.0 },
            new() { MaxDouble = -1.0, MinDouble = 1.0 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.BoundaryValuesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(double.MaxValue, result[0].MaxDouble);
        Assert.Equal(double.MinValue, result[0].MinDouble);
        Assert.Equal(0.0, result[1].MaxDouble);
        Assert.Equal(0.0, result[1].MinDouble);
        Assert.Equal(-1.0, result[2].MaxDouble);
        Assert.Equal(1.0, result[2].MinDouble);
    }

    [Fact]
    public void WriteAndRead_DoubleSpecialValues_ShouldHandle()
    {
        var filePath = Path.Combine(_testDirectory, "double_special.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Value"] = double.Epsilon },
            new() { ["Value"] = double.PositiveInfinity },
            new() { ["Value"] = double.NegativeInfinity },
            new() { ["Value"] = double.NaN }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.True(Math.Abs(double.Epsilon - Convert.ToDouble(result[0]["Value"])) < double.Epsilon * 10);
    }

    [Fact]
    public void WriteAndRead_DecimalBoundaries_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "decimal_boundaries.xlsx");
        if (File.Exists(filePath))
            File.Delete(filePath);

        var data = new List<TestModels.BoundaryValuesModel>
        {
            new() { MaxDecimal = decimal.MaxValue, MinDecimal = decimal.MinValue },
            new() { MaxDecimal = 0m, MinDecimal = 0m }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.BoundaryValuesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(decimal.MaxValue, result[0].MaxDecimal);
        Assert.Equal(decimal.MinValue, result[0].MinDecimal);
        Assert.Equal(0m, result[1].MaxDecimal);
        Assert.Equal(0m, result[1].MinDecimal);
    }

    #endregion

    #region DateTime 边界值测试

    [Fact]
    public void WriteAndRead_DateTimeBoundaries_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "datetime_boundaries.xlsx");
        var data = new List<TestModels.BoundaryValuesModel>
        {
            new() { MaxDateTime = DateTime.MaxValue, MinDateTime = DateTime.MinValue },
            new() { MaxDateTime = new DateTime(2024, 6, 15), MinDateTime = new DateTime(2000, 1, 1) }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.BoundaryValuesModel>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(DateTime.MaxValue.ToLongDateString(), result[0].MaxDateTime.ToLongDateString());
        Assert.Equal(DateTime.MinValue.ToLongDateString(), result[0].MinDateTime.ToLongDateString());
        Assert.Equal(new DateTime(2024, 6, 15), result[1].MaxDateTime);
        Assert.Equal(new DateTime(2000, 1, 1), result[1].MinDateTime);
    }

    [Fact]
    public void WriteAndRead_DateTimeVariousFormats_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "datetime_formats.xlsx");
        var now = DateTime.Now;
        var utcNow = DateTime.UtcNow;
        var today = DateTime.Today;

        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DateTimeValue = now },
            new() { IntValue = 2, DateTimeValue = utcNow },
            new() { IntValue = 3, DateTimeValue = today },
            new() { IntValue = 4, DateTimeValue = new DateTime(2024, 12, 31, 23, 59, 59) },
            new() { IntValue = 5, DateTimeValue = new DateTime(2000, 1, 1, 0, 0, 0) }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal(now.Date, result[0].DateTimeValue.Date);
        Assert.Equal(utcNow.Date, result[1].DateTimeValue.Date);
        Assert.Equal(today, result[2].DateTimeValue.Date);
        Assert.Equal(new DateTime(2024, 12, 31, 23, 59, 59), result[3].DateTimeValue);
        Assert.Equal(new DateTime(2000, 1, 1, 0, 0, 0), result[4].DateTimeValue);
    }

    #endregion

    #region 字符串边界值测试

    [Fact]
    public void WriteAndRead_EmptyString_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "empty_string.xlsx");
        var data = new List<TestModels.BoundaryValuesModel>
        {
            new() { EmptyString = "" },
            new() { EmptyString = null },
            new() { EmptyString = "Not Empty" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.BoundaryValuesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Null(result[0].EmptyString);
        Assert.Null(result[1].EmptyString);
        Assert.Equal("Not Empty", result[2].EmptyString);
    }

    [Fact]
    public void WriteAndRead_LongString_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "long_string.xlsx");
        var longString = new string('A', 10000);
        var data = new List<TestModels.BoundaryValuesModel>
        {
            new() { LongString = longString }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.BoundaryValuesModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(longString, result[0].LongString);
    }

    [Fact]
    public void WriteAndRead_VeryLongString_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "very_long_string.xlsx");
        var veryLongString = new string('X', 32767);
        var data = new List<TestModels.BoundaryValuesModel>
        {
            new() { LongString = veryLongString }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.BoundaryValuesModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(veryLongString, result[0].LongString);
    }

    #endregion

    #region 集合边界值测试

    [Fact]
    public void WriteAndRead_EmptyCollection_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "empty_collection.xlsx");
        var data = new List<TestModels.SimpleModel>();

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Empty(result);
    }

    [Fact]
    public void WriteAndRead_SingleItem_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "single_item.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Single", Age = 25 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("Single", result[0].Name);
        Assert.Equal(25, result[0].Age);
    }

    [Fact]
    public void WriteAndRead_LargeCollection_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "large_collection.xlsx");
        var data = Enumerable.Range(0, 1000)
            .Select(i => new TestModels.SimpleModel { Id = i, Name = $"Name{i}", Age = i % 100 })
            .ToList();

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();

        Assert.Equal(1000, result.Count);
        Assert.Equal(0, result[0].Id);
        Assert.Equal(999, result[999].Id);
    }

    #endregion

    #region 数值精度测试

    [Fact]
    public void WriteAndRead_DoublePrecision_ShouldMaintain()
    {
        var filePath = Path.Combine(_testDirectory, "double_precision.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Value"] = 0.123456789012345 },
            new() { ["Value"] = 1.23456789012345E-10 },
            new() { ["Value"] = 9.87654321098765E+15 },
            new() { ["Value"] = Math.PI },
            new() { ["Value"] = Math.E }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.True(Math.Abs(0.123456789012345 - Convert.ToDouble(result[0]["Value"])) < 0.0001);
        Assert.True(Math.Abs(Math.PI - Convert.ToDouble(result[3]["Value"])) < 0.0001);
        Assert.True(Math.Abs(Math.E - Convert.ToDouble(result[4]["Value"])) < 0.0001);
    }

    [Fact]
    public void WriteAndRead_DecimalPrecision_ShouldMaintain()
    {
        var filePath = Path.Combine(_testDirectory, "decimal_precision.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Value"] = 0.1234567890123456789012345678m },
            new() { ["Value"] = 999999999999999.99m },
            new() { ["Value"] = 0.0000000001m }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.True(Math.Abs(0.1234567890123456789012345678 - Convert.ToDouble(result[0]["Value"])) < 0.001);
        Assert.True(Math.Abs(999999999999999.99 - Convert.ToDouble(result[1]["Value"])) < 0.01);
        Assert.True(Math.Abs(0.0000000001 - Convert.ToDouble(result[2]["Value"])) < 0.0000000001);
    }

    #endregion

    #region Guid 边界值测试

    [Fact]
    public void WriteAndRead_GuidBoundaries_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "guid_boundaries.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, GuidValue = Guid.Empty },
            new() { IntValue = 2, GuidValue = Guid.NewGuid() },
            new() { IntValue = 3, GuidValue = new Guid("FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF") }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(Guid.Empty, result[0].GuidValue);
        Assert.NotEqual(Guid.Empty, result[1].GuidValue);
        Assert.Equal(new Guid("FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF"), result[2].GuidValue);
    }

    #endregion

    #region DateTimeOffset 边界值测试

    [Fact]
    public void WriteAndRead_DateTimeOffsetVariousTimeZones_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "datetimeoffset_zones.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DateTimeOffsetValue = DateTimeOffset.Now },
            new() { IntValue = 2, DateTimeOffsetValue = DateTimeOffset.UtcNow },
            new() { IntValue = 3, DateTimeOffsetValue = new DateTimeOffset(2024, 6, 15, 10, 30, 45, TimeSpan.Zero) },
            new() { IntValue = 4, DateTimeOffsetValue = new DateTimeOffset(2024, 6, 15, 10, 30, 45, TimeSpan.FromHours(8)) },
            new() { IntValue = 5, DateTimeOffsetValue = new DateTimeOffset(2024, 6, 15, 10, 30, 45, TimeSpan.FromHours(-5)) }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.AllTypesModel>(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal(new DateTimeOffset(2024, 6, 15, 10, 30, 45, TimeSpan.Zero), result[2].DateTimeOffsetValue);
        Assert.Equal(new DateTimeOffset(2024, 6, 15, 10, 30, 45, TimeSpan.FromHours(8)), result[3].DateTimeOffsetValue);
        Assert.Equal(new DateTimeOffset(2024, 6, 15, 10, 30, 45, TimeSpan.FromHours(-5)), result[4].DateTimeOffsetValue);
    }

    #endregion
}
