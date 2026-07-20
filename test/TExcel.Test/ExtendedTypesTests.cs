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

public class ExtendedTypesTests : IDisposable
{
    private readonly string _testDirectory;

    public ExtendedTypesTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelExtendedTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    #region 无符号整数类型测试

    [Fact]
    public void WriteAndRead_UInt_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "uint.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { UIntValue = 0 },
            new() { UIntValue = uint.MaxValue },
            new() { UIntValue = 12345 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(0u, result[0].UIntValue);
        Assert.Equal(uint.MaxValue, result[1].UIntValue);
        Assert.Equal(12345u, result[2].UIntValue);
    }

    [Fact]
    public void WriteAndRead_ULong_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "ulong.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { ULongValue = 0 },
            new() { ULongValue = ulong.MaxValue },
            new() { ULongValue = 9876543210 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(0ul, result[0].ULongValue);
        Assert.Equal(ulong.MaxValue, result[1].ULongValue);
        Assert.Equal(9876543210ul, result[2].ULongValue);
    }

    [Fact]
    public void WriteAndRead_UShort_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "ushort.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { UShortValue = 0 },
            new() { UShortValue = ushort.MaxValue },
            new() { UShortValue = 12345 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal((ushort)0, result[0].UShortValue);
        Assert.Equal(ushort.MaxValue, result[1].UShortValue);
        Assert.Equal((ushort)12345, result[2].UShortValue);
    }

    [Fact]
    public void WriteAndRead_SByte_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "sbyte.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { SByteValue = sbyte.MinValue },
            new() { SByteValue = 0 },
            new() { SByteValue = sbyte.MaxValue }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(sbyte.MinValue, result[0].SByteValue);
        Assert.Equal((sbyte)0, result[1].SByteValue);
        Assert.Equal(sbyte.MaxValue, result[2].SByteValue);
    }

    #endregion

    #region Char 类型测试

    [Fact]
    public void WriteAndRead_Char_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "char.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { CharValue = 'A' },
            new() { CharValue = '中' },
            new() { CharValue = ' ' },
            new() { CharValue = '9' }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Equal('A', result[0].CharValue);
        Assert.Equal('中', result[1].CharValue);
        Assert.Equal(' ', result[2].CharValue);
        Assert.Equal('9', result[3].CharValue);
    }

    #endregion

    #region TimeSpan 类型测试

    [Fact]
    public void WriteAndRead_TimeSpan_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "timespan.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { TimeSpanValue = TimeSpan.Zero },
            new() { TimeSpanValue = TimeSpan.FromHours(1) },
            new() { TimeSpanValue = TimeSpan.FromDays(1) },
            new() { TimeSpanValue = new TimeSpan(1, 2, 3, 4, 5) }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Equal(TimeSpan.Zero, result[0].TimeSpanValue);
        Assert.Equal(TimeSpan.FromHours(1), result[1].TimeSpanValue);
        Assert.Equal(TimeSpan.FromDays(1), result[2].TimeSpanValue);
        Assert.Equal(new TimeSpan(1, 2, 3, 4, 5), result[3].TimeSpanValue);
    }

    [Fact]
    public void WriteAndRead_NullableTimeSpan_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable_timespan.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { NullableTimeSpan = null },
            new() { NullableTimeSpan = TimeSpan.FromMinutes(30) },
            new() { NullableTimeSpan = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Null(result[0].NullableTimeSpan);
        Assert.Equal(TimeSpan.FromMinutes(30), result[1].NullableTimeSpan);
        Assert.Null(result[2].NullableTimeSpan);
    }

    #endregion

    #region 可空类型完整测试

    [Fact]
    public void WriteAndRead_NullableDateTime_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable_datetime.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { NullableDateTime = null },
            new() { NullableDateTime = new DateTime(2024, 6, 15, 10, 30, 45) },
            new() { NullableDateTime = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Null(result[0].NullableDateTime);
        Assert.Equal(new DateTime(2024, 6, 15, 10, 30, 45), result[1].NullableDateTime);
        Assert.Null(result[2].NullableDateTime);
    }

    [Fact]
    public void WriteAndRead_NullableBool_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable_bool.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { NullableBool = null },
            new() { NullableBool = true },
            new() { NullableBool = false },
            new() { NullableBool = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Null(result[0].NullableBool);
        Assert.True(result[1].NullableBool);
        Assert.False(result[2].NullableBool);
        Assert.Null(result[3].NullableBool);
    }

    [Fact]
    public void WriteAndRead_NullableGuid_ShouldWork()
    {
        var guid = Guid.NewGuid();
        var filePath = Path.Combine(_testDirectory, "nullable_guid.xlsx");
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { NullableGuid = null },
            new() { NullableGuid = guid },
            new() { NullableGuid = Guid.Empty }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Null(result[0].NullableGuid);
        Assert.Equal(guid, result[1].NullableGuid);
        Assert.Equal(Guid.Empty, result[2].NullableGuid);
    }

    [Fact]
    public void WriteAndRead_NullableDateTimeOffset_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable_datetimeoffset.xlsx");
        var offset = new DateTimeOffset(2024, 6, 15, 10, 30, 45, TimeSpan.FromHours(8));
        var data = new List<TestModels.ExtendedTypesModel>
        {
            new() { NullableDateTimeOffset = null },
            new() { NullableDateTimeOffset = offset },
            new() { NullableDateTimeOffset = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ExtendedTypesModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Null(result[0].NullableDateTimeOffset);
        Assert.Equal(offset, result[1].NullableDateTimeOffset);
        Assert.Null(result[2].NullableDateTimeOffset);
    }

    #endregion

    #region 全可空类型模型测试

    [Fact]
    public void WriteAndRead_AllNullableModel_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "all_nullable.xlsx");
        var guid = Guid.NewGuid();
        var data = new List<TestModels.ModelWithAllNullable>
        {
            new() { Id = null, Name = null, CreatedAt = null, IsActive = null, Score = null, Amount = null, UniqueId = null, Count = null },
            new() { Id = 1, Name = "Test", CreatedAt = DateTime.Now, IsActive = true, Score = 99.9, Amount = 100.50m, UniqueId = guid, Count = 1000L },
            new() { Id = null, Name = "", CreatedAt = null, IsActive = null, Score = null, Amount = null, UniqueId = null, Count = null }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithAllNullable>(filePath).ToList();

        Assert.Equal(3, result.Count);

        Assert.Null(result[0].Id);
        Assert.Null(result[0].Name);
        Assert.Null(result[0].CreatedAt);
        Assert.Null(result[0].IsActive);
        Assert.Null(result[0].Score);
        Assert.Null(result[0].Amount);
        Assert.Null(result[0].UniqueId);
        Assert.Null(result[0].Count);

        Assert.Equal(1, result[1].Id);
        Assert.Equal("Test", result[1].Name);
        Assert.NotNull(result[1].CreatedAt);
        Assert.True(result[1].IsActive);
        Assert.True(Math.Abs(99.9 - result[1].Score!.Value) < 0.01);
        Assert.True(Math.Abs(100.50 - (double)result[1].Amount!.Value) < 0.01);
        Assert.Equal(guid, result[1].UniqueId);
        Assert.Equal(1000L, result[1].Count);

        Assert.Null(result[2].Id);
        Assert.Null(result[2].Name);
        Assert.Null(result[2].CreatedAt);
    }

    #endregion

    #region 默认值测试

    [Fact]
    public void WriteAndRead_ModelWithDefaultValues_ShouldPreserveValues()
    {
        var filePath = Path.Combine(_testDirectory, "default_values.xlsx");
        var data = new List<TestModels.ModelWithDefaultValues>
        {
            new() { Id = 100, Name = "Default", IsActive = true, Score = 99.9 },
            new() { Id = 200, Name = "Custom", IsActive = false, Score = 50.5 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithDefaultValues>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(100, result[0].Id);
        Assert.Equal("Default", result[0].Name);
        Assert.True(result[0].IsActive);
        Assert.True(Math.Abs(99.9 - result[0].Score) < 0.01);

        Assert.Equal(200, result[1].Id);
        Assert.Equal("Custom", result[1].Name);
        Assert.False(result[1].IsActive);
        Assert.True(Math.Abs(50.5 - result[1].Score) < 0.01);
    }

    #endregion

    #region 枚举类型扩展测试

    [Fact]
    public void WriteAndRead_NullableEnum_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "nullable_enum.xlsx");
        var data = new List<TestModels.ModelWithNullableEnum>
        {
            new() { Id = 1, Status = null, Priority = null },
            new() { Id = 2, Status = TestModels.Status.Active, Priority = TestModels.Priority.High },
            new() { Id = 3, Status = TestModels.Status.Inactive, Priority = null },
            new() { Id = 4, Status = null, Priority = TestModels.Priority.Low }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithNullableEnum>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Null(result[0].Status);
        Assert.Null(result[0].Priority);

        Assert.Equal(TestModels.Status.Active, result[1].Status);
        Assert.Equal(TestModels.Priority.High, result[1].Priority);

        Assert.Equal(TestModels.Status.Inactive, result[2].Status);
        Assert.Null(result[2].Priority);

        Assert.Null(result[3].Status);
        Assert.Equal(TestModels.Priority.Low, result[3].Priority);
    }

    [Fact]
    public void WriteAndRead_AllEnumValues_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "all_enum_values.xlsx");
        var data = new List<TestModels.ModelWithEnum>
        {
            new() { Id = 1, Status = TestModels.Status.None, Name = "None" },
            new() { Id = 2, Status = TestModels.Status.Active, Name = "Active" },
            new() { Id = 3, Status = TestModels.Status.Inactive, Name = "Inactive" },
            new() { Id = 4, Status = TestModels.Status.Pending, Name = "Pending" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithEnum>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Equal(TestModels.Status.None, result[0].Status);
        Assert.Equal(TestModels.Status.Active, result[1].Status);
        Assert.Equal(TestModels.Status.Inactive, result[2].Status);
        Assert.Equal(TestModels.Status.Pending, result[3].Status);
    }

    #endregion

    #region 多列测试

    [Fact]
    public void WriteAndRead_ManyColumns_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "many_columns.xlsx");
        var data = new List<TestModels.ModelWithManyColumns>
        {
            new() { Col1 = 1, Col2 = 2, Col3 = 3, Col4 = 4, Col5 = 5, Col6 = 6, Col7 = 7, Col8 = 8, Col9 = 9, Col10 = 10, Col11 = 11, Col12 = 12, Col13 = 13, Col14 = 14, Col15 = 15, Col16 = 16, Col17 = 17, Col18 = 18, Col19 = 19, Col20 = 20 },
            new() { Col1 = 21, Col2 = 22, Col3 = 23, Col4 = 24, Col5 = 25, Col6 = 26, Col7 = 27, Col8 = 28, Col9 = 29, Col10 = 30, Col11 = 31, Col12 = 32, Col13 = 33, Col14 = 34, Col15 = 35, Col16 = 36, Col17 = 37, Col18 = 38, Col19 = 39, Col20 = 40 }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.ModelWithManyColumns>(filePath).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(1, result[0].Col1);
        Assert.Equal(20, result[0].Col20);
        Assert.Equal(21, result[1].Col1);
        Assert.Equal(40, result[1].Col20);
    }

    #endregion
}
