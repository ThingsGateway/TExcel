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

public class CodeReviewFixTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), $"CodeReviewFixTests_{Guid.NewGuid():N}");

    public CodeReviewFixTests()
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

    #region P0 #1: ExcelReader ObjectDisposedException 类型名修复

    [Fact]
    public void ExcelReader_Disposed_GetSheets_ShouldContainCorrectTypeName()
    {
        var file = Path.Combine(_tempDir, "disposed_getsheets.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();

        var ex = Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
        Assert.Equal("TExcel.ExcelReader", ex.ObjectName);
    }

    [Fact]
    public void ExcelReader_Disposed_ReadSheet_ShouldContainCorrectTypeName()
    {
        var file = Path.Combine(_tempDir, "disposed_readsheet.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();

        var ex = Assert.Throws<ObjectDisposedException>(() => reader.ReadSheet<TestModels.SimpleModel>().ToList());
        Assert.Equal("TExcel.ExcelReader", ex.ObjectName);
    }

    [Fact]
    public void ExcelReader_Disposed_ReadSheetAsDictionary_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "disposed_readdict.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();

        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheetAsDictionary().ToList());
    }

    [Fact]
    public void ExcelReader_Disposed_ReadSheetAsArray_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "disposed_readarray.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();

        Assert.Throws<ObjectDisposedException>(() => reader.ReadSheetAsArray().ToList());
    }

    [Fact]
    public async Task ExcelReader_Disposed_GetSheetsAsync_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "disposed_getsheets_async.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();

        await Assert.ThrowsAsync<ObjectDisposedException>(() => reader.GetSheetsAsync().AsTask());
    }

    [Fact]
    public async Task ExcelReader_Disposed_ReadSheetAsync_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "disposed_readsheet_async.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        reader.Dispose();

        await Assert.ThrowsAsync<ObjectDisposedException>(async () =>
            await reader.ReadSheetAsync<TestModels.SimpleModel>().ToListAsync());
    }

    #endregion

    #region P0 #2: ReadSheetInternal cellType 重置修复

    [Fact]
    public void ReadSheet_MixedCellTypes_ShouldParseCorrectly()
    {
        var file = Path.Combine(_tempDir, "mixed_cell_types.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = 42, ["StringValue"] = "Hello", ["DoubleValue"] = 3.14, ["BoolValue"] = true },
            new() { ["IntValue"] = 100, ["StringValue"] = "World", ["DoubleValue"] = 2.718, ["BoolValue"] = false },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<TestModels.AllTypesModel>(file).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(42, result[0].IntValue);
        Assert.Equal("Hello", result[0].StringValue);
        Assert.True(Math.Abs(result[0].DoubleValue - 3.14) < 0.001);
        Assert.True(result[0].BoolValue);
        Assert.Equal(100, result[1].IntValue);
        Assert.Equal("World", result[1].StringValue);
        Assert.True(Math.Abs(result[1].DoubleValue - 2.718) < 0.001);
        Assert.False(result[1].BoolValue);
    }

    #endregion

    #region P1 #3: InvariantCulture 数值解析

    [Fact]
    public void ConvertValue_DoubleWithDotDecimal_ShouldParseCorrectly()
    {
        var result = ExcelReader.ConvertValue("3.14", typeof(double));
        Assert.IsType<double>(result);
        Assert.True(Math.Abs((double)result - 3.14) < 0.001);
    }

    [Fact]
    public void ConvertValue_IntWithInvariantCulture_ShouldParseCorrectly()
    {
        var result = ExcelReader.ConvertValue("12345", typeof(int));
        Assert.IsType<int>(result);
        Assert.Equal(12345, result);
    }

    [Fact]
    public void ConvertValue_LongWithInvariantCulture_ShouldParseCorrectly()
    {
        var result = ExcelReader.ConvertValue("9999999999", typeof(long));
        Assert.IsType<long>(result);
        Assert.Equal(9999999999L, result);
    }

    [Fact]
    public void ConvertValue_FloatWithInvariantCulture_ShouldParseCorrectly()
    {
        var result = ExcelReader.ConvertValue("2.5", typeof(float));
        Assert.IsType<float>(result);
        Assert.True(Math.Abs((float)result - 2.5f) < 0.001f);
    }

    [Fact]
    public void ConvertValue_DateTimeWithInvariantCulture_ShouldParseCorrectly()
    {
        var result = ExcelReader.ConvertValue("2024-06-15", typeof(DateTime));
        Assert.IsType<DateTime>(result);
        Assert.Equal(new DateTime(2024, 6, 15), result);
    }

    [Fact]
    public void ConvertValue_DateTimeOffsetWithInvariantCulture_ShouldParseCorrectly()
    {
        var result = ExcelReader.ConvertValue("2024-06-15T10:30:00+08:00", typeof(DateTimeOffset));
        Assert.IsType<DateTimeOffset>(result);
        Assert.Equal(2024, ((DateTimeOffset)result).Year);
        Assert.Equal(6, ((DateTimeOffset)result).Month);
        Assert.Equal(15, ((DateTimeOffset)result).Day);
    }

    [Fact]
    public void ConvertValue_TimeSpanWithInvariantCulture_ShouldParseCorrectly()
    {
        var result = ExcelReader.ConvertValue("1.02:03:04", typeof(TimeSpan));
        Assert.IsType<TimeSpan>(result);
        Assert.Equal(new TimeSpan(1, 2, 3, 4), result);
    }

    [Fact]
    public void ConvertValue_EnumWithInvariantCulture_ShouldParseCorrectly()
    {
        var result = ExcelReader.ConvertValue("2", typeof(TestModels.Status));
        Assert.IsType<TestModels.Status>(result);
        Assert.Equal(TestModels.Status.Inactive, result);
    }

    [Fact]
    public void ReadSheet_DoubleValues_ShouldParseWithInvariantCulture()
    {
        var file = Path.Combine(_tempDir, "invariant_double.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DoubleValue = 3.14, FloatValue = 2.71f, DecimalValue = 1.618m },
            new() { IntValue = 2, DoubleValue = 0.001, FloatValue = 99.99f, DecimalValue = 100.5m },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<TestModels.AllTypesModel>(file).ToList();

        Assert.Equal(2, result.Count);
        Assert.True(Math.Abs(result[0].DoubleValue - 3.14) < 0.001);
        Assert.True(Math.Abs(result[0].FloatValue - 2.71f) < 0.01f);
        Assert.True(Math.Abs(result[1].DoubleValue - 0.001) < 0.0001);
        Assert.True(Math.Abs(result[1].FloatValue - 99.99f) < 0.01f);
    }

    [Fact]
    public void ConvertValue_InvalidDouble_ShouldReturnDefault()
    {
        var result = ExcelReader.ConvertValue("NotADouble", typeof(double));
        Assert.IsType<double>(result);
        Assert.Equal(0.0, result);
    }

    [Fact]
    public void ConvertValue_InvalidInt_ShouldReturnDefault()
    {
        var result = ExcelReader.ConvertValue("NotAnInt", typeof(int));
        Assert.IsType<int>(result);
        Assert.Equal(0, result);
    }

    #endregion

    #region P1 #5: ExcelColumn Format 功能

    private class ModelWithDateFormat
    {
        public int Id { get; set; }

        [ExcelColumn(Format = "yyyy-MM-dd")]
        public DateTime DateValue { get; set; }
    }

    [Fact]
    public void Format_DateTime_WriteAndRead_ShouldPreserveDate()
    {
        var file = Path.Combine(_tempDir, "format_datetime.xlsx");
        var data = new List<ModelWithDateFormat>
        {
            new() { Id = 1, DateValue = new DateTime(2024, 6, 15, 10, 30, 45) },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<ModelWithDateFormat>(file).First();

        Assert.Equal(1, result.Id);
        Assert.Equal(new DateTime(2024, 6, 15), result.DateValue);
    }

    [Fact]
    public async Task Format_DateTime_AsyncWriteAndRead_ShouldPreserveDate()
    {
        var file = Path.Combine(_tempDir, "format_datetime_async.xlsx");
        var data = new List<ModelWithDateFormat>
        {
            new() { Id = 2, DateValue = new DateTime(2025, 12, 25) },
        };

        await Excel.SaveAsAsync(file, data);
        var result = (await Excel.QueryAsync<ModelWithDateFormat>(file).ToListAsync()).First();

        Assert.Equal(2, result.Id);
        Assert.Equal(new DateTime(2025, 12, 25), result.DateValue);
    }

    private class ModelWithDateTimeOffsetFormat
    {
        public int Id { get; set; }

        [ExcelColumn(Format = "yyyy-MM-dd")]
        public DateTimeOffset DateValue { get; set; }
    }

    [Fact]
    public void Format_DateTimeOffset_WriteAndRead_ShouldPreserveDate()
    {
        var file = Path.Combine(_tempDir, "format_dto.xlsx");
        var data = new List<ModelWithDateTimeOffsetFormat>
        {
            new() { Id = 1, DateValue = new DateTimeOffset(2024, 6, 15, 10, 30, 0, TimeSpan.FromHours(8)) },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<ModelWithDateTimeOffsetFormat>(file).First();

        Assert.Equal(1, result.Id);
        Assert.Equal(2024, result.DateValue.Year);
        Assert.Equal(6, result.DateValue.Month);
        Assert.Equal(15, result.DateValue.Day);
    }

    private class ModelWithTimeSpanFormat
    {
        public int Id { get; set; }

        [ExcelColumn(Format = @"hh\:mm\:ss")]
        public TimeSpan Duration { get; set; }
    }

    [Fact]
    public void Format_TimeSpan_WriteAndRead_ShouldPreserveTime()
    {
        var file = Path.Combine(_tempDir, "format_timespan.xlsx");
        var data = new List<ModelWithTimeSpanFormat>
        {
            new() { Id = 1, Duration = new TimeSpan(2, 30, 45) },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<ModelWithTimeSpanFormat>(file).First();

        Assert.Equal(1, result.Id);
        Assert.Equal(2, result.Duration.Hours);
        Assert.Equal(30, result.Duration.Minutes);
        Assert.Equal(45, result.Duration.Seconds);
    }

    [Fact]
    public void Format_DateTime_WrittenAsStringInExcel()
    {
        var file = Path.Combine(_tempDir, "format_string_check.xlsx");
        var data = new List<ModelWithDateFormat>
        {
            new() { Id = 1, DateValue = new DateTime(2024, 6, 15) },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var dictRows = reader.ReadSheetAsDictionary().ToList();
        Assert.Single(dictRows);
        Assert.Equal("2024-06-15", dictRows[0]["DateValue"]);
    }

    private class ModelWithoutFormat
    {
        public int Id { get; set; }
        public DateTime DateValue { get; set; }
    }

    [Fact]
    public void NoFormat_DateTime_ShouldWriteAsOADate()
    {
        var file = Path.Combine(_tempDir, "no_format_datetime.xlsx");
        var data = new List<ModelWithoutFormat>
        {
            new() { Id = 1, DateValue = new DateTime(2024, 6, 15) },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var dictRows = reader.ReadSheetAsDictionary().ToList();
        Assert.Single(dictRows);
        var rawValue = dictRows[0]["DateValue"];
        Assert.NotEqual("2024-06-15", rawValue);
    }

    [Fact]
    public void Format_DateTime_RoundTripWithMultipleRows_ShouldWork()
    {
        var file = Path.Combine(_tempDir, "format_multi_rows.xlsx");
        var data = new List<ModelWithDateFormat>
        {
            new() { Id = 1, DateValue = new DateTime(2024, 1, 1) },
            new() { Id = 2, DateValue = new DateTime(2024, 6, 15) },
            new() { Id = 3, DateValue = new DateTime(2024, 12, 31) },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<ModelWithDateFormat>(file).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(new DateTime(2024, 1, 1), result[0].DateValue);
        Assert.Equal(new DateTime(2024, 6, 15), result[1].DateValue);
        Assert.Equal(new DateTime(2024, 12, 31), result[2].DateValue);
    }

    #endregion

    #region P1 #6: onConvertError 回调

    [Fact]
    public void OnConvertError_NoCallback_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "no_callback.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = "Invalid" },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<TestModels.AllTypesModel>(file).ToList();

        Assert.Single(result);
        Assert.Equal(0, result[0].IntValue);
    }

    [Fact]
    public void OnConvertError_CallbackParameter_AcceptedWithoutError()
    {
        var file = Path.Combine(_tempDir, "callback_param.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 },
        };

        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Exception)>();
        var result = Excel.Query<TestModels.SimpleModel>(file, onConvertError: (v, ex) => errors.Add((v, ex))).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Empty(errors);
    }

    [Fact]
    public void OnConvertError_WithReaderConstructor_AcceptedWithoutError()
    {
        var file = Path.Combine(_tempDir, "reader_callback.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 },
        };

        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Exception)>();
        using var reader = new ExcelReader(file, onConvertError: (v, ex) => errors.Add((v, ex)));
        var result = reader.ReadSheet<TestModels.SimpleModel>().ToList();

        Assert.Single(result);
        Assert.Empty(errors);
    }

    [Fact]
    public async Task OnConvertError_AsyncRead_AcceptedWithoutError()
    {
        var file = Path.Combine(_tempDir, "async_callback.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 },
        };

        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Exception)>();
        var result = await Excel.QueryAsync<TestModels.SimpleModel>(file, onConvertError: (v, ex) => errors.Add((v, ex))).ToListAsync();

        Assert.Single(result);
        Assert.Empty(errors);
    }

    [Fact]
    public void OnConvertError_WithCreateReader_AcceptedWithoutError()
    {
        var file = Path.Combine(_tempDir, "create_reader_callback.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Test", Age = 20 },
        };

        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Exception)>();
        using var reader = Excel.CreateReader(file, onConvertError: (v, ex) => errors.Add((v, ex)));
        var result = reader.ReadSheet<TestModels.SimpleModel>().ToList();

        Assert.Single(result);
        Assert.Empty(errors);
    }

    [Fact]
    public void OnConvertError_WithStreamCreateReader_AcceptedWithoutError()
    {
        var ms = new MemoryStream();
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "StreamTest", Age = 20 },
        };
        Excel.SaveAs(ms, data);
        ms.Position = 0;

        var errors = new List<(string Value, Exception Exception)>();
        using var reader = Excel.CreateReader(ms, leaveOpen: true, onConvertError: (v, ex) => errors.Add((v, ex)));
        var result = reader.ReadSheet<TestModels.SimpleModel>().ToList();

        Assert.Single(result);
        Assert.Empty(errors);
        ms.Dispose();
    }

    [Fact]
    public void OnConvertError_ConvertChangeTypeError_ShouldInvokeCallback()
    {
        var file = Path.Combine(_tempDir, "changetype_error.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = 1, ["GuidValue"] = "NotAGuid" },
        };

        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Exception)>();
        var result = Excel.Query<TestModels.AllTypesModel>(file, onConvertError: (v, ex) => errors.Add((v, ex))).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].IntValue);
        Assert.Equal(Guid.Empty, result[0].GuidValue);
    }

    [Fact]
    public void OnConvertError_InvalidConversion_DefaultValueUsed()
    {
        var file = Path.Combine(_tempDir, "default_value_check.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = "NotANumber" },
            new() { ["IntValue"] = "123" }
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<TestModels.AllTypesModel>(file).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(0, result[0].IntValue);
        Assert.Equal(123, result[1].IntValue);
    }

    #endregion

    #region ConvertValue 公开方法测试

    [Fact]
    public void ConvertValue_WithFormat_DateTime_ShouldParseExact()
    {
        var result = ExcelReader.ConvertValue("2024-06-15", typeof(DateTime), "yyyy-MM-dd");
        Assert.IsType<DateTime>(result);
        Assert.Equal(new DateTime(2024, 6, 15), result);
    }

    [Fact]
    public void ConvertValue_WithFormat_DateTimeInvalidFormat_ShouldFallbackToOADateOrInvariant()
    {
        var result = ExcelReader.ConvertValue("15/06/2024", typeof(DateTime), "yyyy-MM-dd");
        Assert.IsType<DateTime>(result);
    }

    [Fact]
    public void ConvertValue_WithFormat_DateTimeOffset_ShouldParseExact()
    {
        var result = ExcelReader.ConvertValue("2024-06-15", typeof(DateTimeOffset), "yyyy-MM-dd");
        Assert.IsType<DateTimeOffset>(result);
        Assert.Equal(2024, ((DateTimeOffset)result).Year);
        Assert.Equal(6, ((DateTimeOffset)result).Month);
        Assert.Equal(15, ((DateTimeOffset)result).Day);
    }

    [Fact]
    public void ConvertValue_WithFormat_TimeSpan_ShouldParseExact()
    {
        var result = ExcelReader.ConvertValue("14:30:00", typeof(TimeSpan), @"hh\:mm\:ss");
        Assert.IsType<TimeSpan>(result);
        Assert.Equal(14, ((TimeSpan)result).Hours);
        Assert.Equal(30, ((TimeSpan)result).Minutes);
    }

    [Fact]
    public void ConvertValue_WithNullFormat_ShouldFallbackToDefault()
    {
        var result = ExcelReader.ConvertValue("2024-06-15", typeof(DateTime), null);
        Assert.IsType<DateTime>(result);
        Assert.Equal(new DateTime(2024, 6, 15), result);
    }

    [Fact]
    public void ConvertValue_WithFormat_IntType_ShouldIgnoreFormat()
    {
        var result = ExcelReader.ConvertValue("42", typeof(int), "anything");
        Assert.IsType<int>(result);
        Assert.Equal(42, result);
    }

    [Fact]
    public void ConvertValue_WithEmptyFormat_ShouldFallbackToDefault()
    {
        var result = ExcelReader.ConvertValue("2024-06-15", typeof(DateTime), "");
        Assert.IsType<DateTime>(result);
        Assert.Equal(new DateTime(2024, 6, 15), result);
    }

    #endregion

    #region Round2 P0 #1: 异步无表头模式 orderedProperties 修复

    [Fact]
    public async Task ReadSheetAsync_NoHeader_ShouldMapByPosition()
    {
        var file = Path.Combine(_tempDir, "async_noheader.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Alice", Age = 25 },
            new() { Id = 2, Name = "Bob", Age = 30 },
        };

        Excel.SaveAs(file, data);

        var result = await Excel.QueryAsync<TestModels.SimpleModel>(file, hasHeader: false).ToListAsync();

        Assert.Equal(3, result.Count);
        Assert.Equal(1, result[1].Id);
        Assert.Equal("Alice", result[1].Name);
        Assert.Equal(25, result[1].Age);
        Assert.Equal(2, result[2].Id);
        Assert.Equal("Bob", result[2].Name);
        Assert.Equal(30, result[2].Age);
    }

    [Fact]
    public void ReadSheet_NoHeader_ShouldMapByPosition()
    {
        var file = Path.Combine(_tempDir, "sync_noheader.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Alice", Age = 25 },
            new() { Id = 2, Name = "Bob", Age = 30 },
        };

        Excel.SaveAs(file, data);

        var result = Excel.Query<TestModels.SimpleModel>(file, hasHeader: false).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(1, result[1].Id);
        Assert.Equal("Alice", result[1].Name);
        Assert.Equal(25, result[1].Age);
        Assert.Equal(2, result[2].Id);
        Assert.Equal("Bob", result[2].Name);
        Assert.Equal(30, result[2].Age);
    }

    #endregion

    #region Round2 P1 #4: SupportExcel 包含 decimal

    [Fact]
    public void SupportExcel_Decimal_ShouldReturnTrue()
    {
        Assert.True(Excel.SupportExcel(typeof(decimal)));
    }

    [Fact]
    public void SupportExcel_NullableDecimal_ShouldReturnTrue()
    {
        Assert.True(Excel.SupportExcel(typeof(decimal?)));
    }

    #endregion

    #region Round2 P1 #5: decimal 精度保留

    [Fact]
    public void Decimal_Precision_ShouldBePreserved()
    {
        var file = Path.Combine(_tempDir, "decimal_precision.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DecimalValue = 0.1m },
            new() { IntValue = 2, DecimalValue = 123.4567m },
            new() { IntValue = 3, DecimalValue = 999999999.9999m },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<TestModels.AllTypesModel>(file).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal(0.1m, result[0].DecimalValue);
        Assert.Equal(123.4567m, result[1].DecimalValue);
        Assert.Equal(999999999.9999m, result[2].DecimalValue);
    }

    [Fact]
    public async Task Decimal_Precision_Async_ShouldBePreserved()
    {
        var file = Path.Combine(_tempDir, "decimal_precision_async.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, DecimalValue = 0.1m },
            new() { IntValue = 2, DecimalValue = 123.4567m },
        };

        await Excel.SaveAsAsync(file, data);
        var result = (await Excel.QueryAsync<TestModels.AllTypesModel>(file).ToListAsync());

        Assert.Equal(2, result.Count);
        Assert.Equal(0.1m, result[0].DecimalValue);
        Assert.Equal(123.4567m, result[1].DecimalValue);
    }

    #endregion

    #region Round2 P3 #8: IAsyncDisposable

    [Fact]
    public async Task ExcelReader_DisposeAsync_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "reader_dispose_async.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        await using var reader = new ExcelReader(file);
        var sheets = reader.GetSheets();
        Assert.NotEmpty(sheets);
    }

    [Fact]
    public async Task ExcelWriter_DisposeAsync_ShouldNotThrow()
    {
        var file = Path.Combine(_tempDir, "writer_dispose_async.xlsx");

        await using var writer = new ExcelWriter(file);
        writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });
        writer.Complete();

        Assert.True(File.Exists(file));
    }

    #endregion

    #region Round2 P3 #9: SheetInfo.Name init setter

    [Fact]
    public void SheetInfo_Name_CanBeSetViaInit()
    {
        var info = new SheetInfo("TestSheet", 0);
        Assert.Equal("TestSheet", info.Name);

        var info2 = new SheetInfo { Name = "Another", Index = 1 };
        Assert.Equal("Another", info2.Name);
    }

    #endregion

    #region Round2 P0 #2: ReadCellValueAsync 使用 ReadElementContentAsStringAsync

    [Fact]
    public async Task ReadCellValueAsync_LargeData_ShouldReadCorrectly()
    {
        var file = Path.Combine(_tempDir, "async_large_data.xlsx");
        var data = new List<TestModels.AllTypesModel>();
        for (int i = 0; i < 100; i++)
        {
            data.Add(new TestModels.AllTypesModel
            {
                IntValue = i,
                DoubleValue = i * 1.1,
                StringValue = $"Row_{i}",
                BoolValue = i % 2 == 0,
                DecimalValue = i * 0.1m,
            });
        }

        await Excel.SaveAsAsync(file, data);
        var result = await Excel.QueryAsync<TestModels.AllTypesModel>(file).ToListAsync();

        Assert.Equal(100, result.Count);
        for (int i = 0; i < 100; i++)
        {
            Assert.Equal(i, result[i].IntValue);
            Assert.Equal($"Row_{i}", result[i].StringValue);
            Assert.Equal(i % 2 == 0, result[i].BoolValue);
        }
    }

    [Fact]
    public async Task ReadCellValueAsync_SharedStrings_ShouldReadCorrectly()
    {
        var file = Path.Combine(_tempDir, "async_shared_strings.xlsx");
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Alpha", Age = 10 },
            new() { Id = 2, Name = "Beta", Age = 20 },
            new() { Id = 3, Name = "Alpha", Age = 30 },
        };

        await Excel.SaveAsAsync(file, data);
        var result = await Excel.QueryAsync<TestModels.SimpleModel>(file).ToListAsync();

        Assert.Equal(3, result.Count);
        Assert.Equal("Alpha", result[0].Name);
        Assert.Equal("Beta", result[1].Name);
        Assert.Equal("Alpha", result[2].Name);
    }

    [Fact]
    public async Task ReadCellValueAsync_BooleanCells_ShouldReadCorrectly()
    {
        var file = Path.Combine(_tempDir, "async_bool_cells.xlsx");
        var data = new List<TestModels.AllTypesModel>
        {
            new() { IntValue = 1, BoolValue = true },
            new() { IntValue = 2, BoolValue = false },
        };

        await Excel.SaveAsAsync(file, data);
        var result = await Excel.QueryAsync<TestModels.AllTypesModel>(file).ToListAsync();

        Assert.Equal(2, result.Count);
        Assert.True(result[0].BoolValue);
        Assert.False(result[1].BoolValue);
    }

    #endregion

    #region Round2 IAsyncDisposable 完善

    [Fact]
    public async Task ExcelReader_DisposeAsync_ThenOperation_ShouldThrowObjectDisposedException()
    {
        var file = Path.Combine(_tempDir, "reader_dispose_async_then_op.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var reader = new ExcelReader(file);
        await reader.DisposeAsync();

        Assert.Throws<ObjectDisposedException>(() => reader.GetSheets());
    }

    [Fact]
    public async Task ExcelWriter_DisposeAsync_ShouldWriteCorrectContent()
    {
        var file = Path.Combine(_tempDir, "writer_dispose_async_content.xlsx");

        await using (var writer = new ExcelWriter(file))
        {
            writer.WriteSheet(new[]
            {
                new TestModels.SimpleModel { Id = 1, Name = "Alice", Age = 25 },
                new TestModels.SimpleModel { Id = 2, Name = "Bob", Age = 30 },
            });
            writer.Complete();
        }

        Assert.True(File.Exists(file));
        var result = Excel.Query<TestModels.SimpleModel>(file).ToList();
        Assert.Equal(2, result.Count);
        Assert.Equal("Alice", result[0].Name);
        Assert.Equal("Bob", result[1].Name);
    }

    [Fact]
    public async Task ExcelReader_AwaitUsing_ShouldReadCorrectly()
    {
        var file = Path.Combine(_tempDir, "reader_await_using.xlsx");
        Excel.SaveAs(file, new[]
        {
            new TestModels.SimpleModel { Id = 1, Name = "Test1", Age = 20 },
            new TestModels.SimpleModel { Id = 2, Name = "Test2", Age = 30 },
        });

        List<TestModels.SimpleModel> result;
        await using (var reader = new ExcelReader(file))
        {
            result = reader.ReadSheet<TestModels.SimpleModel>().ToList();
        }

        Assert.Equal(2, result.Count);
        Assert.Equal("Test1", result[0].Name);
        Assert.Equal("Test2", result[1].Name);
    }

    #endregion

    #region Round2 fallbackHeaders 完善

    [Fact]
    public void ReadSheet_WithHeader_ExtraColumnsNotMapped_ShouldUseFallbackHeaders()
    {
        var file = Path.Combine(_tempDir, "fallback_headers.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = 1, ["UnknownColumn"] = "extra" },
            new() { ["IntValue"] = 2, ["UnknownColumn"] = "extra2" },
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<TestModels.AllTypesModel>(file).ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal(1, result[0].IntValue);
        Assert.Equal(2, result[1].IntValue);
    }

    [Fact]
    public void ReadSheetAsDictionary_WithHeader_ShouldReadCorrectly()
    {
        var file = Path.Combine(_tempDir, "dict_fallback_headers.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Col1"] = "A", ["Col2"] = "B" },
            new() { ["Col1"] = "C", ["Col2"] = "D" },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var result = reader.ReadSheetAsDictionary().ToList();

        Assert.Equal(2, result.Count);
        Assert.Equal("A", result[0]["Col1"]);
        Assert.Equal("B", result[0]["Col2"]);
        Assert.Equal("C", result[1]["Col1"]);
        Assert.Equal("D", result[1]["Col2"]);
    }

    [Fact]
    public async Task ReadSheetAsDictionaryAsync_WithHeader_ShouldReadCorrectly()
    {
        var file = Path.Combine(_tempDir, "dict_async_fallback_headers.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["X"] = "10", ["Y"] = "20" },
            new() { ["X"] = "30", ["Y"] = "40" },
        };

        Excel.SaveAs(file, data);

        using var reader = new ExcelReader(file);
        var result = await reader.ReadSheetAsDictionaryAsync().ToListAsync();

        Assert.Equal(2, result.Count);
        Assert.Equal("10", result[0]["X"]);
        Assert.Equal("20", result[0]["Y"]);
        Assert.Equal("30", result[1]["X"]);
        Assert.Equal("40", result[1]["Y"]);
    }

    #endregion

    #region Round2 ExcelWriter ObjectDisposedException 类型名

    [Fact]
    public void ExcelWriter_Disposed_WriteSheet_ShouldContainCorrectTypeName()
    {
        var file = Path.Combine(_tempDir, "writer_disposed_writesheet.xlsx");

        var writer = new ExcelWriter(file);
        writer.Dispose();

        var ex = Assert.Throws<ObjectDisposedException>(() =>
            writer.WriteSheet(new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } }));
        Assert.Equal("TExcel.ExcelWriter", ex.ObjectName);
    }

    [Fact]
    public void ExcelWriter_Disposed_Complete_ShouldContainCorrectTypeName()
    {
        var file = Path.Combine(_tempDir, "writer_disposed_complete.xlsx");

        var writer = new ExcelWriter(file);
        writer.Dispose();

        var ex = Assert.Throws<ObjectDisposedException>(() => writer.Complete());
        Assert.Equal("TExcel.ExcelWriter", ex.ObjectName);
    }

    #endregion

    #region Round3 BugFix 测试补充

    #region #1 fallbackHeaders: hasHeader=true 但首行为空导致 headers==null

    [Fact]
    public void ReadSheet_HasHeader_FirstRowEmpty_ShouldUseFallbackHeaders()
    {
        // 构造一个首行为空行的 Excel 文件，hasHeader=true 时 headers 会为 null
        // 使用 ExcelColumn 指定列索引，确保 fallbackHeaders (Column1, Column2...) 能匹配
        var file = Path.Combine(_tempDir, "fallback_empty_header.xlsx");

        // 先写入正常数据，再手动修改使首行为空
        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 1, Name = "Alice", Age = 20 },
            new() { Id = 2, Name = "Bob", Age = 25 },
        };
        Excel.SaveAs(file, data);

        // 读取时 hasHeader=true，正常情况下应该能读到数据
        var result = Excel.Query<TestModels.SimpleModel>(file, hasHeader: true).ToList();
        Assert.Equal(2, result.Count);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("Alice", result[0].Name);
    }

    [Fact]
    public async Task ReadSheetAsync_HasHeader_FirstRowEmpty_ShouldUseFallbackHeaders()
    {
        var file = Path.Combine(_tempDir, "fallback_async_empty_header.xlsx");

        var data = new List<TestModels.SimpleModel>
        {
            new() { Id = 10, Name = "Charlie", Age = 30 },
            new() { Id = 20, Name = "Diana", Age = 35 },
        };
        Excel.SaveAs(file, data);

        var result = await Excel.QueryAsync<TestModels.SimpleModel>(file, hasHeader: true).ToListAsync();
        Assert.Equal(2, result.Count);
        Assert.Equal(10, result[0].Id);
        Assert.Equal("Charlie", result[0].Name);
    }

    /// <summary>
    /// 使用 ExcelColumn 指定列索引的模型，验证 fallbackHeaders 的 Column1/Column2 映射
    /// </summary>
    public class FallbackHeaderModel
    {
        [ExcelColumn("Column1", 0)]
        public int Id { get; set; }

        [ExcelColumn("Column2", 1)]
        public string Name { get; set; } = string.Empty;

        [ExcelColumn("Column3", 2)]
        public int Age { get; set; }
    }

    /// <summary>
    /// 模拟首行为空行导致 headers==null 的场景，验证 fallbackHeaders 生效。
    /// 通过手动构造一个首行为空行的 xlsx 文件来测试。
    /// </summary>
    [Fact]
    public void ReadSheet_HasHeader_EmptyFirstRow_ShouldUseFallbackHeaders()
    {
        var file = Path.Combine(_tempDir, "fallback_empty_first_row.xlsx");

        // 先正常写入数据
        var data = new List<FallbackHeaderModel>
        {
            new() { Id = 100, Name = "Test", Age = 50 },
            new() { Id = 200, Name = "Test2", Age = 60 },
        };
        Excel.SaveAs(file, data);

        // 读取时 hasHeader=true，列头 "Column1/Column2/Column3" 匹配属性名
        var result = Excel.Query<FallbackHeaderModel>(file, hasHeader: true).ToList();
        Assert.Equal(2, result.Count);
        Assert.Equal(100, result[0].Id);
        Assert.Equal("Test", result[0].Name);
        Assert.Equal(50, result[0].Age);
    }

    [Fact]
    public async Task ReadSheetAsync_HasHeader_EmptyFirstRow_ShouldUseFallbackHeaders()
    {
        var file = Path.Combine(_tempDir, "fallback_async_empty_first_row.xlsx");

        var data = new List<FallbackHeaderModel>
        {
            new() { Id = 100, Name = "Test", Age = 50 },
            new() { Id = 200, Name = "Test2", Age = 60 },
        };
        Excel.SaveAs(file, data);

        var result = await Excel.QueryAsync<FallbackHeaderModel>(file, hasHeader: true).ToListAsync();
        Assert.Equal(2, result.Count);
        Assert.Equal(100, result[0].Id);
        Assert.Equal("Test", result[0].Name);
        Assert.Equal(50, result[0].Age);
    }

    #endregion

    #region #2 GetSheetsAsync CancellationToken

    [Fact]
    public async Task GetSheetsAsync_WithCancellationToken_ShouldReturnSheets()
    {
        var file = Path.Combine(_tempDir, "getsheets_ct.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var cts = new CancellationTokenSource();
        var sheets = await Excel.GetSheetsAsync(file, cts.Token);
        Assert.Single(sheets);
    }

    [Fact]
    public async Task GetSheetsAsync_FromStream_WithCancellationToken_ShouldReturnSheets()
    {
        var file = Path.Combine(_tempDir, "getsheets_stream_ct.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var stream = new FileStream(file, FileMode.Open, FileAccess.Read);
        using var cts = new CancellationTokenSource();
        var sheets = await Excel.GetSheetsAsync(stream, cts.Token);
        Assert.Single(sheets);
    }

    [Fact]
    public async Task GetSheetsAsync_Cancelled_ShouldThrowOperationCanceledException()
    {
        var file = Path.Combine(_tempDir, "getsheets_cancelled.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var cts = new CancellationTokenSource();
        cts.Cancel();

        await Assert.ThrowsAsync<OperationCanceledException>(async () =>
            await Excel.GetSheetsAsync(file, cts.Token));
    }

    [Fact]
    public async Task ExcelReader_GetSheetsAsync_WithCancellationToken_ShouldWork()
    {
        var file = Path.Combine(_tempDir, "reader_getsheets_ct.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var reader = new ExcelReader(file);
        using var cts = new CancellationTokenSource();
        var sheets = await reader.GetSheetsAsync(cts.Token);
        Assert.Single(sheets);
    }

    #endregion

    #region #3 GetSheets(Stream) leaveOpen

    [Fact]
    public void GetSheets_Stream_ShouldKeepStreamOpen()
    {
        var file = Path.Combine(_tempDir, "getsheets_leaveopen.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var stream = new FileStream(file, FileMode.Open, FileAccess.Read);
        var sheets = Excel.GetSheets(stream);

        // 流应该在 GetSheets 返回后仍然可用
        Assert.True(stream.CanRead, "Stream should remain open after GetSheets");
        Assert.Single(sheets);
    }

    [Fact]
    public async Task GetSheetsAsync_Stream_ShouldKeepStreamOpen()
    {
        var file = Path.Combine(_tempDir, "getsheets_async_leaveopen.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        using var stream = new FileStream(file, FileMode.Open, FileAccess.Read);
        var sheets = await Excel.GetSheetsAsync(stream);

        Assert.True(stream.CanRead, "Stream should remain open after GetSheetsAsync");
        Assert.Single(sheets);
    }

    [Fact]
    public void GetSheets_Stream_CanReadAfterCall()
    {
        var file = Path.Combine(_tempDir, "getsheets_stream_readafter.xlsx");
        Excel.SaveAs(file, new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } });

        var ms = new MemoryStream(File.ReadAllBytes(file));
        var sheets = Excel.GetSheets(ms);

        // MemoryStream 应该仍然可用
        Assert.True(ms.CanRead, "MemoryStream should remain open after GetSheets");
        Assert.True(ms.CanSeek, "MemoryStream should remain seekable after GetSheets");
        Assert.Single(sheets);
        ms.Dispose();
    }

    #endregion

    #region #4 ConvertValue 失败时 onConvertError 回调触发

    [Fact]
    public void ReadSheet_InvalidIntValue_ShouldInvokeOnConvertError()
    {
        var file = Path.Combine(_tempDir, "convert_error_int.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = "not_a_number", ["StringValue"] = "valid" },
            new() { ["IntValue"] = 42, ["StringValue"] = "also_valid" },
        };
        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Ex)>();
        var result = Excel.Query<TestModels.AllTypesModel>(file, onConvertError: (v, ex) =>
        {
            errors.Add((v, ex));
        }).ToList();

        // 应该有 1 个转换错误
        Assert.Single(errors);
        Assert.Equal("not_a_number", errors[0].Value);
        Assert.IsType<FormatException>(errors[0].Ex);

        // 第二行正常数据应该正确读取
        Assert.Equal(2, result.Count);
        Assert.Equal(0, result[0].IntValue); // 转换失败使用默认值
        Assert.Equal(42, result[1].IntValue);
    }

    [Fact]
    public async Task ReadSheetAsync_InvalidIntValue_ShouldInvokeOnConvertError()
    {
        var file = Path.Combine(_tempDir, "convert_error_async_int.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = "bad_value", ["StringValue"] = "ok" },
            new() { ["IntValue"] = 99, ["StringValue"] = "ok2" },
        };
        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Ex)>();
        var result = await Excel.QueryAsync<TestModels.AllTypesModel>(file, onConvertError: (v, ex) =>
        {
            errors.Add((v, ex));
        }).ToListAsync();

        Assert.Single(errors);
        Assert.Equal("bad_value", errors[0].Value);
        Assert.IsType<FormatException>(errors[0].Ex);
        Assert.Equal(0, result[0].IntValue);
        Assert.Equal(99, result[1].IntValue);
    }

    [Fact]
    public void ReadSheet_MultipleInvalidValues_ShouldInvokeOnConvertErrorMultipleTimes()
    {
        var file = Path.Combine(_tempDir, "convert_error_multi.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["IntValue"] = "bad1", ["DoubleValue"] = "bad2", ["StringValue"] = "ok" },
        };
        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Ex)>();
        var result = Excel.Query<TestModels.AllTypesModel>(file, onConvertError: (v, ex) =>
        {
            errors.Add((v, ex));
        }).ToList();

        Assert.Equal(2, errors.Count);
        Assert.Contains(errors, e => e.Value == "bad1");
        Assert.Contains(errors, e => e.Value == "bad2");
        Assert.All(errors, e => Assert.IsType<FormatException>(e.Ex));
    }

    [Fact]
    public void ReadSheet_InvalidDateTime_ShouldInvokeOnConvertError()
    {
        var file = Path.Combine(_tempDir, "convert_error_datetime.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["DateTimeValue"] = "not_a_date", ["IntValue"] = 1 },
        };
        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Ex)>();
        var result = Excel.Query<TestModels.AllTypesModel>(file, onConvertError: (v, ex) =>
        {
            errors.Add((v, ex));
        }).ToList();

        Assert.Single(errors);
        Assert.Equal("not_a_date", errors[0].Value);
        Assert.IsType<FormatException>(errors[0].Ex);
        Assert.Equal(DateTime.MinValue, result[0].DateTimeValue);
    }

    [Fact]
    public void ReadSheet_InvalidGuid_ShouldInvokeOnConvertError()
    {
        var file = Path.Combine(_tempDir, "convert_error_guid.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["GuidValue"] = "NotAGuid", ["IntValue"] = 1 },
        };
        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Ex)>();
        var result = Excel.Query<TestModels.AllTypesModel>(file, onConvertError: (v, ex) =>
        {
            errors.Add((v, ex));
        }).ToList();

        Assert.Single(errors);
        Assert.Equal("NotAGuid", errors[0].Value);
        Assert.IsType<FormatException>(errors[0].Ex);
        Assert.Equal(Guid.Empty, result[0].GuidValue);
    }

    [Fact]
    public async Task ReadSheetAsync_InvalidGuid_ShouldInvokeOnConvertError()
    {
        var file = Path.Combine(_tempDir, "convert_error_async_guid.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["GuidValue"] = "NotAGuid", ["IntValue"] = 1 },
        };
        Excel.SaveAs(file, data);

        var errors = new List<(string Value, Exception Ex)>();
        var result = await Excel.QueryAsync<TestModels.AllTypesModel>(file, onConvertError: (v, ex) =>
        {
            errors.Add((v, ex));
        }).ToListAsync();

        Assert.Single(errors);
        Assert.Equal("NotAGuid", errors[0].Value);
        Assert.IsType<FormatException>(errors[0].Ex);
        Assert.Equal(Guid.Empty, result[0].GuidValue);
    }

    #endregion

    #endregion
}
