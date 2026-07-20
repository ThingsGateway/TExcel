//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

using System.IO.Compression;
using System.Reflection;
using System.Xml.Linq;

namespace TExcel.Test;

public sealed class OpenXmlCompatibilityFixTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), $"OpenXmlCompatibilityFixTests_{Guid.NewGuid():N}");

    public OpenXmlCompatibilityFixTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, true);
    }

    [Fact]
    public void SharedStrings_Count_ShouldUseReferenceCount()
    {
        var file = Path.Combine(_tempDir, "shared_strings_count.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Name"] = "Same", ["City"] = "Same" },
            new() { ["Name"] = "Same", ["City"] = "Other" }
        };

        Excel.SaveAs(file, data);

        using var zip = ZipFile.OpenRead(file);
        var entry = zip.GetEntry("xl/sharedStrings.xml");
        Assert.NotNull(entry);

        using var stream = entry.Open();
        var document = XDocument.Load(stream);
        var root = document.Root!;

        Assert.Equal("6", root.Attribute("count")?.Value);
        Assert.Equal("4", root.Attribute("uniqueCount")?.Value);
    }

    [Fact]
    public void ReadSheet_InlineString_ShouldReadExternalWorkbook()
    {
        var file = Path.Combine(_tempDir, "inline_string.xlsx");
        CreateInlineStringWorkbook(file, includeLeadingEmptyRow: false);

        var result = Excel.Query<TestModels.SimpleModel>(file).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("Alice", result[0].Name);
        Assert.Equal(42, result[0].Age);
    }

    [Fact]
    public async Task ReadSheetAsync_InlineString_ShouldReadExternalWorkbook()
    {
        var file = Path.Combine(_tempDir, "inline_string_async.xlsx");
        CreateInlineStringWorkbook(file, includeLeadingEmptyRow: false);

        var result = await Excel.QueryAsync<TestModels.SimpleModel>(file).ToListAsync();

        Assert.Single(result);
        Assert.Equal("Alice", result[0].Name);
    }

    [Fact]
    public void ReadSheet_WithLeadingEmptyRows_ShouldUseFirstNonEmptyRowAsHeader()
    {
        var file = Path.Combine(_tempDir, "leading_empty_header.xlsx");
        CreateInlineStringWorkbook(file, includeLeadingEmptyRow: true);

        var result = Excel.Query<TestModels.SimpleModel>(file, hasHeader: true).ToList();
        using var reader = Excel.CreateReader(file);
        var arrayRows = reader.ReadSheetAsArray(hasHeader: true).ToList();

        Assert.Single(result);
        Assert.Equal(1, result[0].Id);
        Assert.Equal("Alice", result[0].Name);
        Assert.Equal(42, result[0].Age);
        Assert.Single(arrayRows);
        Assert.Equal("Alice", arrayRows[0][1]);
    }

    [Fact]
    public void WriteSheet_InvalidAndDuplicateSheetNames_ShouldThrow()
    {
        var data = new[] { new TestModels.SimpleModel { Id = 1, Name = "A", Age = 10 } };

        using (var writer = new ExcelWriter(new MemoryStream()))
        {
            Assert.Throws<ArgumentException>(() => writer.WriteSheet(data, "Bad/Name"));
        }

        using (var writer = new ExcelWriter(new MemoryStream()))
        {
            Assert.Throws<ArgumentException>(() => writer.WriteSheet(data, new string('A', 32)));
        }

        using (var writer = new ExcelWriter(new MemoryStream()))
        {
            writer.WriteSheet(data, "Data");
            Assert.Throws<ArgumentException>(() => writer.WriteSheet(data, "data"));
        }
    }

    [Fact]
    public void WriteSheet_ColumnLimit_ShouldThrow()
    {
        var file = Path.Combine(_tempDir, "too_many_columns.xlsx");
        var columns = Enumerable.Range(0, 16_385)
            .ToDictionary(static index => $"C{index}", static _ => (IEnumerable<object?>)Array.Empty<object?>());

        Assert.Throws<ArgumentOutOfRangeException>(() => Excel.SaveAs(file, columns));
    }

    [Fact]
    public void CellReference_RowAndColumnLimits_ShouldThrow()
    {
        var helperType = typeof(Excel).Assembly.GetType("TExcel.Internal.CellReferenceHelper", throwOnError: true)!;
        var getCellReference = helperType.GetMethod("GetCellReference", BindingFlags.Public | BindingFlags.Static)!;

        Assert.Equal("XFD1048576", getCellReference.Invoke(null, [1_048_575, 16_383]));

        var rowException = Assert.Throws<TargetInvocationException>(() => getCellReference.Invoke(null, [1_048_576, 0]));
        var columnException = Assert.Throws<TargetInvocationException>(() => getCellReference.Invoke(null, [0, 16_384]));
        Assert.IsType<ArgumentOutOfRangeException>(rowException.InnerException);
        Assert.IsType<ArgumentOutOfRangeException>(columnException.InnerException);
    }

    [Fact]
    public void ReadSheet_ByteArrayProperty_ShouldRoundTripBase64()
    {
        var file = Path.Combine(_tempDir, "byte_array_poco.xlsx");
        var bytes = new byte[] { 1, 2, 3, 4, 5, 255, 0, 128 };
        var data = new List<BinaryModel>
        {
            new() { Id = 1, Data = bytes }
        };

        Excel.SaveAs(file, data);
        var result = Excel.Query<BinaryModel>(file).Single();

        Assert.Equal(1, result.Id);
        Assert.Equal(bytes, result.Data);
    }

    [Fact]
    public void ExcelColumnAttribute_ShouldOnlyAllowProperties()
    {
        var usage = typeof(ExcelColumnAttribute).GetCustomAttribute<AttributeUsageAttribute>();

        Assert.NotNull(usage);
        Assert.True(usage.ValidOn.HasFlag(AttributeTargets.Property));
        Assert.False(usage.ValidOn.HasFlag(AttributeTargets.Field));
    }

    [Fact]
    public void WriteColumns_EmptyColumns_ShouldNotWriteDataRow()
    {
        var file = Path.Combine(_tempDir, "empty_columns.xlsx");
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["A"] = Array.Empty<object?>(),
            ["B"] = Array.Empty<object?>()
        };

        Excel.SaveAs(file, columns, printHeader: false);
        using var reader = Excel.CreateReader(file);
        var rows = reader.ReadSheetAsArray(hasHeader: false).ToList();

        Assert.Empty(rows);
    }

    [Fact]
    public void WriteColumns_Exception_ShouldDisposeEnumerators()
    {
        var file = Path.Combine(_tempDir, "dispose_enumerators.xlsx");
        var throwingEnumerable = new ThrowingEnumerable();
        var columns = new Dictionary<string, IEnumerable<object?>>
        {
            ["A"] = throwingEnumerable
        };

        Assert.Throws<InvalidOperationException>(() => Excel.SaveAs(file, columns, printHeader: false));
        Assert.True(throwingEnumerable.Disposed);
    }

    private static void CreateInlineStringWorkbook(string file, bool includeLeadingEmptyRow)
    {
        using var zip = ZipFile.Open(file, ZipArchiveMode.Create);
        AddEntry(zip, "[Content_Types].xml", """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Default Extension="xml" ContentType="application/xml"/>
              <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
              <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            </Types>
            """);
        AddEntry(zip, "_rels/.rels", """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>
            """);
        AddEntry(zip, "xl/workbook.xml", """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
            </workbook>
            """);
        AddEntry(zip, "xl/_rels/workbook.xml.rels", """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
            </Relationships>
            """);

        var headerRowIndex = includeLeadingEmptyRow ? 2 : 1;
        var dataRowIndex = headerRowIndex + 1;
        var leadingRow = includeLeadingEmptyRow ? "<row r=\"1\"/>" : string.Empty;
        var sheetXml = $$"""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <sheetData>
                {{leadingRow}}
                <row r="{{headerRowIndex}}">
                  <c r="A{{headerRowIndex}}" t="inlineStr"><is><t>Id</t></is></c>
                  <c r="B{{headerRowIndex}}" t="inlineStr"><is><t>Name</t></is></c>
                  <c r="C{{headerRowIndex}}" t="inlineStr"><is><t>Age</t></is></c>
                </row>
                <row r="{{dataRowIndex}}">
                  <c r="A{{dataRowIndex}}"><v>1</v></c>
                  <c r="B{{dataRowIndex}}" t="inlineStr"><is><r><t>Ali</t></r><r><t>ce</t></r></is></c>
                  <c r="C{{dataRowIndex}}"><v>42</v></c>
                </row>
              </sheetData>
            </worksheet>
            """;
        AddEntry(zip, "xl/worksheets/sheet1.xml", sheetXml);
    }

    private static void AddEntry(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name, CompressionLevel.Fastest);
        using var writer = new StreamWriter(entry.Open());
        writer.Write(content);
    }

    private sealed class BinaryModel
    {
        public int Id { get; set; }

        public byte[] Data { get; set; } = [];
    }

    private sealed class ThrowingEnumerable : IEnumerable<object?>
    {
        public bool Disposed { get; private set; }

        public IEnumerator<object?> GetEnumerator() => new Enumerator(this);

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

        private sealed class Enumerator(ThrowingEnumerable owner) : IEnumerator<object?>
        {
            private int _moveCount;

            public object? Current => "value";

            object? System.Collections.IEnumerator.Current => Current;

            public bool MoveNext()
            {
                if (_moveCount++ == 0)
                    return true;

                throw new InvalidOperationException("Enumerator failure");
            }

            public void Reset() => throw new NotSupportedException();

            public void Dispose()
            {
                owner.Disposed = true;
            }
        }
    }
}
