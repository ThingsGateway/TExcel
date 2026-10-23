using System.IO.Compression;
using System.Net;
using System.Security.Authentication;
using System.Xml.Linq;

namespace TExcel.Test;

/// <summary>验证枚举下拉在流式写入、空模板和多表回导中的真实文件契约。</summary>
public sealed class ExcelEnumValidationTests
{
    /// <summary>覆盖同步及两种异步实体写入，防止空枚举列、追加行或无表头导出丢失校验。</summary>
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public async Task TypedSheets_PreserveEnumValidationAndRoundTrip(int mode)
    {
        using var stream = new MemoryStream();
        var rows = new[] { new EnumRow { Day = DayOfWeek.Friday, Status = HttpStatusCode.NetworkAuthenticationRequired } };
        using (var writer = new ExcelWriter(stream, leaveOpen: true))
        {
            if (mode == 0)
            {
                writer.WriteSheet(Array.Empty<EnumRow>(), "Input");
                writer.AppendSheet(rows);
            }
            else if (mode == 1)
            {
                await writer.WriteSheetAsync(Array.Empty<EnumRow>(), "Input");
                await writer.AppendSheetAsync(rows);
            }
            else
            {
                await writer.WriteSheetAsync(AsAsync(Array.Empty<EnumRow>()), "Input");
                await writer.AppendSheetAsync(AsAsync(rows));
            }
            writer.WriteSheet(new[] { new EnumRow() }, "_TExcelEnums", printHeader: false);
            await writer.CompleteAsync();
        }

        using (var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true))
        {
            var input = ReadXml(archive, "xl/worksheets/sheet1.xml");
            var validations = input.Descendants().Where(element => element.Name.LocalName == "dataValidation").ToArray();
            Assert.Equal(2, validations.Length);
            Assert.Equal("A2:A1048576", (string?)validations[0].Attribute("sqref"));
            Assert.Equal("0", (string?)validations[0].Attribute("allowBlank"));
            Assert.Equal("B2:B1048576", (string?)validations[1].Attribute("sqref"));
            Assert.Equal("1", (string?)validations[1].Attribute("allowBlank"));
            Assert.All(validations, validation => Assert.Equal("0", (string?)validation.Attribute("showDropDown")));
            var noHeader = ReadXml(archive, "xl/worksheets/sheet2.xml");
            Assert.Equal("A1:A1048576", (string?)noHeader.Descendants().First(element => element.Name.LocalName == "dataValidation").Attribute("sqref"));
            var workbook = ReadXml(archive, "xl/workbook.xml");
            var hidden = Assert.Single(workbook.Descendants(), element => element.Name.LocalName == "sheet" && (string?)element.Attribute("state") == "veryHidden");
            Assert.Equal("_TExcelEnums1", (string?)hidden.Attribute("name"));
            Assert.Equal(2, workbook.Descendants().Count(element => element.Name.LocalName == "definedName"));
            Assert.True(string.Join(',', Enum.GetNames<HttpStatusCode>()).Length > 255);
            Assert.Contains("NetworkAuthenticationRequired", ReadXml(archive, "xl/sharedStrings.xml").Root!.Value);
        }
        stream.Position = 0;
        using var reader = new ExcelReader(stream, leaveOpen: true);
        Assert.Single(reader.GetSheets(), sheet => sheet.IsHidden);
        var imported = Assert.Single(reader.ReadSheet<EnumRow>("Input"));
        Assert.Equal(DayOfWeek.Friday, imported.Day);
        Assert.Equal(HttpStatusCode.NetworkAuthenticationRequired, imported.Status);
    }

    /// <summary>验证字典和列集合从后续非空值识别枚举，并在切换工作表时清除上一表的校验。</summary>
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public async Task DictionaryAndColumnSheets_DiscoverEnumsAfterNull(int mode)
    {
        using var stream = new MemoryStream();
        IDictionary<string, object?>[] rows = [new Dictionary<string, object?> { ["Day"] = null }, new Dictionary<string, object?> { ["Day"] = DayOfWeek.Monday }];
        using (var writer = new ExcelWriter(stream, leaveOpen: true))
        {
            if (mode == 0)
                writer.WriteSheet(rows);
            else if (mode == 1)
                await writer.WriteSheetAsync(rows);
            else if (mode == 2)
                await writer.WriteSheetAsync(AsAsync(rows));
            else
                await writer.WriteSheetAsync(new Dictionary<string, IEnumerable<object?>> { ["Day"] = new object?[] { null, DayOfWeek.Monday } });
            writer.WriteSheet(new Dictionary<string, IEnumerable<object?>> { ["Text"] = new object?[] { "value" } }, "Text");
            writer.Complete();
        }
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        var validation = Assert.Single(ReadXml(archive, "xl/worksheets/sheet1.xml").Descendants(), element => element.Name.LocalName == "dataValidation");
        Assert.Equal("A2:A1048576", (string?)validation.Attribute("sqref"));
        Assert.DoesNotContain(ReadXml(archive, "xl/worksheets/sheet2.xml").Descendants(), element => element.Name.LocalName == "dataValidation");
    }

    /// <summary>空字典模板可显式声明类型，全部为空的可空实体枚举仍生成可用下拉。</summary>
    [Fact]
    public void EmptyTemplates_PreserveDeclaredEnumTypes()
    {
        using var stream = new MemoryStream();
        using (var writer = new ExcelWriter(stream, leaveOpen: true))
        {
            writer.WriteSheet(new Dictionary<string, IEnumerable<object?>> { ["Status"] = Array.Empty<object?>() });
            writer.SetEnumColumn(0, typeof(HttpStatusCode?));
            writer.WriteSheet(new[] { new EnumRow() }, "Nullable");
        }
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        Assert.Single(ReadXml(archive, "xl/worksheets/sheet1.xml").Descendants(), element => element.Name.LocalName == "dataValidation");
        Assert.Equal(2, ReadXml(archive, "xl/worksheets/sheet2.xml").Descendants().Count(element => element.Name.LocalName == "dataValidation"));
    }

    /// <summary>后续工作表和追加行中的 TLS 组合值也必须进入共享下拉，且重复值只保存一次。</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FlagCombinations_RemainSelectableAcrossSheets(bool asynchronous)
    {
        using var stream = new MemoryStream();
        var combined = SslProtocols.Tls12 | SslProtocols.Tls13;
        using (var writer = new ExcelWriter(stream, leaveOpen: true))
        {
            writer.WriteSheet(new[] { new FlagsRow { Protocol = SslProtocols.Tls12 } }, "First");
            writer.WriteSheet(Array.Empty<FlagsRow>(), "Later");
            var rows = new[] { new FlagsRow { Protocol = combined }, new FlagsRow { Protocol = combined } };
            if (asynchronous)
            {
                await writer.AppendSheetAsync(AsAsync(rows));
                await writer.CompleteAsync();
            }
            else
            {
                writer.AppendSheet(rows);
                writer.Complete();
            }
        }

        using (var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true))
        {
            var strings = ReadXml(archive, "xl/sharedStrings.xml").Root!.Elements().Select(element => element.Value).ToArray();
            var options = ReadXml(archive, "xl/worksheets/sheet3.xml").Descendants()
                .Where(element => element.Name.LocalName == "v")
                .Select(element => strings[int.Parse(element.Value, System.Globalization.CultureInfo.InvariantCulture)])
                .ToArray();
            Assert.Single(options, value => value == combined.ToString());
            var definedName = Assert.Single(ReadXml(archive, "xl/workbook.xml").Descendants(), element => element.Name.LocalName == "definedName");
            Assert.EndsWith($"$1:$A${options.Length}", definedName.Value);
        }
        stream.Position = 0;
        using var reader = new ExcelReader(stream, leaveOpen: true);
        var imported = reader.ReadSheet<FlagsRow>("Later").ToArray();
        Assert.Equal(2, imported.Length);
        Assert.All(imported, row => Assert.Equal(combined, row.Protocol));
    }

    /// <summary>不同标志枚举即使底层数值相同，也必须独立缓存文本并保持正确回导。</summary>
    [Fact]
    public void FlagTypes_WithEqualValues_RoundTripIndependently()
    {
        using var stream = new MemoryStream();
        using (var writer = new ExcelWriter(stream, leaveOpen: true))
            writer.WriteSheet(new[] { new MixedFlagsRow { Access = FileAccess.Read, Target = AttributeTargets.Assembly } }, "Flags");

        stream.Position = 0;
        using var reader = new ExcelReader(stream, leaveOpen: true);
        var imported = Assert.Single(reader.ReadSheet<MixedFlagsRow>("Flags"));
        Assert.Equal(FileAccess.Read, imported.Access);
        Assert.Equal(AttributeTargets.Assembly, imported.Target);
    }

    /// <summary>按实际包内容解析 XML，避免仅验证写入器的内部状态。</summary>
    private static XDocument ReadXml(ZipArchive archive, string path)
    {
        using var stream = archive.GetEntry(path)!.Open();
        return XDocument.Load(stream);
    }

    /// <summary>提供异步行源以覆盖真正的异步枚举入口。</summary>
    private static async IAsyncEnumerable<T> AsAsync<T>(IEnumerable<T> rows)
    {
        await Task.Yield();
        foreach (var row in rows)
            yield return row;
    }

    /// <summary>声明确定的列顺序，并保留始终为空的可空枚举供模板验证。</summary>
    public sealed class EnumRow
    {
        /// <summary>必填枚举用于核对非空校验及追加后的值。</summary>
        [ExcelColumn(Order = 0)]
        public DayOfWeek Day { get; set; }

        /// <summary>较长的选项集合必须通过命名区域保存，允许保持空值。</summary>
        [ExcelColumn(Order = 1)]
        public HttpStatusCode? Status { get; set; }
    }

    /// <summary>模拟 Gateway MQTT 属性中允许同时启用多个 TLS 协议版本的枚举列。</summary>
    public sealed class FlagsRow
    {
        /// <summary>组合值必须与单个协议版本一样可以在下拉中选回。</summary>
        public SslProtocols Protocol { get; set; }
    }

    /// <summary>使用底层数值均为一但名称不同的标志枚举，验证文本缓存按类型隔离。</summary>
    public sealed class MixedFlagsRow
    {
        /// <summary>只读文件访问用于写入第一个数值为一的标志。</summary>
        public FileAccess Access { get; set; }

        /// <summary>程序集目标用于核对第二个同数值标志没有误用文件访问文本。</summary>
        public AttributeTargets Target { get; set; }
    }
}
