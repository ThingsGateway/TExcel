using System.IO.Compression;

namespace TExcel.Test;

/// <summary>在格式解析前核对实际压缩结构、预算、取消及输入流所有权。</summary>
public sealed class ExcelArchiveValidatorTests
{
    /// <summary>正常工作簿校验后复位且保持可读，后续正式读取不需要重新接收正文。</summary>
    [Fact]
    public async Task ValidationPreservesAndRewindsTheInput()
    {
        using var stream = await WorkbookAsync();
        stream.Position = stream.Length;
        ExcelArchiveValidator.ValidateMetadata(stream, new(100, 1024 * 1024, 4 * 1024 * 1024, 100), TestContext.Current.CancellationToken);
        Assert.True(stream.CanRead);
        Assert.Equal(0, stream.Position);
        await ExcelArchiveValidator.ValidateAsync(stream, new(100, 1024 * 1024, 4 * 1024 * 1024, 100), TestContext.Current.CancellationToken);
        Assert.Equal(0, stream.Position);
        using var reader = new ExcelReader(stream, leaveOpen: true);
        Assert.Equal("Catalog", Assert.Single(reader.GetSheets()).Name);
    }

    /// <summary>目录、单条目和总展开量独立受限，不能只凭 ZIP 文件压缩后大小放行。</summary>
    [Theory]
    [InlineData(1, 1048576, 4194304)]
    [InlineData(100, 1, 4194304)]
    [InlineData(100, 1048576, 1)]
    public async Task EachArchiveBudgetRejectsTheWorkbook(int entries, long entryBytes, long expandedBytes)
    {
        using var stream = await WorkbookAsync();
        Assert.Throws<InvalidDataException>(() => ExcelArchiveValidator.ValidateMetadata(stream, new(entries, entryBytes, expandedBytes, 100), TestContext.Current.CancellationToken));
        await Assert.ThrowsAsync<InvalidDataException>(() => ExcelArchiveValidator.ValidateAsync(stream, new(entries, entryBytes, expandedBytes, 100), TestContext.Current.CancellationToken));
        Assert.True(stream.CanRead);
        Assert.Equal(0, stream.Position);
    }

    /// <summary>大小写或斜杠不同的同一条目仍是重复，不能在验证和真实读取阶段解析成不同事实。</summary>
    [Fact]
    public async Task DuplicateArchiveNamesAreRejected()
    {
        using var stream = await WorkbookAsync();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
            archive.CreateEntry("XL/workbook.xml");
        Assert.Throws<InvalidDataException>(() => ExcelArchiveValidator.ValidateMetadata(stream, new(100, 1048576, 4194304, 100), TestContext.Current.CancellationToken));
        await Assert.ThrowsAsync<InvalidDataException>(() => ExcelArchiveValidator.ValidateAsync(stream, new(100, 1048576, 4194304, 100), TestContext.Current.CancellationToken));
    }

    /// <summary>取消在正式单元格解析之前终止，异常保持取消身份且不关闭调用方流。</summary>
    [Fact]
    public async Task CancellationKeepsTheInputOwnedByTheCaller()
    {
        using var stream = await WorkbookAsync();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => ExcelArchiveValidator.ValidateMetadata(stream, new(100, 1048576, 4194304, 100), cancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => ExcelArchiveValidator.ValidateAsync(stream, new(100, 1048576, 4194304, 100), cancellation.Token));
        Assert.True(stream.CanRead);
        Assert.Equal(0, stream.Position);
    }

    /// <summary>测试通过实际格式写入器构造完整工作簿，避免人工伪造接受结果。</summary>
    private static async Task<MemoryStream> WorkbookAsync()
    {
        var stream = new MemoryStream();
        using (var writer = new ExcelWriter(stream, leaveOpen: true))
        {
            await writer.WriteSheetAsync(new[] { new Dictionary<string, object?> { ["id"] = "1", ["name"] = "A" } }, "Catalog", cancellationToken: TestContext.Current.CancellationToken);
            await writer.CompleteAsync();
        }
        stream.Position = 0;
        return stream;
    }
}
