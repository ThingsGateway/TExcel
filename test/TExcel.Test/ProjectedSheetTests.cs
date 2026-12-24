namespace TExcel.Test;

public sealed class ProjectedSheetTests
{
    [Fact]
    public async Task WriteProjectedSheetAsync_WritesHeadersAndRows()
    {
        using var stream = new MemoryStream();
        using (var writer = new ExcelWriter(stream, leaveOpen: true))
        {
            var rows = new[] { new Row(1, "one"), new Row(2, "two") };
            var columns = new (string Name, Func<Row, object?> Getter)[]
            {
                ("编号", static row => row.Id),
                ("名称", static row => row.Name)
            };
            await writer.WriteProjectedSheetAsync(rows, columns, "数据");
            await writer.CompleteAsync();
        }

        stream.Position = 0;
        var result = Excel.QueryAsDictionary(stream, "数据").ToList();
        Assert.Equal(2, result.Count);
        Assert.Equal("1", result[0]["编号"]?.ToString());
        Assert.Equal("two", result[1]["名称"]);
    }

    [Fact]
    public async Task WriteProjectedSheetAsync_EmptySourceKeepsHeader()
    {
        using var stream = new MemoryStream();
        using (var writer = new ExcelWriter(stream, leaveOpen: true))
        {
            var columns = new (string Name, Func<Row, object?> Getter)[]
            {
                ("编号", static row => row.Id),
                ("名称", static row => row.Name)
            };
            await writer.WriteProjectedSheetAsync(Array.Empty<Row>(), columns, "数据");
            await writer.CompleteAsync();
        }

        stream.Position = 0;
        var result = Excel.QueryAsDictionary(stream, "数据").ToList();
        Assert.Empty(result);
    }

    private sealed record Row(int Id, string Name);
}
