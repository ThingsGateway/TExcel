using TExcel;

var filePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "test_output.xlsx");

Console.WriteLine($"Writing to: {filePath}");

{
    using var writer = new ExcelWriter(filePath);
    await writer.WriteSheetAsync(new List<TestData>
    {
        new() { Id = 1, Name = "测试1" },
        new() { Id = 2, Name = "测试2" }
    }, "通道").ConfigureAwait(false);
    await writer.CompleteAsync().ConfigureAwait(false);
}

Console.WriteLine("File created. Checking contents...\n");

if (File.Exists(filePath))
{
    Console.WriteLine($"File size: {new FileInfo(filePath).Length} bytes\n");
    
    using var zip = System.IO.Compression.ZipFile.OpenRead(filePath);
    foreach (var entry in zip.Entries)
    {
        Console.WriteLine($"=== {entry.FullName} ({entry.Length} bytes) ===");
        using var stream = entry.Open();
        using var reader = new StreamReader(stream);
        var content = await reader.ReadToEndAsync().ConfigureAwait(false);
        Console.WriteLine(content);
        Console.WriteLine();
    }
}
else
{
    Console.WriteLine("File not found!");
}

public class TestData
{
    public int Id { get; set; }
    public string? Name { get; set; }
}
