using TExcel;

var filePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "test_output.xlsx");

Console.WriteLine($"Writing to: {filePath}");

using var writer = new ExcelWriter(filePath);
await writer.WriteSheetAsync(new List<TestData>
{
    new() { Id = 1, Name = "测试1" },
    new() { Id = 2, Name = "测试2" }
}, "通道");
await writer.CompleteAsync();

Console.WriteLine("File created. Checking contents...");

if (File.Exists(filePath))
{
    Console.WriteLine($"File size: {new FileInfo(filePath).Length} bytes");
    
    using var zip = System.IO.Compression.ZipFile.OpenRead(filePath);
    Console.WriteLine("\nZip entries:");
    foreach (var entry in zip.Entries)
    {
        Console.WriteLine($"  {entry.FullName} ({entry.Length} bytes)");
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
