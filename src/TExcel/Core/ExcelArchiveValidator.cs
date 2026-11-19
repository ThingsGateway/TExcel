using System.IO.Compression;
using System.Text;

namespace TExcel;

/// <summary>在读取共享字符串及 XML 之前校验 XLSX 目录和实际展开量，不接收业务解析或保存回调。</summary>
public static class ExcelArchiveValidator
{
    /// <summary>校验本地写入器刚完成的压缩目录，复用导入预算但不重复展开可信产物正文。</summary>
    /// <remarks>外部上传仍须调用 ValidateAsync 核对实际解压字节；目录检查不能代替不可信输入验证。</remarks>
    public static void ValidateMetadata(Stream content, ExcelArchiveLimits limits, CancellationToken cancellationToken = default)
    {
        ValidateArguments(content, limits);
        content.Position = 0;
        try
        {
            using var archive = new ZipArchive(content, ZipArchiveMode.Read, leaveOpen: true, Encoding.UTF8);
            ValidateEntries(archive, limits, cancellationToken);
        }
        catch (Exception exception) when (exception is IOException or NotSupportedException or ArgumentException)
        { throw new InvalidDataException("Invalid XLSX archive.", exception); }
        finally { content.Position = 0; }
    }

    /// <summary>检查必要格式条目、重复名称及声明和实际解压预算，保留调用方流的所有权并复位。</summary>
    public static async Task ValidateAsync(Stream content, ExcelArchiveLimits limits, CancellationToken cancellationToken = default)
    {
        ValidateArguments(content, limits);
        content.Position = 0;
        try
        {
            using var archive = new ZipArchive(content, ZipArchiveMode.Read, leaveOpen: true, Encoding.UTF8);
            ValidateEntries(archive, limits, cancellationToken);
            long expanded = 0;
            var buffer = new byte[81920];
            foreach (var entry in archive.Entries)
            {
                cancellationToken.ThrowIfCancellationRequested();
                using var stream = await entry.OpenAsync(cancellationToken).ConfigureAwait(false);
                long entryBytes = 0;
                int read;
                while ((read = await stream.ReadAsync(buffer, cancellationToken).ConfigureAwait(false)) != 0)
                {
                    if (entryBytes > limits.EntryBytes - read || expanded > limits.ExpandedBytes - read)
                        throw new InvalidDataException("XLSX archive expanded bytes exceed the configured limits.");
                    entryBytes += read;
                    expanded += read;
                }
                if (entryBytes != entry.Length || entryBytes > 0 && entryBytes / (double)Math.Max(1, entry.CompressedLength) > limits.CompressionRatio)
                    throw new InvalidDataException("XLSX archive entry length is inconsistent.");
            }
        }
        catch (Exception exception) when (exception is IOException or NotSupportedException or ArgumentException)
        { throw new InvalidDataException("Invalid XLSX archive.", exception); }
        finally { content.Position = 0; }
    }

    /// <summary>导出目录和外部上传共同核对流能力及预算定义，不改变输入流所有权。</summary>
    private static void ValidateArguments(Stream content, ExcelArchiveLimits limits)
    {
        ArgumentNullException.ThrowIfNull(content);
        ArgumentNullException.ThrowIfNull(limits);
        if (!content.CanRead || !content.CanSeek) throw new ArgumentException("XLSX validation requires a readable seekable stream.", nameof(content));
        if (limits.Entries <= 0 || limits.EntryBytes <= 0 || limits.ExpandedBytes <= 0 || !double.IsFinite(limits.CompressionRatio) || limits.CompressionRatio < 1)
            throw new ArgumentOutOfRangeException(nameof(limits));
    }

    /// <summary>必要条目、重复名称和声明展开预算只有一套规则，两种验证入口共同消费。</summary>
    private static void ValidateEntries(ZipArchive archive, ExcelArchiveLimits limits, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (archive.Entries.Count == 0 || archive.Entries.Count > limits.Entries) throw new InvalidDataException("Invalid XLSX archive entry count.");
        long expanded = 0;
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in archive.Entries)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var name = entry.FullName.Replace('\\', '/').TrimStart('/');
            if (string.IsNullOrWhiteSpace(name) || !names.Add(name) || entry.Length < 0 || entry.Length > limits.EntryBytes
                || expanded > limits.ExpandedBytes - entry.Length
                || entry.Length > 0 && entry.Length / (double)Math.Max(1, entry.CompressedLength) > limits.CompressionRatio)
                throw new InvalidDataException("XLSX archive exceeds its limits or contains duplicate entries.");
            expanded += entry.Length;
        }
        if (!names.Contains("[Content_Types].xml") || !names.Contains("_rels/.rels") || !names.Contains("xl/workbook.xml")
            || !names.Contains("xl/_rels/workbook.xml.rels")
            || !names.Any(static name => name.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException("Required XLSX archive entries are missing.");
    }
}
