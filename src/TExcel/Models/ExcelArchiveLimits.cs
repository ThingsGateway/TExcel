namespace TExcel;

/// <summary>调用方按工作簿规模提供压缩目录、实际解压量与压缩比预算，格式库不决定业务大小限制。</summary>
public sealed record ExcelArchiveLimits(int Entries, long EntryBytes, long ExpandedBytes, double CompressionRatio);
