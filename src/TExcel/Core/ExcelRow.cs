namespace TExcel;

/// <summary>流式读取的一行快照，单元格数组独立持有，工作表中的空白间隔不改变真实行号。</summary>
/// <param name="Number">工作表从一开始的行号。</param>
/// <param name="Values">按列位置排列的单元格文本，空单元格为 null。</param>
public readonly record struct ExcelRow(int Number, object?[] Values);
