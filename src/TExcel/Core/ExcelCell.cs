namespace TExcel;

/// <summary>单元格的原始格式事实，数值词法和公式标记不受显示格式或缓存值影响。</summary>
/// <param name="Column">从一开始的实际列号。</param>
/// <param name="Type">工作表声明的类型，未声明表示数值类型。</param>
/// <param name="RawValue">原始值词法；共享字符串保留其索引，内联文本保留解码前文本。</param>
/// <param name="HasFormula">是否存在公式元素，包括空的共享公式。</param>
public readonly record struct ExcelCell(int Column, string? Type, string? RawValue, bool HasFormula);
