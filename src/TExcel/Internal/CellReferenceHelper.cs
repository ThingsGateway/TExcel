//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

using System.Text;

namespace TExcel.Internal;

/// <summary>
/// 单元格引用辅助类，提供列名转换和单元格引用生成功能。
/// 使用栈上分配避免 GC 压力
/// </summary>
internal static class CellReferenceHelper
{
    /// <summary>
    /// Excel 工作表最大行数（XLSX 规范：1,048,576 行）。
    /// </summary>
    public const int MaxRowCount = 1_048_576;

    /// <summary>
    /// Excel 工作表最大列数（XLSX 规范：16,384 列，A-XFD）。
    /// </summary>
    public const int MaxColumnCount = 16_384;

    /// <summary>
    /// 最大缓存列数（A-IV，共256列）
    /// </summary>
    private const int MaxCachedColumns = 256;

    /// <summary>
    /// 缓存的列名数组，索引为列索引（0-255），值为列名（A-IV）
    /// </summary>
    private static readonly string[] s_cachedColumnNames = new string[MaxCachedColumns];

    /// <summary>
    /// 获取单元格引用字符串（如 A1, B2, AA100 等）。
    /// 使用栈上分配避免 GC 压力
    /// </summary>
    /// <param name="rowIndex">行索引（从0开始）</param>
    /// <param name="columnIndex">列索引（从0开始）</param>
    /// <returns>Excel 单元格引用字符串</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static string GetCellReference(int rowIndex, int columnIndex)
    {
        Span<char> buffer = stackalloc char[10];
        var length = FormatCellReference(rowIndex, columnIndex, buffer);
        return new string(buffer.Slice(0, length));
    }

    /// <summary>
    /// 将列索引转换为 Excel 列名（如 0=A, 1=B, 26=AA, 27=AB 等）。
    /// 对于常用列（0-255），使用缓存避免重复计算
    /// </summary>
    /// <param name="columnIndex">列索引（从0开始）</param>
    /// <returns>Excel 列名字符串</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static string GetColumnName(int columnIndex)
    {
        if (columnIndex >= 0 && columnIndex < MaxCachedColumns)
        {
            var cached = s_cachedColumnNames[columnIndex];
            if (cached != null)
                return cached;

            cached = CalculateColumnName(columnIndex);
            s_cachedColumnNames[columnIndex] = cached;
            return cached;
        }

        return CalculateColumnName(columnIndex);
    }

    /// <summary>
    /// 计算列索引对应的 Excel 列名。
    /// 使用26进制转换，A=1, B=2, ..., Z=26, AA=27, AB=28, ...
    /// </summary>
    /// <param name="columnIndex">列索引（从0开始）</param>
    /// <returns>Excel 列名字符串</returns>
    private static string CalculateColumnName(int columnIndex)
    {
        ValidateColumnIndex(columnIndex);

        Span<char> buffer = stackalloc char[3];
        var length = FormatColumnName(columnIndex, buffer);
        return new string(buffer.Slice(0, length));
    }

    /// <summary>
    /// 将列索引格式化为 Excel 列名并写入目标 Span。
    /// 使用26进制转换，A=1, B=2, ..., Z=26, AA=27, AB=28, ...
    /// </summary>
    /// <param name="columnIndex">列索引（从0开始）</param>
    /// <param name="destination">目标缓冲区，至少需要3个字符</param>
    /// <returns>写入的字符数</returns>
    /// <exception cref="ArgumentOutOfRangeException">列索引为负数或缓冲区不足</exception>
    public static int FormatColumnName(int columnIndex, Span<char> destination)
    {
        ValidateColumnIndex(columnIndex);

        if (destination.Length < 3)
            throw new ArgumentOutOfRangeException(nameof(destination), "Buffer requires at least 3 characters");

        var index = 2;
        columnIndex++;

        while (columnIndex > 0)
        {
            var remainder = (columnIndex - 1) % 26;
            destination[index--] = (char)('A' + remainder);
            columnIndex = (columnIndex - 1) / 26;
        }

        var start = index + 1;
        var length = 3 - start;

        if (start > 0)
        {
            destination.Slice(start, length).CopyTo(destination);
        }

        return length;
    }

    /// <summary>
    /// 将单元格引用格式化并写入目标 Span。
    /// 格式如：A1, B2, AA100 等。
    /// </summary>
    /// <param name="rowIndex">行索引（从0开始）</param>
    /// <param name="columnIndex">列索引（从0开始）</param>
    /// <param name="destination">目标缓冲区，至少需要10个字符（3位列名+7位行号）</param>
    /// <returns>写入的字符数</returns>
    /// <exception cref="ArgumentOutOfRangeException">索引为负数或缓冲区不足</exception>
    public static int FormatCellReference(int rowIndex, int columnIndex, Span<char> destination)
    {
        ValidateRowIndex(rowIndex);
        ValidateColumnIndex(columnIndex);

        if (destination.Length < 10)
            throw new ArgumentOutOfRangeException(nameof(destination), "Buffer requires at least 10 characters");

        var columnNameLength = FormatColumnName(columnIndex, destination);
        var rowNumber = rowIndex + 1;

        if (!rowNumber.TryFormat(destination.Slice(columnNameLength), out var rowLength))
        {
            throw new ArgumentOutOfRangeException(nameof(rowIndex), "Row number formatting failed");
        }

        return columnNameLength + rowLength;
    }

    /// <summary>
    /// 将单元格引用追加到 StringBuilder。
    /// 使用栈上分配避免 GC 压力
    /// </summary>
    /// <param name="sb">目标 StringBuilder</param>
    /// <param name="rowIndex">行索引（从0开始）</param>
    /// <param name="columnIndex">列索引（从0开始）</param>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void AppendCellReference(StringBuilder sb, int rowIndex, int columnIndex)
    {
        Span<char> buffer = stackalloc char[10];
        var length = FormatCellReference(rowIndex, columnIndex, buffer);
        sb.Append(buffer.Slice(0, length));
    }

    /// <summary>
    /// 验证零基行索引是否在 XLSX 支持范围内。
    /// </summary>
    public static void ValidateRowIndex(int rowIndex)
    {
        if (rowIndex < 0)
            throw new ArgumentOutOfRangeException(nameof(rowIndex), "Row index cannot be negative");

        if (rowIndex >= MaxRowCount)
            throw new ArgumentOutOfRangeException(nameof(rowIndex), $"Row index cannot exceed {MaxRowCount - 1}");
    }

    /// <summary>
    /// 验证零基列索引是否在 XLSX 支持范围内。
    /// </summary>
    public static void ValidateColumnIndex(int columnIndex)
    {
        if (columnIndex < 0)
            throw new ArgumentOutOfRangeException(nameof(columnIndex), "Column index cannot be negative");

        if (columnIndex >= MaxColumnCount)
            throw new ArgumentOutOfRangeException(nameof(columnIndex), $"Column index cannot exceed {MaxColumnCount - 1}");
    }

    /// <summary>
    /// 将 Excel 列名转换为列索引（如 A=0, B=1, AA=26, AB=27 等）。
    /// 支持大小写不敏感的列名解析
    /// </summary>
    /// <param name="columnName">Excel 列名字符串</param>
    /// <returns>列索引（从0开始）</returns>
    /// <exception cref="ArgumentNullException">列名为空</exception>
    /// <exception cref="ArgumentException">列名格式无效</exception>
    public static int GetColumnIndex(string columnName)
    {
        if (string.IsNullOrEmpty(columnName))
            throw new ArgumentNullException(nameof(columnName));

        var result = 0;
        foreach (var ch in columnName)
        {
            if (ch is >= 'A' and <= 'Z')
            {
                result = result * 26 + (ch - 'A' + 1);
            }
            else if (ch is >= 'a' and <= 'z')
            {
                result = result * 26 + (ch - 'a' + 1);
            }
            else
            {
                throw new ArgumentException($"Invalid column name: {columnName}", nameof(columnName));
            }
        }

        var columnIndex = result - 1;
        ValidateColumnIndex(columnIndex);
        return columnIndex;
    }

    /// <summary>
    /// 解析 Excel 单元格引用字符串，提取行索引和列索引。
    /// 支持大小写不敏感的单元格引用解析（如 A1, b2, AA100 等）
    /// </summary>
    /// <param name="cellReference">Excel 单元格引用字符串</param>
    /// <returns>元组（行索引，列索引），均从0开始</returns>
    /// <exception cref="ArgumentNullException">单元格引用为空</exception>
    /// <exception cref="ArgumentException">单元格引用格式无效</exception>
    public static (int RowIndex, int ColumnIndex) ParseCellReference(string cellReference)
    {
        if (string.IsNullOrEmpty(cellReference))
            throw new ArgumentNullException(nameof(cellReference));

        var columnIndex = 0;
        var position = 0;

        while (position < cellReference.Length)
        {
            var ch = cellReference[position];
            if (ch is >= 'A' and <= 'Z')
            {
                columnIndex = columnIndex * 26 + (ch - 'A' + 1);
                position++;
            }
            else if (ch is >= 'a' and <= 'z')
            {
                columnIndex = columnIndex * 26 + (ch - 'a' + 1);
                position++;
            }
            else
            {
                break;
            }
        }

        if (position == 0 || position >= cellReference.Length)
            throw new ArgumentException($"Invalid cell reference: {cellReference}", nameof(cellReference));

        if (!int.TryParse(cellReference.AsSpan(position), out var rowIndex))
            throw new ArgumentException($"Invalid cell reference: {cellReference}", nameof(cellReference));

        rowIndex--;
        columnIndex--;
        ValidateRowIndex(rowIndex);
        ValidateColumnIndex(columnIndex);
        return (rowIndex, columnIndex);
    }

    /// <summary>
    /// 解析 Excel 单元格引用字符串，输出行索引和列索引。
    /// 支持大小写不敏感的单元格引用解析（如 A1, b2, AA100 等）
    /// </summary>
    /// <param name="cellReference">Excel 单元格引用字符串</param>
    /// <param name="rowIndex">输出行索引（从0开始）</param>
    /// <param name="columnIndex">输出列索引（从0开始）</param>
    /// <exception cref="ArgumentNullException">单元格引用为空</exception>
    /// <exception cref="ArgumentException">单元格引用格式无效</exception>
    public static void ParseCellReference(string cellReference, out int rowIndex, out int columnIndex)
    {
        if (string.IsNullOrEmpty(cellReference))
            throw new ArgumentNullException(nameof(cellReference));

        columnIndex = 0;
        var position = 0;

        while (position < cellReference.Length)
        {
            var ch = cellReference[position];
            if (ch is >= 'A' and <= 'Z')
            {
                columnIndex = columnIndex * 26 + (ch - 'A' + 1);
                position++;
            }
            else if (ch is >= 'a' and <= 'z')
            {
                columnIndex = columnIndex * 26 + (ch - 'a' + 1);
                position++;
            }
            else
            {
                break;
            }
        }

        if (position == 0 || position >= cellReference.Length)
            throw new ArgumentException($"Invalid cell reference: {cellReference}", nameof(cellReference));

        if (!int.TryParse(cellReference.AsSpan(position), out rowIndex))
            throw new ArgumentException($"Invalid cell reference: {cellReference}", nameof(cellReference));

        rowIndex--;
        columnIndex--;
        ValidateRowIndex(rowIndex);
        ValidateColumnIndex(columnIndex);
    }

    /// <summary>
    /// 解析 Excel 单元格引用，输出行索引和列索引。
    /// 支持 ReadOnlySpan，避免字符串分配。
    /// </summary>
    /// <param name="cellReference">Excel 单元格引用</param>
    /// <param name="rowIndex">输出行索引（从0开始）</param>
    /// <param name="columnIndex">输出列索引（从0开始）</param>
    /// <returns>是否解析成功</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static bool TryParseCellReference(ReadOnlySpan<char> cellReference, out int rowIndex, out int columnIndex)
    {
        rowIndex = 0;
        columnIndex = 0;

        if (cellReference.IsEmpty)
            return false;

        var position = 0;

        while (position < cellReference.Length)
        {
            var ch = cellReference[position];
            if (ch is >= 'A' and <= 'Z')
            {
                columnIndex = columnIndex * 26 + (ch - 'A' + 1);
                position++;
            }
            else if (ch is >= 'a' and <= 'z')
            {
                columnIndex = columnIndex * 26 + (ch - 'a' + 1);
                position++;
            }
            else
            {
                break;
            }
        }

        if (position == 0 || position >= cellReference.Length)
            return false;

        if (!int.TryParse(cellReference.Slice(position), out rowIndex))
            return false;

        rowIndex--;
        columnIndex--;
        return rowIndex >= 0 && rowIndex < MaxRowCount && columnIndex >= 0 && columnIndex < MaxColumnCount;
    }

    /// <summary>
    /// 解析 Excel 单元格引用，仅输出列索引（跳过行号解析）。
    /// 优化版本，用于只需要列索引的场景。
    /// </summary>
    /// <param name="cellReference">Excel 单元格引用</param>
    /// <param name="columnIndex">输出列索引（从0开始）</param>
    /// <returns>是否解析成功</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static bool TryParseColumnIndex(ReadOnlySpan<char> cellReference, out int columnIndex)
    {
        columnIndex = 0;

        if (cellReference.IsEmpty)
            return false;

        var position = 0;

        while (position < cellReference.Length)
        {
            var ch = cellReference[position];
            if (ch is >= 'A' and <= 'Z')
            {
                columnIndex = columnIndex * 26 + (ch - 'A' + 1);
                position++;
            }
            else if (ch is >= 'a' and <= 'z')
            {
                columnIndex = columnIndex * 26 + (ch - 'a' + 1);
                position++;
            }
            else
            {
                break;
            }
        }

        if (position == 0)
            return false;

        columnIndex--;
        return columnIndex >= 0 && columnIndex < MaxColumnCount;
    }
}
