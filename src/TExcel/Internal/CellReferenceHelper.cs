//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

using System.Runtime.CompilerServices;

namespace TUtility.Excel.Internal;

/// <summary>
/// 单元格引用辅助类，提供列名转换和单元格引用生成功能。
/// 使用缓存优化高频调用的单元格引用生成，减少字符串分配
/// </summary>
internal static class CellReferenceHelper
{
    /// <summary>
    /// 最大缓存列数（A-IV，共256列）
    /// </summary>
    private const int MaxCachedColumns = 256;

    /// <summary>
    /// 最大缓存行数（65536行）
    /// </summary>
    private const int MaxCachedRows = 65536;

    /// <summary>
    /// 缓存的列名数组，索引为列索引（0-255），值为列名（A-IV）
    /// </summary>
    private static readonly string[] s_cachedColumnNames = new string[MaxCachedColumns];

    /// <summary>
    /// 缓存的单元格引用二维数组，第一维为行索引，第二维为列索引
    /// </summary>
#pragma warning disable CA1814 // 与多维数组相比，首选使用交错数组
    private static readonly string[,] s_cachedCellReferences = new string[MaxCachedRows, MaxCachedColumns];
#pragma warning restore CA1814 // 与多维数组相比，首选使用交错数组

    /// <summary>
    /// 缓存访问锁对象，用于线程安全的缓存写入
    /// </summary>
    private static readonly object s_cacheLock = new();

    /// <summary>
    /// 获取单元格引用字符串（如 A1, B2, AA100 等）。
    /// 对于常用区域（行 0-65535，列 0-255），使用缓存避免重复字符串分配。
    /// 使用双重检查锁定模式确保线程安全
    /// </summary>
    /// <param name="rowIndex">行索引（从0开始）</param>
    /// <param name="columnIndex">列索引（从0开始）</param>
    /// <returns>Excel 单元格引用字符串</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static string GetCellReference(int rowIndex, int columnIndex)
    {
        if (rowIndex >= 0 && rowIndex < MaxCachedRows && columnIndex >= 0 && columnIndex < MaxCachedColumns)
        {
            var cached = s_cachedCellReferences[rowIndex, columnIndex];
            if (cached != null)
                return cached;

            lock (s_cacheLock)
            {
                cached = s_cachedCellReferences[rowIndex, columnIndex];
                if (cached != null)
                    return cached;

                cached = $"{GetColumnName(columnIndex)}{rowIndex + 1}";
                s_cachedCellReferences[rowIndex, columnIndex] = cached;
                return cached;
            }
        }

        return $"{GetColumnName(columnIndex)}{rowIndex + 1}";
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
        if (columnIndex < 0)
            throw new ArgumentOutOfRangeException(nameof(columnIndex), "列索引不能为负数");

        var columnName = new char[3];
        var index = 2;
        columnIndex++;

        while (columnIndex > 0)
        {
            var remainder = (columnIndex - 1) % 26;
            columnName[index--] = (char)('A' + remainder);
            columnIndex = (columnIndex - 1) / 26;
        }

        return new string(columnName, index + 1, 2 - index);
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
        foreach (var c in columnName)
        {
            if (c is >= 'A' and <= 'Z')
            {
                result = result * 26 + (c - 'A' + 1);
            }
            else if (c is >= 'a' and <= 'z')
            {
                result = result * 26 + (c - 'a' + 1);
            }
            else
            {
                throw new ArgumentException($"无效的列名: {columnName}", nameof(columnName));
            }
        }

        return result - 1;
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
        var i = 0;

        while (i < cellReference.Length)
        {
            var c = cellReference[i];
            if (c is >= 'A' and <= 'Z')
            {
                columnIndex = columnIndex * 26 + (c - 'A' + 1);
                i++;
            }
            else if (c is >= 'a' and <= 'z')
            {
                columnIndex = columnIndex * 26 + (c - 'a' + 1);
                i++;
            }
            else
            {
                break;
            }
        }

        if (i == 0 || i >= cellReference.Length)
            throw new ArgumentException($"无效的单元格引用: {cellReference}", nameof(cellReference));

        if (!int.TryParse(cellReference.AsSpan(i), out var rowIndex))
            throw new ArgumentException($"无效的单元格引用: {cellReference}", nameof(cellReference));

        return (rowIndex - 1, columnIndex - 1);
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
        var i = 0;

        while (i < cellReference.Length)
        {
            var c = cellReference[i];
            if (c is >= 'A' and <= 'Z')
            {
                columnIndex = columnIndex * 26 + (c - 'A' + 1);
                i++;
            }
            else if (c is >= 'a' and <= 'z')
            {
                columnIndex = columnIndex * 26 + (c - 'a' + 1);
                i++;
            }
            else
            {
                break;
            }
        }

        if (i == 0 || i >= cellReference.Length)
            throw new ArgumentException($"无效的单元格引用: {cellReference}", nameof(cellReference));

        if (!int.TryParse(cellReference.AsSpan(i), out rowIndex))
            throw new ArgumentException($"无效的单元格引用: {cellReference}", nameof(cellReference));

        rowIndex--;
        columnIndex--;
    }
}
