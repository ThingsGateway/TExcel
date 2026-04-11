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
using System.Text;

namespace TUtility.Excel.Internal;

/// <summary>
/// 共享字符串表，用于存储 Excel 文件中的所有唯一字符串。
/// 通过字符串去重减少文件大小，字符串在写入时自动转义 XML 特殊字符
/// </summary>
internal sealed class SharedStringsTable
{
    /// <summary>
    /// 字符串到索引的映射字典，用于快速查找和去重
    /// </summary>
    private readonly Dictionary<string, int> _stringToIndex = new(StringComparer.Ordinal);

    /// <summary>
    /// 索引到字符串的列表，按添加顺序存储
    /// </summary>
    private readonly List<string> _strings = [];

    /// <summary>
    /// 获取共享字符串表中的唯一字符串数量
    /// </summary>
    public int Count => _strings.Count;

    /// <summary>
    /// 获取或添加字符串到共享字符串表。
    /// 如果字符串已存在，返回其索引；否则添加新字符串并返回新索引
    /// </summary>
    /// <param name="value">要添加的字符串值</param>
    /// <returns>字符串在共享字符串表中的索引</returns>
    public int GetOrAdd(string value)
    {
        if (_stringToIndex.TryGetValue(value, out var index))
            return index;

        index = _strings.Count;
        _stringToIndex[value] = index;
        _strings.Add(value);
        return index;
    }

    /// <summary>
    /// 同步写入共享字符串表到 StreamWriter。
    /// 生成 OpenXML 格式的 sharedStrings.xml 文件内容
    /// </summary>
    /// <param name="writer">目标 StreamWriter</param>
    public void WriteTo(StreamWriter writer)
    {
        writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        writer.Write($"<sst xmlns=\"{OpenXmlConstants.NamespaceSpreadsheetMl}\" count=\"{_strings.Count}\" uniqueCount=\"{_strings.Count}\">");

        foreach (var s in _strings)
        {
            writer.Write("<si><t>");
            WriteEscapedString(writer, s);
            writer.Write("</t></si>");
        }

        writer.Write("</sst>");
    }

    /// <summary>
    /// 异步写入共享字符串表到 StreamWriter。
    /// 生成 OpenXML 格式的 sharedStrings.xml 文件内容
    /// </summary>
    /// <param name="writer">目标 StreamWriter</param>
    public async ValueTask WriteToAsync(StreamWriter writer)
    {
        await writer.WriteAsync("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>").ConfigureAwait(false);
        await writer.WriteAsync($"<sst xmlns=\"{OpenXmlConstants.NamespaceSpreadsheetMl}\" count=\"{_strings.Count}\" uniqueCount=\"{_strings.Count}\">").ConfigureAwait(false);

        foreach (var s in _strings)
        {
            await writer.WriteAsync("<si><t>").ConfigureAwait(false);
            await WriteEscapedStringAsync(writer, s).ConfigureAwait(false);
            await writer.WriteAsync("</t></si>").ConfigureAwait(false);
        }

        await writer.WriteAsync("</sst>").ConfigureAwait(false);
    }

    /// <summary>
    /// 同步写入转义后的字符串。
    /// 使用两阶段处理：首先检查是否需要转义，如果不需要则直接写入，
    /// 否则调用慢路径进行完整转义处理
    /// </summary>
    /// <param name="writer">目标 StreamWriter</param>
    /// <param name="value">要写入的字符串值</param>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void WriteEscapedString(StreamWriter writer, string value)
    {
        var needsEscape = NeedsEscape(value);
        if (!needsEscape)
        {
            writer.Write(value);
            return;
        }

        WriteEscapedStringSlow(writer, value);
    }

    /// <summary>
    /// 检查字符串是否需要 XML 转义。
    /// 检查包含 XML 特殊字符（&lt;, &gt;, &amp;, &quot;, &apos;）和控制字符（制表符、换行符、回车符）
    /// 以及无效的 XML 字符
    /// </summary>
    /// <param name="value">要检查的字符串</param>
    /// <returns>如果需要转义返回 true，否则返回 false</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool NeedsEscape(string value)
    {
        foreach (var c in value)
        {
            if (c is '<' or '>' or '&' or '"' or '\'' or '\t' or '\n' or '\r' || IsInvalidXmlChar(c))
                return true;
        }
        return false;
    }

    /// <summary>
    /// 慢路径：完整转义字符串中的 XML 特殊字符。
    /// 将 &lt;, &gt;, &amp;, &quot;, &apos; 以及控制字符转换为对应的 XML 实体引用
    /// </summary>
    /// <param name="writer">目标 StreamWriter</param>
    /// <param name="value">要转义的字符串</param>
    private static void WriteEscapedStringSlow(StreamWriter writer, string value)
    {
        foreach (var c in value)
        {
            switch (c)
            {
                case '<':
                    writer.Write("&lt;");
                    break;
                case '>':
                    writer.Write("&gt;");
                    break;
                case '&':
                    writer.Write("&amp;");
                    break;
                case '"':
                    writer.Write("&quot;");
                    break;
                case '\'':
                    writer.Write("&apos;");
                    break;
                case '\t':
                    writer.Write("&#x9;");
                    break;
                case '\n':
                    writer.Write("&#xA;");
                    break;
                case '\r':
                    writer.Write("&#xD;");
                    break;
                default:
                    if (IsInvalidXmlChar(c))
                    {
                        writer.Write($"&#x{((int)c):X};");
                    }
                    else
                    {
                        writer.Write(c);
                    }
                    break;
            }
        }
    }

    /// <summary>
    /// 异步写入转义后的字符串。
    /// 使用两阶段处理：首先检查是否需要转义，如果不需要则直接写入，
    /// 否则调用慢路径进行完整转义处理
    /// </summary>
    /// <param name="writer">目标 StreamWriter</param>
    /// <param name="value">要写入的字符串值</param>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static async ValueTask WriteEscapedStringAsync(StreamWriter writer, string value)
    {
        var needsEscape = NeedsEscape(value);
        if (!needsEscape)
        {
            await writer.WriteAsync(value).ConfigureAwait(false);
            return;
        }

        await WriteEscapedStringSlowAsync(writer, value).ConfigureAwait(false);
    }

    /// <summary>
    /// 异步慢路径：完整转义字符串中的 XML 特殊字符。
    /// 将 &lt;, &gt;, &amp;, &quot;, &apos; 以及控制字符转换为对应的 XML 实体引用
    /// </summary>
    /// <param name="writer">目标 StreamWriter</param>
    /// <param name="value">要转义的字符串</param>
    private static async ValueTask WriteEscapedStringSlowAsync(StreamWriter writer, string value)
    {
        foreach (var c in value)
        {
            switch (c)
            {
                case '<':
                    await writer.WriteAsync("&lt;").ConfigureAwait(false);
                    break;
                case '>':
                    await writer.WriteAsync("&gt;").ConfigureAwait(false);
                    break;
                case '&':
                    await writer.WriteAsync("&amp;").ConfigureAwait(false);
                    break;
                case '"':
                    await writer.WriteAsync("&quot;").ConfigureAwait(false);
                    break;
                case '\'':
                    await writer.WriteAsync("&apos;").ConfigureAwait(false);
                    break;
                case '\t':
                    await writer.WriteAsync("&#x9;").ConfigureAwait(false);
                    break;
                case '\n':
                    await writer.WriteAsync("&#xA;").ConfigureAwait(false);
                    break;
                case '\r':
                    await writer.WriteAsync("&#xD;").ConfigureAwait(false);
                    break;
                default:
                    if (IsInvalidXmlChar(c))
                    {
                        await writer.WriteAsync($"&#x{((int)c):X};").ConfigureAwait(false);
                    }
                    else
                    {
                        await writer.WriteAsync(c).ConfigureAwait(false);
                    }
                    break;
            }
        }
    }

    /// <summary>
    /// 检查字符是否为无效的 XML 1.0 字符。
    /// 有效字符范围：0x9, 0xA, 0xD, 0x20-0xD7FF, 0xE000-0xFFFD, 0x10000-0x10FFFF
    /// </summary>
    /// <param name="c">要检查的字符</param>
    /// <returns>如果是无效 XML 字符返回 true，否则返回 false</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool IsInvalidXmlChar(char c)
    {
        var code = (int)c;
        return code is not (0x9 or 0xA or 0xD) and (< 0x20 or (> 0xD7FF and < 0xE000) or > 0xFFFD);
    }
}
