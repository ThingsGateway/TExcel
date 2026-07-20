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
/// 共享字符串表，用于存储 Excel 文件中的所有唯一字符串。
/// 通过字符串去重减少文件大小，字符串在写入时自动转义 XML 特殊字符
/// </summary>
internal sealed class SharedStringsTable
{
    /// <summary>
    /// 共享字符串引用总次数。OpenXML 的 sst count 表示字符串单元格引用次数，
    /// uniqueCount 才是唯一字符串数量。
    /// </summary>
    private long _referenceCount;

    /// <summary>
    /// 字符串到索引的映射字典，用于快速查找和去重。
    /// 这里按 sharedStrings.xml 规范只保存唯一字符串及其索引，不保存每个单元格的重复字符串值；
    /// 这是生成共享字符串表所需的状态，不应误判为保存了全部字符串内容。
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
        _referenceCount++;

        if (_stringToIndex.TryGetValue(value, out var index))
            return index;

        index = _strings.Count;
        _stringToIndex[value] = index;
        _strings.Add(value);
        return index;
    }

    private const int BatchSize = 1000;

    /// <summary>
    /// 同步写入共享字符串表到 StreamWriter。
    /// 生成 OpenXML 格式的 sharedStrings.xml 文件内容
    /// </summary>
    /// <param name="writer">目标 StreamWriter</param>
    public void WriteTo(StreamWriter writer)
    {
        var stringBuilder = new StringBuilder(Math.Min(65536, _strings.Count * 64 + 256));
        stringBuilder.Append(OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(OpenXmlConstants.SstStartPrefix);
        stringBuilder.Append(_referenceCount);
        stringBuilder.Append("\" uniqueCount=\"");
        stringBuilder.Append(_strings.Count);
        stringBuilder.Append("\">");

        var batchCount = 0;
        foreach (var stringValue in _strings)
        {
            stringBuilder.Append("<si><t>");
            AppendEscapedString(stringBuilder, stringValue);
            stringBuilder.Append("</t></si>");

            if (++batchCount >= BatchSize)
            {
                writer.Write(stringBuilder);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        stringBuilder.Append("</sst>");
        writer.Write(stringBuilder);
    }

    /// <summary>
    /// 异步写入共享字符串表到 StreamWriter。
    /// 生成 OpenXML 格式的 sharedStrings.xml 文件内容
    /// </summary>
    /// <param name="writer">目标 StreamWriter</param>
    public async ValueTask WriteToAsync(StreamWriter writer)
    {
        var stringBuilder = new StringBuilder(Math.Min(65536, _strings.Count * 64 + 256));
        stringBuilder.Append(OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(OpenXmlConstants.SstStartPrefix);
        stringBuilder.Append(_referenceCount);
        stringBuilder.Append("\" uniqueCount=\"");
        stringBuilder.Append(_strings.Count);
        stringBuilder.Append("\">");

        var batchCount = 0;
        foreach (var stringValue in _strings)
        {
            stringBuilder.Append("<si><t>");
            AppendEscapedString(stringBuilder, stringValue);
            stringBuilder.Append("</t></si>");

            if (++batchCount >= BatchSize)
            {
                await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        stringBuilder.Append("</sst>");
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>
    /// 追加转义后的字符串到 StringBuilder。
    /// 使用两阶段处理：首先检查是否需要转义，如果不需要则直接追加，
    /// 否则调用慢路径进行完整转义处理
    /// </summary>
    /// <param name="sb">目标 StringBuilder</param>
    /// <param name="value">要写入的字符串值</param>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void AppendEscapedString(StringBuilder sb, string value)
    {
        var needsEscape = NeedsEscape(value);
        if (!needsEscape)
        {
            sb.Append(value);
            return;
        }

        AppendEscapedStringSlow(sb, value);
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
        foreach (var ch in value)
        {
            if (ch is '<' or '>' or '&' or '"' or '\'' or '\t' or '\n' or '\r' || IsInvalidXmlChar(ch))
                return true;
        }
        return false;
    }

    /// <summary>
    /// 慢路径：完整转义字符串中的 XML 特殊字符。
    /// 将 &lt;, &gt;, &amp;, &quot;, &apos; 以及控制字符转换为对应的 XML 实体引用。
    /// 无效的 XML 字符（如空字符）将被替换为 Unicode 替换字符（U+FFFD）
    /// </summary>
    /// <param name="sb">目标 StringBuilder</param>
    /// <param name="value">要转义的字符串</param>
    private static void AppendEscapedStringSlow(StringBuilder sb, string value)
    {
        foreach (var ch in value)
        {
            switch (ch)
            {
                case '<':
                    sb.Append("&lt;");
                    break;
                case '>':
                    sb.Append("&gt;");
                    break;
                case '&':
                    sb.Append("&amp;");
                    break;
                case '"':
                    sb.Append("&quot;");
                    break;
                case '\'':
                    sb.Append("&apos;");
                    break;
                case '\t':
                    sb.Append("&#x9;");
                    break;
                case '\n':
                    sb.Append("&#xA;");
                    break;
                case '\r':
                    sb.Append("&#xD;");
                    break;
                default:
                    if (IsInvalidXmlChar(ch))
                    {
                        sb.Append('\uFFFD');
                    }
                    else
                    {
                        sb.Append(ch);
                    }
                    break;
            }
        }
    }

    /// <summary>
    /// 检查字符是否为无效的 XML 1.0 字符。
    /// 有效字符范围：0x9, 0xA, 0xD, 0x20-0xD7FF, 0xE000-0xFFFD, 0x10000-0x10FFFF
    /// 注意：代理对字符（0xD800-0xDFFF）在 UTF-16 中用于表示补充字符（如 Emoji），
    /// 它们成对出现时是有效的，因此不应被标记为无效
    /// </summary>
    /// <param name="ch">要检查的字符</param>
    /// <returns>如果是无效 XML 字符返回 true，否则返回 false</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool IsInvalidXmlChar(char ch)
    {
        var codePoint = (int)ch;
        if (codePoint is 0x9 or 0xA or 0xD)
            return false;
        if (codePoint >= 0x20 && codePoint <= 0xD7FF)
            return false;
        if (codePoint >= 0xE000 && codePoint <= 0xFFFD)
            return false;
        if (codePoint >= 0xD800 && codePoint <= 0xDFFF)
            return false;
        return true;
    }
}
