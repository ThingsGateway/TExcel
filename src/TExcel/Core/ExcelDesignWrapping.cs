using System.Globalization;
using System.Xml.Linq;

namespace TExcel;

/// <summary>为列设计提供保持原值和原样式的长文本换行及打印行高。</summary>
public static partial class Excel
{
    /// <summary>在已有单元格格式上添加换行，按实际文本估算行高，不改变空值和文本身份。</summary>
    private static void ApplyWrappedColumns(ZipArchive archive, XNamespace ns, XElement sheetData, IReadOnlyList<ExcelColumnDesign> columns)
    {
        var entry = archive.GetEntry("xl/styles.xml") ?? throw new InvalidDataException("Excel 样式条目不存在。");
        var styles = LoadDesignXml(entry);
        var xfs = styles.Root!.Element(ns + "cellXfs") ?? throw new InvalidDataException("Excel 单元格格式不存在。");
        var formats = xfs.Elements(ns + "xf").ToList();
        var fonts = styles.Root.Element(ns + "fonts")?.Elements(ns + "font").ToArray() ?? [];
        var sharedEntry = archive.GetEntry("xl/sharedStrings.xml");
        var shared = sharedEntry is null ? [] : LoadDesignXml(sharedEntry).Root!.Elements(ns + "si")
            .Select(item => string.Concat(item.Descendants(ns + "t").Select(text => text.Value))).ToArray();
        var cache = new Dictionary<int, int>();
        foreach (var row in sheetData.Elements(ns + "row"))
        {
            var height = (double?)row.Attribute("ht") ?? 18;
            foreach (var cell in row.Elements(ns + "c"))
            {
                var column = ColumnIndex((string?)cell.Attribute("r"));
                if (column < 1 || column > columns.Count || !columns[column - 1].WrapText) continue;
                var baseId = (int?)cell.Attribute("s") ?? 0;
                if (!cache.TryGetValue(baseId, out var styleId))
                {
                    var style = new XElement(formats[baseId]);
                    var alignment = style.Element(ns + "alignment");
                    if ((int?)alignment?.Attribute("wrapText") == 1) styleId = baseId;
                    else
                    {
                        if (alignment is null) { alignment = new XElement(ns + "alignment"); style.Add(alignment); }
                        alignment.SetAttributeValue("wrapText", 1);
                        alignment.SetAttributeValue("vertical", "top");
                        style.SetAttributeValue("applyAlignment", 1);
                        styleId = formats.Count; formats.Add(style); xfs.Add(style);
                    }
                    cache.Add(baseId, styleId);
                }
                cell.SetAttributeValue("s", styleId);
                var value = (string?)cell.Attribute("t") switch
                {
                    "s" => shared[int.Parse(cell.Element(ns + "v")!.Value, CultureInfo.InvariantCulture)],
                    "inlineStr" => string.Concat(cell.Descendants(ns + "t").Select(text => text.Value)),
                    _ => cell.Element(ns + "v")?.Value ?? string.Empty
                };
                var fontId = (int?)formats[baseId].Attribute("fontId") ?? 0;
                var size = fontId < fonts.Length ? (double?)fonts[fontId].Element(ns + "sz")?.Attribute("val") ?? 11 : 11;
                height = Math.Max(height, WrappedTextHeight(value, columns[column - 1].WidthPixels, size));
            }
            row.SetAttributeValue("ht", Math.Min(409, height));
            row.SetAttributeValue("customHeight", 1);
        }
        xfs.SetAttributeValue("count", formats.Count);
        ReplaceDesignXml(entry, styles);
    }

    /// <summary>按字号与中英文字符宽度保守预留打印行高，显式换行和补充字符不会丢失。</summary>
    private static double WrappedTextHeight(string text, double widthPixels, double fontSize)
    {
        var available = Math.Max(8, widthPixels - 14);
        var lines = text.Split('\n').Sum(line => Math.Max(1, Math.Ceiling(line.EnumerateRunes()
            .Sum(rune => rune.Value > 255 ? 1.05 : 0.65) * fontSize * 96 / 72 / available)));
        return lines * (fontSize + 4) + 7;
    }
}
