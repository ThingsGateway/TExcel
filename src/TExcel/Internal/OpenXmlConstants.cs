//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

namespace TExcel.Internal;

/// <summary>
/// OpenXML 格式常量，定义 Excel (.xlsx) 文件内部结构所需的路径、命名空间和内容类型
/// </summary>
internal static class OpenXmlConstants
{
    /// <summary>
    /// [Content_Types].xml 文件路径，定义包内各部件的内容类型
    /// </summary>
    public const string ContentTypesXml = "[Content_Types].xml";

    /// <summary>
    /// 顶层关系文件路径 _rels/.rels，定义包的根关系
    /// </summary>
    public const string RelsXml = "_rels/.rels";

    /// <summary>
    /// 工作簿文件路径 xl/workbook.xml，包含工作簿定义和 Sheet 列表
    /// </summary>
    public const string WorkbookXml = "xl/workbook.xml";

    /// <summary>
    /// 工作簿关系文件路径 xl/_rels/workbook.xml.rels，定义工作簿与各部件的关系
    /// </summary>
    public const string WorkbookXmlRels = "xl/_rels/workbook.xml.rels";

    /// <summary>
    /// 样式文件路径 xl/styles.xml，包含单元格格式、字体、边框等样式定义
    /// </summary>
    public const string StylesXml = "xl/styles.xml";

    /// <summary>
    /// 共享字符串表文件路径 xl/sharedStrings.xml，存储所有唯一字符串以减少文件体积
    /// </summary>
    public const string SharedStringsXml = "xl/sharedStrings.xml";

    /// <summary>
    /// SpreadsheetML 命名空间 URI，用于 Excel 工作表和工作簿 XML 元素
    /// </summary>
    public const string NamespaceSpreadsheetMl = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>
    /// 包关系命名空间 URI，用于定义包内各部件之间的关系
    /// </summary>
    public const string NamespaceRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>
    /// Office 文档关系命名空间 URI，用于 workbook.xml 中的 xmlns:r 属性
    /// </summary>
    public const string NamespaceRelationshipsDocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>
    /// 内容类型命名空间 URI，用于 [Content_Types].xml 文件
    /// </summary>
    public const string NamespaceContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";

    /// <summary>
    /// Office 文档关系类型 URI，标识工作簿主文档部件
    /// </summary>
    public const string NamespaceOfficeDocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

    /// <summary>
    /// 工作表关系类型 URI，标识工作表部件
    /// </summary>
    public const string NamespaceWorksheet = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";

    /// <summary>
    /// 共享字符串关系类型 URI，标识共享字符串表部件
    /// </summary>
    public const string NamespaceSharedStrings = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";

    /// <summary>
    /// 样式关系类型 URI，标识样式表部件
    /// </summary>
    public const string NamespaceStyles = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";

    /// <summary>
    /// 通用 XML 内容类型
    /// </summary>
    public const string ContentTypeXml = "application/xml";

    /// <summary>
    /// 工作表部件的内容类型
    /// </summary>
    public const string ContentTypeWorksheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

    /// <summary>
    /// 工作簿主文档部件的内容类型
    /// </summary>
    public const string ContentTypeWorkbook = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";

    /// <summary>
    /// 样式表部件的内容类型
    /// </summary>
    public const string ContentTypeStyles = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";

    /// <summary>
    /// 共享字符串表部件的内容类型
    /// </summary>
    public const string ContentTypeSharedStrings = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";

    /// <summary>
    /// 关系文件的内容类型
    /// </summary>
    public const string ContentTypeRels = "application/vnd.openxmlformats-package.relationships+xml";

    /// <summary>
    /// XML 声明
    /// </summary>
    public const string XmlDeclaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

    /// <summary>
    /// Worksheet 开始标签（包含命名空间和 sheetData 开始）
    /// </summary>
    public const string WorksheetStart = "<worksheet xmlns=\"" + NamespaceSpreadsheetMl + "\"><sheetData>";

    /// <summary>
    /// Worksheet 结束标签
    /// </summary>
    public const string WorksheetEnd = "</sheetData></worksheet>";

    /// <summary>
    /// Types 开始标签
    /// </summary>
    public const string TypesStart = "<Types xmlns=\"" + NamespaceContentTypes + "\">";

    /// <summary>
    /// Types 结束标签
    /// </summary>
    public const string TypesEnd = "</Types>";

    /// <summary>
    /// Relationships 开始标签
    /// </summary>
    public const string RelationshipsStart = "<Relationships xmlns=\"" + NamespaceRelationships + "\">";

    /// <summary>
    /// Relationships 结束标签
    /// </summary>
    public const string RelationshipsEnd = "</Relationships>";

    /// <summary>
    /// Workbook 开始标签
    /// </summary>
    public const string WorkbookStart = "<workbook xmlns=\"" + NamespaceSpreadsheetMl + "\" xmlns:r=\"" + NamespaceRelationshipsDocument + "\">";

    /// <summary>
    /// Sheets 开始标签
    /// </summary>
    public const string SheetsStart = "<sheets>";

    /// <summary>
    /// Sheets 结束标签
    /// </summary>
    public const string SheetsEnd = "</sheets>";

    /// <summary>
    /// Workbook 结束标签
    /// </summary>
    public const string WorkbookEnd = "</workbook>";

    /// <summary>
    /// SST 开始标签模板（需要填充 count 和 uniqueCount）
    /// </summary>
    public const string SstStartPrefix = "<sst xmlns=\"" + NamespaceSpreadsheetMl + "\" count=\"";

    /// <summary>
    /// 行开始标签前缀
    /// </summary>
    public const string RowStartPrefix = "<row r=\"";

    /// <summary>
    /// 行开始标签后缀
    /// </summary>
    public const string RowStartSuffix = "\">";

    /// <summary>
    /// 行结束标签
    /// </summary>
    public const string RowEnd = "</row>";

    /// <summary>
    /// 单元格开始标签前缀（普通类型）
    /// </summary>
    public const string CellStartPrefix = "<c r=\"";

    /// <summary>
    /// 单元格值开始标签
    /// </summary>
    public const string CellValueStart = "\"><v>";

    /// <summary>
    /// 单元格值结束标签
    /// </summary>
    public const string CellValueEnd = "</v></c>";

    /// <summary>
    /// 共享字符串单元格中间部分
    /// </summary>
    public const string CellSharedStringMiddle = "\" t=\"s\"><v>";

    /// <summary>
    /// 布尔单元格中间部分
    /// </summary>
    public const string CellBooleanMiddle = "\" t=\"b\"><v>";

    /// <summary>
    /// 空单元格结束标签
    /// </summary>
    public const string CellEmptyEnd = "\"/>";

    /// <summary>
    /// 默认内容类型条目
    /// </summary>
    public const string DefaultContentTypes = "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>";

    /// <summary>
    /// Workbook Override 条目
    /// </summary>
    public const string OverrideWorkbook = "<Override PartName=\"/xl/workbook.xml\" ContentType=\"" + ContentTypeWorkbook + "\"/>";

    /// <summary>
    /// SharedStrings Override 条目
    /// </summary>
    public const string OverrideSharedStrings = "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"" + ContentTypeSharedStrings + "\"/>";

    /// <summary>
    /// Styles Override 条目
    /// </summary>
    public const string OverrideStyles = "<Override PartName=\"/xl/styles.xml\" ContentType=\"" + ContentTypeStyles + "\"/>";

    /// <summary>
    /// Worksheet Override 条目前缀
    /// </summary>
    public const string OverrideWorksheetPrefix = "<Override PartName=\"/xl/worksheets/";

    /// <summary>
    /// Worksheet Override 条目后缀
    /// </summary>
    public const string OverrideWorksheetSuffix = "\" ContentType=\"" + ContentTypeWorksheet + "\"/>";

    /// <summary>
    /// 根关系条目
    /// </summary>
    public const string RootRelationship = "<Relationship Id=\"rId1\" Type=\"" + NamespaceOfficeDocument + "\" Target=\"xl/workbook.xml\"/>";

    /// <summary>
    /// Worksheet 关系条目前缀
    /// </summary>
    public const string WorksheetRelationshipPrefix = "<Relationship Id=\"rId";

    /// <summary>
    /// Worksheet 关系条目中间部分
    /// </summary>
    public const string WorksheetRelationshipMiddle = "\" Type=\"" + NamespaceWorksheet + "\" Target=\"worksheets/";

    /// <summary>
    /// 关系条目结束标签
    /// </summary>
    public const string RelationshipEnd = "\"/>";

    /// <summary>
    /// SharedStrings 关系条目中间部分
    /// </summary>
    public const string SharedStringsRelationshipMiddle = "\" Type=\"" + NamespaceSharedStrings + "\" Target=\"sharedStrings.xml\"/>";

    /// <summary>
    /// Styles 关系条目中间部分
    /// </summary>
    public const string StylesRelationshipMiddle = "\" Type=\"" + NamespaceStyles + "\" Target=\"styles.xml\"/>";

    /// <summary>
    /// Sheet 元素前缀
    /// </summary>
    public const string SheetElementPrefix = "<sheet name=\"";

    /// <summary>
    /// Sheet 元素中间部分
    /// </summary>
    public const string SheetElementMiddle = "\" sheetId=\"";

    /// <summary>
    /// Sheet 元素后缀
    /// </summary>
    public const string SheetElementSuffix = "\" r:id=\"rId";

    /// <summary>
    /// Sheet 元素结束标签
    /// </summary>
    public const string SheetElementEnd = "\"/>";

    /// <summary>
    /// xl/styles.xml 文件的默认内容，包含最小化的样式定义（默认字体 Calibri 11pt、无填充、无边框）
    /// 样式索引 0：默认样式
    /// 样式索引 1：日期时间样式（自定义格式 yyyy-MM-dd HH:mm:ss.000）
    /// </summary>
    public static ReadOnlyMemory<byte> StylesXmlContent { get; } = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-MM-dd HH:mm:ss.000"/></numFmts>
        <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
        <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
        <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
        <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
        <cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
        </styleSheet>
        """u8.ToArray();

    /// <summary>
    /// 日期时间样式的索引（对应 cellXfs 中的第二个样式）
    /// </summary>
    public const int DateTimeStyleIndex = 1;

    /// <summary>
    /// 日期时间单元格中间部分（包含样式索引）
    /// </summary>
    public const string CellDateTimeMiddle = "\" s=\"1\"><v>";
}
