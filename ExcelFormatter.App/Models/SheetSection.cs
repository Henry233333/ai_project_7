namespace ExcelFormatter.App.Models;

/// <summary>
/// Sheet 页中由空白行分隔的独立区域（标题/备注/数据表格等）
/// </summary>
public class SheetSection
{
    /// <summary>区域名称，如"数据表格 1"、"标题区"、"备注区"</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>区域类型标签</summary>
    public string TypeLabel { get; set; } = string.Empty;

    /// <summary>在 Excel 中的起始行号（1-based）</summary>
    public int StartRow { get; set; }

    /// <summary>在 Excel 中的结束行号（1-based）</summary>
    public int EndRow { get; set; }

    /// <summary>数据起始行（跳过表头后）</summary>
    public int DataStartRow { get; set; }

    /// <summary>总行数（含表头）</summary>
    public int RowCount { get; set; }

    /// <summary>数据行数（不含表头）</summary>
    public int DataRowCount { get; set; }

    /// <summary>是否为数据表格（有多行且结构一致）</summary>
    public bool IsDataTable { get; set; }

    /// <summary>该区域包含的列</summary>
    public List<ColumnInfo> Columns { get; set; } = new();

    /// <summary>首行预览文字（用于快速了解内容）</summary>
    public string Preview { get; set; } = string.Empty;

    /// <summary>列数</summary>
    public int ColumnCount => Columns.Count;

    /// <summary>区域图标</summary>
    public string Icon => TypeLabel switch
    {
        "标题" => "📌",
        "备注" => "📝",
        "数据" => "📊",
        _ => "📋"
    };
}
