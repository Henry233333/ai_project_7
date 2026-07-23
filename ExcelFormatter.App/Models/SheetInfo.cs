using CommunityToolkit.Mvvm.ComponentModel;

namespace ExcelFormatter.App.Models;

/// <summary>
/// Sheet 页信息
/// </summary>
public partial class SheetInfo : ObservableObject
{
    public string Name { get; set; } = string.Empty;
    public int Index { get; set; }
    public int RowCount { get; set; }
    public int ColumnCount { get; set; }
    public List<ColumnInfo> Columns { get; set; } = new();

    /// <summary>由空白行分隔的各个区域</summary>
    public List<SheetSection> Sections { get; set; } = new();

    /// <summary>数据表格区域数量</summary>
    public int DataSectionCount => Sections.Count(s => s.IsDataTable);

    [ObservableProperty]
    private bool _isSelected;
}
