using CommunityToolkit.Mvvm.ComponentModel;

namespace ExcelFormatter.App.Models;

/// <summary>
/// 列信息
/// </summary>
public partial class ColumnInfo : ObservableObject
{
    public string Name { get; set; } = string.Empty;
    public int Index { get; set; }
    public string InferredType { get; set; } = "文本";
    public List<string> SampleData { get; set; } = new();
    public List<string> AllData { get; set; } = new();

    /// <summary>所属区域名称</summary>
    public string SectionName { get; set; } = string.Empty;

    /// <summary>所属区域的数据起始行（Excel 行号）</summary>
    public int SectionDataStartRow { get; set; }

    /// <summary>该列是否包含图片（DISPIMG 公式）</summary>
    public bool ContainsImage { get; set; }

    [ObservableProperty]
    private bool _isSelected;
}
