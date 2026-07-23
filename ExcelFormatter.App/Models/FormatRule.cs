namespace ExcelFormatter.App.Models;

/// <summary>
/// 格式转换规则（每列一条）
/// </summary>
public class FormatRule
{
    public ColumnInfo Column { get; set; } = null!;
    public FormatType FormatType { get; set; } = FormatType.Text;
    public string TargetFormat { get; set; } = string.Empty;
    public string? Example { get; set; }
    public string? RegexPattern { get; set; }
    public HashSet<int> ErrorRowIndices { get; set; } = new();

    public bool HasErrors => ErrorRowIndices.Count > 0;
}
