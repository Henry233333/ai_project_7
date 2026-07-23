namespace ExcelFormatter.App.Models;

/// <summary>
/// 单行格式化结果
/// </summary>
public class FormatResult
{
    public int RowIndex { get; set; }
    public string OriginalValue { get; set; } = string.Empty;
    public string FormattedValue { get; set; } = string.Empty;
    public bool IsSuccess { get; set; }
    public string? ErrorMessage { get; set; }
}
