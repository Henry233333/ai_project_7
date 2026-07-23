namespace ExcelFormatter.App.Models;

/// <summary>
/// 上传的 Excel 文件信息
/// </summary>
public class ExcelFileInfo
{
    public string FilePath { get; set; } = string.Empty;
    public string FileName { get; set; } = string.Empty;
    public int SheetCount { get; set; }
    public List<SheetInfo> Sheets { get; set; } = new();
}
