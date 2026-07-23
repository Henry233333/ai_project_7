using ExcelFormatter.App.Models;

namespace ExcelFormatter.App.Services;

public interface IExportService
{
    void Export(
        string sourceFilePath,
        string targetFilePath,
        SheetInfo sheet,
        List<FormatRule> rules,
        List<List<FormatResult>> allResults);
}
