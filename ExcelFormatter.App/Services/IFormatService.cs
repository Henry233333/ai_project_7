using ExcelFormatter.App.Models;

namespace ExcelFormatter.App.Services;

public interface IFormatService
{
    List<FormatResult> FormatColumn(
        List<string> columnData,
        FormatRule rule);
}
