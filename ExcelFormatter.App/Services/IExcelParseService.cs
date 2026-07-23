using ExcelFormatter.App.Models;

namespace ExcelFormatter.App.Services;

public interface IExcelParseService
{
    ExcelFileInfo Parse(string filePath);
}
