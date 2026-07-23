using System.IO;
using System.Text;
using ClosedXML.Excel;
using ExcelFormatter.App.Models;

namespace ExcelFormatter.App.Services;

public class ExcelParseService : IExcelParseService
{
    private const int SampleRowCount = 10;
    private const int MinDataRowsForTable = 2;

    public ExcelFileInfo Parse(string filePath)
    {
        var fileInfo = new ExcelFileInfo
        {
            FilePath = filePath,
            FileName = Path.GetFileName(filePath)
        };

        using var workbook = new XLWorkbook(filePath);

        foreach (var worksheet in workbook.Worksheets)
        {
            var sheetInfo = ParseSheet(worksheet);
            fileInfo.Sheets.Add(sheetInfo);
        }

        fileInfo.SheetCount = fileInfo.Sheets.Count;
        return fileInfo;
    }

    private static SheetInfo ParseSheet(IXLWorksheet worksheet)
    {
        var lastRow = worksheet.LastRowUsed();
        var lastCol = worksheet.LastColumnUsed();
        var rowCount = lastRow?.RowNumber() ?? 0;
        var colCount = lastCol?.ColumnNumber() ?? 0;

        var sheetInfo = new SheetInfo
        {
            Name = worksheet.Name,
            Index = worksheet.Position,
            RowCount = rowCount,
            ColumnCount = colCount
        };

        // 空表格
        if (rowCount == 0 || colCount == 0)
            return sheetInfo;

        // ---- 第一步：扫描空白行，划分区域 ----
        var blankRows = new HashSet<int>();
        for (int row = 1; row <= rowCount; row++)
        {
            if (IsRowBlank(worksheet, row, colCount))
                blankRows.Add(row);
        }

        // ---- 第二步：按空白行分组为 Section ----
        var sections = new List<SheetSection>();
        int sectionStart = 1;
        int tableIndex = 0;

        for (int row = 1; row <= rowCount + 1; row++)
        {
            // 遇到空白行或末尾，闭合当前 section
            if (row > rowCount || blankRows.Contains(row))
            {
                if (sectionStart <= row - 1)
                {
                    var section = BuildSection(worksheet, sectionStart, row - 1, colCount, ref tableIndex);
                    sections.Add(section);
                }
                sectionStart = row + 1;
            }
        }

        sheetInfo.Sections = sections;

        // ---- 第三步：汇总列信息（取所有数据表格区域的列） ----
        var allColumns = new List<ColumnInfo>();
        foreach (var section in sections.Where(s => s.IsDataTable))
        {
            foreach (var col in section.Columns)
            {
                col.SectionName = section.Name;
                col.SectionDataStartRow = section.DataStartRow;
                allColumns.Add(col);
            }
        }

        // 如果没有数据表格区域，使用所有非空白行的列
        if (allColumns.Count == 0 && rowCount > 0)
        {
            // 使用整表作为回退
            int dataRowCount = Math.Max(0, rowCount - 1);
            sheetInfo.RowCount = dataRowCount;
            for (int col = 1; col <= colCount; col++)
            {
                var colInfo = ParseColumn(worksheet, col, 1, rowCount, sampleStartRow: 2);
                allColumns.Add(colInfo);
            }
        }

        sheetInfo.Columns = allColumns;
        return sheetInfo;
    }

    /// <summary>判断某行是否为空行（所有列都无内容）</summary>
    private static bool IsRowBlank(IXLWorksheet worksheet, int row, int colCount)
    {
        for (int col = 1; col <= colCount; col++)
        {
            try
            {
                var cell = worksheet.Cell(row, col);
                if (!cell.IsEmpty() && !string.IsNullOrWhiteSpace(cell.GetString()))
                    return false;
            }
            catch
            {
                // 读取异常视为有内容
                return false;
            }
        }
        return true;
    }

    /// <summary>构建一个区域</summary>
    private static SheetSection BuildSection(IXLWorksheet worksheet, int startRow, int endRow, int colCount, ref int tableIndex)
    {
        int rowSpan = endRow - startRow + 1;
        int sectionColCount = GetSectionColumnCount(worksheet, startRow, endRow, colCount);

        // 判断区域类型
        bool isDataTable = rowSpan >= 2 && sectionColCount >= 1;

        string name;
        string typeLabel;
        string preview;
        int dataStartRow;
        int dataRowCount;
        List<ColumnInfo> columns = new();

        if (isDataTable)
        {
            tableIndex++;
            // 尝试获取表头作为名称
            var headerText = GetRowPreview(worksheet, startRow, sectionColCount, maxLen: 30);

            name = string.IsNullOrWhiteSpace(headerText)
                ? $"数据表格 {tableIndex}"
                : headerText;

            typeLabel = "数据";
            dataStartRow = startRow + 1;
            dataRowCount = Math.Max(0, endRow - startRow);

            // 解析列
            for (int col = 1; col <= sectionColCount; col++)
            {
                var colInfo = ParseColumn(worksheet, col, startRow, endRow, dataStartRow);
                columns.Add(colInfo);
            }
        }
        else
        {
            // 单行区域：标题或备注
            typeLabel = rowSpan == 1 ? "标题" : "备注";
            name = GetRowPreview(worksheet, startRow, sectionColCount, maxLen: 30);
            if (string.IsNullOrWhiteSpace(name))
                name = typeLabel == "标题" ? "标题文本" : "备注文本";

            dataStartRow = startRow;
            dataRowCount = 0;
        }

        preview = GetRowPreview(worksheet, startRow, Math.Min(sectionColCount, 5), maxLen: 60);

        return new SheetSection
        {
            Name = name,
            TypeLabel = typeLabel,
            StartRow = startRow,
            EndRow = endRow,
            DataStartRow = dataStartRow,
            RowCount = rowSpan,
            DataRowCount = dataRowCount,
            IsDataTable = isDataTable,
            Columns = columns,
            Preview = preview
        };
    }

    /// <summary>获取区域内的有效列数</summary>
    private static int GetSectionColumnCount(IXLWorksheet worksheet, int startRow, int endRow, int maxCol)
    {
        int colCount = 0;
        for (int col = 1; col <= maxCol; col++)
        {
            bool hasContent = false;
            for (int row = startRow; row <= endRow; row++)
            {
                try
                {
                    var cell = worksheet.Cell(row, col);
                    if (!cell.IsEmpty() && !string.IsNullOrWhiteSpace(cell.GetString()))
                    {
                        hasContent = true;
                        break;
                    }
                }
                catch { }
            }
            if (hasContent) colCount = col;
            else break; // 连续空列之后停止
        }
        return colCount;
    }

    /// <summary>获取某行的预览文本</summary>
    private static string GetRowPreview(IXLWorksheet worksheet, int row, int colCount, int maxLen)
    {
        var sb = new StringBuilder();
        for (int col = 1; col <= colCount; col++)
        {
            try
            {
                var text = worksheet.Cell(row, col).GetString()?.Trim();
                if (!string.IsNullOrWhiteSpace(text))
                {
                    if (sb.Length > 0) sb.Append(" · ");
                    sb.Append(text);
                    if (sb.Length >= maxLen) break;
                }
            }
            catch { }
        }

        var result = sb.ToString();
        if (result.Length > maxLen)
            result = result[..maxLen] + "…";
        return result;
    }

    /// <summary>解析单列</summary>
    private static ColumnInfo ParseColumn(IXLWorksheet worksheet, int col, int headerRow, int endRow, int sampleStartRow)
    {
        var headerText = string.Empty;
        try
        {
            headerText = worksheet.Cell(headerRow, col).GetString()?.Trim() ?? $"列{col}";
        }
        catch
        {
            headerText = $"列{col}";
        }

        var columnInfo = new ColumnInfo
        {
            Name = string.IsNullOrWhiteSpace(headerText) ? $"列{col}" : headerText,
            Index = col
        };

        var samples = new List<string>();
        var allData = new List<string>();
        bool hasImage = false;
        for (int row = sampleStartRow; row <= endRow; row++)
        {
            try
            {
                var cell = worksheet.Cell(row, col);
                var value = cell.GetString()?.Trim() ?? string.Empty;

                // 检测 DISPIMG 图片公式（文本内容直接匹配，因 ClosedXML 可能不认为它是公式）
                var rawFormula = cell.HasFormula
                    ? (cell.FormulaA1?.TrimStart('=').TrimStart() ?? "")
                    : "";

                if (value.StartsWith("=DISPIMG(", StringComparison.OrdinalIgnoreCase) ||
                    rawFormula.StartsWith("DISPIMG(", StringComparison.OrdinalIgnoreCase))
                {
                    hasImage = true;
                    allData.Add("[图片]");
                }
                else
                {
                    allData.Add(value);
                    if (row <= sampleStartRow + SampleRowCount - 1 && !string.IsNullOrEmpty(value))
                        samples.Add(value);
                }
            }
            catch
            {
                allData.Add(string.Empty);
            }
        }
        columnInfo.SampleData = samples;
        columnInfo.AllData = allData;
        columnInfo.ContainsImage = hasImage;
        columnInfo.InferredType = hasImage ? "图片" : InferDataType(samples);

        return columnInfo;
    }

    private static string InferDataType(List<string> samples)
    {
        if (samples.Count == 0) return "文本";

        int dateCount = 0, numberCount = 0, textCount = 0;
        foreach (var sample in samples)
        {
            if (DateTime.TryParse(sample, out _))
                dateCount++;
            else if (decimal.TryParse(sample, out _))
                numberCount++;
            else
                textCount++;
        }

        int total = samples.Count;
        if (dateCount > total * 0.6) return "日期";
        if (numberCount > total * 0.6) return "数字";
        return "文本";
    }
}
