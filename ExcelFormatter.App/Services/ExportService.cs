using ClosedXML.Excel;
using ExcelFormatter.App.Models;

namespace ExcelFormatter.App.Services;

public class ExportService : IExportService
{
    public void Export(
        string sourceFilePath,
        string targetFilePath,
        SheetInfo sheet,
        List<FormatRule> rules,
        List<List<FormatResult>> allResults)
    {
        using var workbook = new XLWorkbook(sourceFilePath);
        var targetSheet = workbook.Worksheet(sheet.Name);

        var lastRow = targetSheet.LastRowUsed()?.RowNumber() ?? 0;

        if (lastRow == 0)
        {
            workbook.SaveAs(targetFilePath);
            return;
        }

        // 收集所有转换失败的行
        var errorBgColor = XLColor.FromHtml("#FFE0E0");
        var failedRows = new SortedSet<int>(); // Excel行号
        var failedDetails = new List<(int ExcelRow, string ColumnName, string OriginalValue)>();

        for (int ri = 0; ri < rules.Count && ri < allResults.Count; ri++)
        {
            var rule = rules[ri];

            if (rule.Column.ContainsImage)
                continue;

            var colResults = allResults[ri];
            int col = rule.Column.Index;
            int dataStartRow = rule.Column.SectionDataStartRow > 0
                ? rule.Column.SectionDataStartRow
                : 2;

            foreach (var result in colResults)
            {
                int excelRow = dataStartRow + result.RowIndex;
                if (excelRow > lastRow) break;

                var cell = targetSheet.Cell(excelRow, col);

                try
                {
                    var cellText = cell.GetString()?.Trim() ?? "";
                    if (cellText.StartsWith("=DISPIMG(", StringComparison.OrdinalIgnoreCase))
                        continue;
                }
                catch { }

                cell.Value = result.FormattedValue;

                if (!result.IsSuccess)
                {
                    failedRows.Add(excelRow);
                    failedDetails.Add((excelRow, rule.Column.Name, result.OriginalValue));
                    cell.Style.Fill.BackgroundColor = errorBgColor;
                    cell.Style.Font.FontColor = XLColor.Red;
                }
            }
        }

        // ---- 在表格顶部写入失败行列表 ----
        if (failedRows.Count > 0)
        {
            WriteErrorSummary(targetSheet, lastRow, failedRows, failedDetails, rules);
        }

        workbook.SaveAs(targetFilePath);
    }

    /// <summary>在表格顶部插入失败行汇总（标红）</summary>
    private static void WriteErrorSummary(
        IXLWorksheet sheet, int lastRow,
        SortedSet<int> failedRows,
        List<(int ExcelRow, string ColumnName, string OriginalValue)> failedDetails,
        List<FormatRule> rules)
    {
        int summaryRows = Math.Min(failedRows.Count + 3, 50); // 最多显示50行
        int usedCols = sheet.LastColumnUsed()?.ColumnNumber() ?? 1;

        // 在顶部插入行
        if (summaryRows > 0)
        {
            sheet.Row(1).InsertRowsAbove(summaryRows);
        }

        var redFont = XLColor.Red;
        var redBg = XLColor.FromHtml("#FFF0F0");
        var titleBg = XLColor.FromHtml("#FFD0D0");
        var borderColor = XLColor.FromHtml("#FFAAAA");

        // 标题行
        int titleRow = 1;
        var titleCell = sheet.Cell(titleRow, 1);
        titleCell.Value = $"⚠ 共 {failedRows.Count} 行数据无法转换：";
        titleCell.Style.Font.Bold = true;
        titleCell.Style.Font.FontColor = redFont;
        titleCell.Style.Fill.BackgroundColor = titleBg;
        titleCell.Style.Font.FontSize = 13;

        // 合并标题行
        if (usedCols > 1)
        {
            var titleRange = sheet.Range(titleRow, 1, titleRow, usedCols);
            titleRange.Merge();
            titleRange.Style.Fill.BackgroundColor = titleBg;
            titleRange.Style.Font.Bold = true;
            titleRange.Style.Font.FontColor = redFont;
        }

        // 表头行
        int headerRow = 2;
        sheet.Cell(headerRow, 1).Value = "行号";
        sheet.Cell(headerRow, 2).Value = "列名";
        sheet.Cell(headerRow, 3).Value = "原始值";
        for (int c = 1; c <= 3; c++)
        {
            var hc = sheet.Cell(headerRow, c);
            hc.Style.Font.Bold = true;
            hc.Style.Font.FontColor = redFont;
            hc.Style.Fill.BackgroundColor = redBg;
            hc.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            hc.Style.Border.OutsideBorderColor = borderColor;
        }

        // 详情行
        int detailRow = 3;
        foreach (var (excelRow, colName, originalValue) in failedDetails.Take(summaryRows - 3))
        {
            sheet.Cell(detailRow, 1).Value = excelRow;
            sheet.Cell(detailRow, 2).Value = colName;
            sheet.Cell(detailRow, 3).Value = originalValue;

            for (int c = 1; c <= 3; c++)
            {
                var dc = sheet.Cell(detailRow, c);
                dc.Style.Font.FontColor = redFont;
                dc.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                dc.Style.Border.OutsideBorderColor = borderColor;
            }
            detailRow++;
        }

        // 空行分隔
        sheet.Row(summaryRows).Height = 12;
    }
}
