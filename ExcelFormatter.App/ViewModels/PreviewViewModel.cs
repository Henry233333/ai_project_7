using System.Collections.ObjectModel;
using System.Data;
using System.IO;
using System.Linq;
using System.Windows;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using ExcelFormatter.App.Models;
using ExcelFormatter.App.Services;
using Microsoft.Win32;

namespace ExcelFormatter.App.ViewModels;

public partial class PreviewViewModel : ObservableObject
{
    private readonly IFormatService _formatService;
    private readonly IExportService _exportService;

    private string? _sourceFilePath;
    private SheetInfo? _currentSheet;
    private List<FormatRule>? _currentRules;
    private List<List<FormatResult>>? _allResults;

    [ObservableProperty]
    private DataTable _previewTable = new();

    [ObservableProperty]
    private int _totalRows;

    [ObservableProperty]
    private int _successRows;

    [ObservableProperty]
    private int _errorRows;

    [ObservableProperty]
    private string _summaryMessage = string.Empty;

    [ObservableProperty]
    private int _currentPage = 1;

    [ObservableProperty]
    private int _totalPages = 1;

    [ObservableProperty]
    private int _pageSize = 50;

    [ObservableProperty]
    private string _pageInfo = string.Empty;

    [ObservableProperty]
    private ObservableCollection<int> _pageSizeOptions = new() { 50, 100, 200 };

    [ObservableProperty]
    private bool _canGoPreviousPage;

    [ObservableProperty]
    private bool _canGoNextPage;

    public event EventHandler? BackToEditRequested;

    public PreviewViewModel(
        IFormatService formatService,
        IExportService exportService)
    {
        _formatService = formatService;
        _exportService = exportService;
    }

    public void LoadPreview(string sourceFilePath, SheetInfo sheet, List<FormatRule> rules)
    {
        _sourceFilePath = sourceFilePath;
        _currentSheet = sheet;
        _currentRules = rules;
        _allResults = new List<List<FormatResult>>();

        foreach (var rule in rules)
        {
            var colData = rule.Column.AllData;
            if (colData == null || colData.Count == 0)
            {
                // 该列无数据，添加空结果列表（保持与 rules 索引一致）
                _allResults.Add(new List<FormatResult>());
                continue;
            }
            var results = _formatService.FormatColumn(colData, rule);
            _allResults.Add(results);
        }

        // 取所有列中最长的数据行数作为总行数
        TotalRows = _allResults.Count > 0
            ? _allResults.Max(r => r.Count)
            : 0;

        if (TotalRows == 0)
        {
            SummaryMessage = "暂无数据可供预览";
            TotalPages = 1;
            CurrentPage = 1;
            SuccessRows = 0;
            ErrorRows = 0;
            RefreshPage();
            return;
        }

        // 统计全量错误
        var allErrorIndices = new HashSet<int>();
        foreach (var results in _allResults)
        {
            foreach (var r in results.Where(r => !r.IsSuccess))
                allErrorIndices.Add(r.RowIndex);
        }
        ErrorRows = allErrorIndices.Count;
        SuccessRows = TotalRows - ErrorRows;

        SummaryMessage = ErrorRows > 0
            ? $"共 {TotalRows} 行数据，{SuccessRows} 行转换成功，{ErrorRows} 行无法转换"
            : $"共 {TotalRows} 行数据，全部转换成功 ✓";

        TotalPages = Math.Max(1, (int)Math.Ceiling((double)TotalRows / PageSize));
        CurrentPage = 1;
        RefreshPage();
    }

    partial void OnPageSizeChanged(int value)
    {
        TotalPages = Math.Max(1, (int)Math.Ceiling((double)TotalRows / value));
        if (CurrentPage > TotalPages) CurrentPage = TotalPages;
        RefreshPage();
    }

    [RelayCommand]
    private void GoToPreviousPage()
    {
        if (CurrentPage > 1)
        {
            CurrentPage--;
            RefreshPage();
        }
    }

    [RelayCommand]
    private void GoToNextPage()
    {
        if (CurrentPage < TotalPages)
        {
            CurrentPage++;
            RefreshPage();
        }
    }

    [RelayCommand]
    private void BackToEdit()
    {
        BackToEditRequested?.Invoke(this, EventArgs.Empty);
    }

    [RelayCommand]
    private void SaveCopy()
    {
        if (_currentSheet == null || _currentRules == null || _allResults == null)
            return;

        var dialog = new SaveFileDialog
        {
            Title = "保存格式化后的副本",
            Filter = "Excel 文件|*.xlsx",
            DefaultExt = ".xlsx",
            FileName = $"{Path.GetFileNameWithoutExtension(_sourceFilePath ?? "output")}_formatted.xlsx"
        };

        if (dialog.ShowDialog() == true)
        {
            try
            {
                _exportService.Export(
                    _sourceFilePath!,
                    dialog.FileName,
                    _currentSheet,
                    _currentRules,
                    _allResults);
            }
            catch (IOException)
            {
                MessageBox.Show(
                    "保存失败，该文件已经被其他软件占用，无法覆盖保存",
                    "保存失败",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"保存失败: {ex.Message}",
                    "保存失败",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
        }
    }

    private void RefreshPage()
    {
        PageInfo = $"第 {CurrentPage} / {TotalPages} 页（每页 {PageSize} 行）";
        CanGoPreviousPage = CurrentPage > 1;
        CanGoNextPage = CurrentPage < TotalPages;

        BuildPreviewTable();
    }

    private void BuildPreviewTable()
    {
        if (_allResults == null || _allResults.Count == 0 || _currentRules == null)
            return;

        // 复用已有表格，避免绑定失效
        var table = PreviewTable;
        table.Rows.Clear();
        table.Columns.Clear();

        // 表头
        table.Columns.Add("序号", typeof(int));
        foreach (var rule in _currentRules)
        {
            table.Columns.Add($"{rule.Column.Name}\n(原始)", typeof(string));
            table.Columns.Add($"{rule.Column.Name}\n(格式化后)", typeof(string));
        }
        table.Columns.Add("状态", typeof(string));

        // 分页数据
        var startRow = (CurrentPage - 1) * PageSize;
        var endRow = Math.Min(startRow + PageSize, TotalRows);

        for (int i = startRow; i < endRow; i++)
        {
            var row = table.NewRow();
            row["序号"] = i + 1;

            bool rowHasError = false;
            for (int j = 0; j < _currentRules.Count && j < _allResults.Count; j++)
            {
                var colResults = _allResults[j];
                // 防御：该列数据行数不足时显示空值
                if (i >= colResults.Count)
                {
                    row[$"{_currentRules[j].Column.Name}\n(原始)"] = string.Empty;
                    row[$"{_currentRules[j].Column.Name}\n(格式化后)"] = string.Empty;
                    continue;
                }

                var result = colResults[i];
                row[$"{_currentRules[j].Column.Name}\n(原始)"] = result.OriginalValue;
                row[$"{_currentRules[j].Column.Name}\n(格式化后)"] = result.IsSuccess
                    ? result.FormattedValue
                    : "--无法转换--";
                if (!result.IsSuccess) rowHasError = true;
            }

            row["状态"] = rowHasError ? "⚠ 转换失败" : "✓";
            table.Rows.Add(row);
        }
    }
}
