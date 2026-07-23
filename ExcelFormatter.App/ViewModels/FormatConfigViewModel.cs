using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using ExcelFormatter.App.Models;
using ExcelFormatter.App.Services;

namespace ExcelFormatter.App.ViewModels;

public partial class FormatConfigViewModel : ObservableObject
{
    private readonly IFormatService _formatService;

    [ObservableProperty]
    private ObservableCollection<FormatRuleViewModel> _ruleViewModels = new();

    [ObservableProperty]
    private string _guideMessage = string.Empty;

    [ObservableProperty]
    private bool _allConfigured;

    public List<FormatRule> FormatRules => RuleViewModels
        .Select(r => r.ToRule())
        .ToList();

    public event EventHandler? FormatConfirmed;

    public FormatConfigViewModel(IFormatService formatService)
    {
        _formatService = formatService;
    }

    public void LoadRules(SheetInfo sheet, List<ColumnInfo> selectedColumns)
    {
        var imageCols = selectedColumns.Where(c => c.ContainsImage).ToList();
        var normalCols = selectedColumns.Where(c => !c.ContainsImage).ToList();

        if (imageCols.Count > 0)
        {
            var names = string.Join("、", imageCols.Select(c => c.Name));
            GuideMessage = $"已选择 {selectedColumns.Count} 列（其中 {names} 为图片列，暂不支持识别图片，将原样保留）";
        }
        else
        {
            GuideMessage = $"已选择 {selectedColumns.Count} 列，请分别为每列配置格式规则";
        }

        RuleViewModels.Clear();
        foreach (var col in selectedColumns)
        {
            RuleViewModels.Add(new FormatRuleViewModel(col, _formatService));
        }

        foreach (var rvm in RuleViewModels)
        {
            rvm.PropertyChanged += (_, _) => CheckAllConfigured();
        }
    }

    private void CheckAllConfigured()
    {
        AllConfigured = RuleViewModels.All(r =>
            r.Column.ContainsImage || !string.IsNullOrWhiteSpace(r.TargetFormat));
    }

    [RelayCommand]
    private void Confirm()
    {
        if (!AllConfigured)
        {
            GuideMessage = "请为所有列填写目标格式后再继续";
            return;
        }
        FormatConfirmed?.Invoke(this, EventArgs.Empty);
    }
}

/// <summary>
/// 单个列的格式规则编辑 ViewModel
/// </summary>
public partial class FormatRuleViewModel : ObservableObject
{
    private readonly IFormatService _formatService;

    public ColumnInfo Column { get; }

    [ObservableProperty]
    private FormatType _selectedFormatType = FormatType.Text;

    [ObservableProperty]
    private string _targetFormat = string.Empty;

    [ObservableProperty]
    private string? _example;

    [ObservableProperty]
    private string? _regexPattern;

    [ObservableProperty]
    private ObservableCollection<string> _previewResults = new();

    [ObservableProperty]
    private bool _isExpanded = true;

    public List<FormatType> FormatTypes { get; } = new()
    {
        FormatType.Date, FormatType.Number, FormatType.Text, FormatType.Custom
    };

    public FormatRuleViewModel(ColumnInfo column, IFormatService formatService)
    {
        Column = column;
        _formatService = formatService;

        if (column.ContainsImage)
        {
            // 图片列：禁编格式，显示提示
            SelectedFormatType = FormatType.Text;
            TargetFormat = "(图片列，原样保留)";
        }
        else
        {
            // 根据推断类型预设格式类型
            SelectedFormatType = column.InferredType switch
            {
                "日期" => FormatType.Date,
                "数字" => FormatType.Number,
                _ => FormatType.Text
            };
        }

        UpdatePreview();
    }

    partial void OnTargetFormatChanged(string value)
    {
        UpdatePreview();
    }

    partial void OnSelectedFormatTypeChanged(FormatType value)
    {
        UpdatePreview();
    }

    partial void OnExampleChanged(string? value)
    {
        UpdatePreview();
    }

    private void UpdatePreview()
    {
        PreviewResults.Clear();

        if (Column.ContainsImage)
        {
            PreviewResults.Add("⚠ 暂不支持识别图片，导出时将原样保留");
            return;
        }

        if (string.IsNullOrWhiteSpace(TargetFormat) || Column.SampleData.Count == 0)
            return;

        var rule = ToRule();
        try
        {
            var results = _formatService.FormatColumn(Column.SampleData, rule);
            foreach (var r in results.Take(3))
            {
                PreviewResults.Add(r.IsSuccess
                    ? $"{r.OriginalValue} → {r.FormattedValue}"
                    : $"{r.OriginalValue} → ❌ 转换失败");
            }
        }
        catch
        {
            PreviewResults.Add("格式配置无效，请检查");
        }
    }

    public FormatRule ToRule() => new()
    {
        Column = Column,
        FormatType = SelectedFormatType,
        TargetFormat = TargetFormat,
        Example = Example,
        RegexPattern = RegexPattern
    };
}
