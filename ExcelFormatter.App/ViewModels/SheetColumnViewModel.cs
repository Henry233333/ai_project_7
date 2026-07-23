using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using ExcelFormatter.App.Models;

namespace ExcelFormatter.App.ViewModels;

public partial class SheetColumnViewModel : ObservableObject
{
    [ObservableProperty]
    private ObservableCollection<SheetInfo> _sheets = new();

    [ObservableProperty]
    private SheetInfo? _selectedSheet;

    [ObservableProperty]
    private ObservableCollection<ColumnInfo> _columns = new();

    [ObservableProperty]
    private string _guideMessage = "请选择需要处理的 Sheet 页，然后勾选需要格式化的列";

    [ObservableProperty]
    private bool _hasSelection;

    [ObservableProperty]
    private bool _hasColumns;

    [ObservableProperty]
    private ObservableCollection<SheetSection> _sections = new();

    /// <summary>按区域分组的列视图（用于 XAML CollectionViewSource）</summary>
    public List<ColumnInfo> SelectedColumns => Columns.Where(c => c.IsSelected).ToList();

    public event EventHandler? ColumnsConfirmed;

    public void LoadSheets(List<SheetInfo> sheets)
    {
        Sheets = new ObservableCollection<SheetInfo>(sheets);
        if (Sheets.Count > 0)
        {
            Sheets[0].IsSelected = true;
            SelectedSheet = Sheets[0];
        }
    }

    partial void OnSelectedSheetChanged(SheetInfo? value)
    {
        if (value != null)
        {
            Columns = new ObservableCollection<ColumnInfo>(value.Columns);
            Sections = new ObservableCollection<SheetSection>(value.Sections);
            HasColumns = Columns.Count > 0;
            
            if (!HasColumns)
            {
                GuideMessage = "该工作表没有数据，请选择其他有数据的工作表";
            }
            else if (Sections.Count > 1)
            {
                var dataCount = Sections.Count(s => s.IsDataTable);
                GuideMessage = $"检测到 {Sections.Count} 个区域（{dataCount} 个数据表格），请勾选需要格式化的列";
            }
            else
            {
                GuideMessage = "请勾选需要格式化的列，然后点击下一步";
            }
            
            UpdateSelectionState();
        }
    }

    public void ToggleColumn(ColumnInfo column)
    {
        column.IsSelected = !column.IsSelected;
        UpdateSelectionState();
    }

    private void UpdateSelectionState()
    {
        HasSelection = Columns.Any(c => c.IsSelected);
    }

    [RelayCommand]
    private void Confirm()
    {
        if (!HasSelection)
        {
            GuideMessage = HasColumns
                ? "请至少选择一列后再继续"
                : "该工作表没有数据，请选择其他有数据的工作表";
            return;
        }
        ColumnsConfirmed?.Invoke(this, EventArgs.Empty);
    }
}
