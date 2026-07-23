using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using ExcelFormatter.App.Models;
using ExcelFormatter.App.Services;
using Microsoft.Win32;
using System.IO;

namespace ExcelFormatter.App.ViewModels;

public partial class WelcomeViewModel : ObservableObject
{
    private readonly IExcelParseService _parseService;

    [ObservableProperty]
    private string _welcomeMessage = "拖拽 Excel 文件到此处，或点击下方按钮选择文件";

    [ObservableProperty]
    private string _statusMessage = string.Empty;

    [ObservableProperty]
    private bool _isLoading;

    [ObservableProperty]
    private ExcelFileInfo? _loadedFile;

    public event EventHandler? FileLoaded;

    public WelcomeViewModel(IExcelParseService parseService)
    {
        _parseService = parseService;
    }

    [RelayCommand]
    private void SelectFile()
    {
        var dialog = new OpenFileDialog
        {
            Title = "选择 Excel 文件",
            Filter = "Excel 文件|*.xlsx;*.xls|所有文件|*.*",
            Multiselect = false
        };

        if (dialog.ShowDialog() == true)
        {
            LoadFile(dialog.FileName);
        }
    }

    public void HandleDragDrop(string filePath)
    {
        var ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext == ".xlsx" || ext == ".xls")
        {
            LoadFile(filePath);
        }
        else
        {
            StatusMessage = "不支持的文件格式，请选择 .xlsx 或 .xls 文件";
        }
    }

    private void LoadFile(string filePath)
    {
        try
        {
            IsLoading = true;
            StatusMessage = "正在解析文件...";

            // 验证文件存在
            if (!File.Exists(filePath))
            {
                StatusMessage = $"文件不存在: {filePath}";
                return;
            }

            // 验证文件大小
            var fileInfo = new FileInfo(filePath);
            if (fileInfo.Length == 0)
            {
                StatusMessage = "文件为空，请选择有效的 Excel 文件";
                return;
            }

            LoadedFile = _parseService.Parse(filePath);

            if (LoadedFile.Sheets.Count == 0)
            {
                StatusMessage = "文件中未找到任何工作表";
                return;
            }

            StatusMessage = $"已加载: {LoadedFile.FileName} ({LoadedFile.SheetCount} 个 Sheet)";
            FileLoaded?.Invoke(this, EventArgs.Empty);
        }
        catch (InvalidOperationException ex)
        {
            StatusMessage = $"文件格式错误: {ex.Message}";
        }
        catch (IOException ex)
        {
            StatusMessage = $"文件读取失败（可能正在被其他程序占用）: {ex.Message}";
        }
        catch (Exception ex)
        {
            StatusMessage = $"文件解析失败: {ex.Message}";
        }
        finally
        {
            IsLoading = false;
        }
    }
}
