using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace ExcelFormatter.App.ViewModels;

public partial class MainViewModel : ObservableObject
{
    [ObservableProperty]
    private AppPage _currentPage = AppPage.Welcome;

    [ObservableProperty]
    private int _currentStep = 1;

    [ObservableProperty]
    private bool _canGoBack;

    [ObservableProperty]
    private bool _canGoForward;

    [ObservableProperty]
    private string _windowTitle = "Excel 格式化工具";

    private readonly WelcomeViewModel _welcomeVm;
    private readonly SheetColumnViewModel _sheetColumnVm;
    private readonly FormatConfigViewModel _formatConfigVm;
    private readonly PreviewViewModel _previewVm;

    public WelcomeViewModel WelcomeVm => _welcomeVm;
    public SheetColumnViewModel SheetColumnVm => _sheetColumnVm;
    public FormatConfigViewModel FormatConfigVm => _formatConfigVm;
    public PreviewViewModel PreviewVm => _previewVm;

    public ObservableObject CurrentViewModel => CurrentPage switch
    {
        AppPage.Welcome => _welcomeVm,
        AppPage.SheetColumn => _sheetColumnVm,
        AppPage.FormatConfig => _formatConfigVm,
        AppPage.Preview => _previewVm,
        _ => _welcomeVm
    };

    public MainViewModel(
        WelcomeViewModel welcomeVm,
        SheetColumnViewModel sheetColumnVm,
        FormatConfigViewModel formatConfigVm,
        PreviewViewModel previewVm)
    {
        _welcomeVm = welcomeVm;
        _sheetColumnVm = sheetColumnVm;
        _formatConfigVm = formatConfigVm;
        _previewVm = previewVm;

        _welcomeVm.FileLoaded += OnFileLoaded;
        _sheetColumnVm.ColumnsConfirmed += OnColumnsConfirmed;
        _formatConfigVm.FormatConfirmed += OnFormatConfirmed;
        _previewVm.BackToEditRequested += OnBackToEditRequested;
    }

    private void OnFileLoaded(object? sender, EventArgs e)
    {
        _sheetColumnVm.LoadSheets(_welcomeVm.LoadedFile!.Sheets);
        CurrentPage = AppPage.SheetColumn;
        CurrentStep = 2;
        UpdateNavigation();
    }

    private void OnColumnsConfirmed(object? sender, EventArgs e)
    {
        _formatConfigVm.LoadRules(_sheetColumnVm.SelectedSheet!, _sheetColumnVm.SelectedColumns);
        CurrentPage = AppPage.FormatConfig;
        CurrentStep = 3;
        UpdateNavigation();
    }

    private void OnFormatConfirmed(object? sender, EventArgs e)
    {
        var sourceFilePath = _welcomeVm.LoadedFile?.FilePath ?? "";
        _previewVm.LoadPreview(sourceFilePath, _sheetColumnVm.SelectedSheet!, _formatConfigVm.FormatRules);
        CurrentPage = AppPage.Preview;
        CurrentStep = 4;
        UpdateNavigation();
    }

    private void OnBackToEditRequested(object? sender, EventArgs e)
    {
        CurrentPage = AppPage.FormatConfig;
        CurrentStep = 3;
        UpdateNavigation();
    }

    [RelayCommand]
    private void GoBack()
    {
        switch (CurrentPage)
        {
            case AppPage.SheetColumn:
                CurrentPage = AppPage.Welcome;
                CurrentStep = 1;
                break;
            case AppPage.FormatConfig:
                CurrentPage = AppPage.SheetColumn;
                CurrentStep = 2;
                break;
            case AppPage.Preview:
                CurrentPage = AppPage.FormatConfig;
                CurrentStep = 3;
                break;
        }
        UpdateNavigation();
    }

    [RelayCommand]
    private void GoForward()
    {
        switch (CurrentPage)
        {
            case AppPage.Welcome:
                // 欢迎页通过 FileLoaded 事件自动跳转
                _welcomeVm.SelectFileCommand.Execute(null);
                break;
            case AppPage.SheetColumn:
                _sheetColumnVm.ConfirmCommand.Execute(null);
                break;
            case AppPage.FormatConfig:
                _formatConfigVm.ConfirmCommand.Execute(null);
                break;
        }
    }

    partial void OnCurrentPageChanged(AppPage value)
    {
        OnPropertyChanged(nameof(CurrentViewModel));
    }

    private void UpdateNavigation()
    {
        CanGoBack = CurrentPage != AppPage.Welcome;
        CanGoForward = CurrentPage != AppPage.Preview;
    }
}
