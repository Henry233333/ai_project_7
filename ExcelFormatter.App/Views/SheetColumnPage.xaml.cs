using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using ExcelFormatter.App.Models;
using ExcelFormatter.App.ViewModels;

namespace ExcelFormatter.App.Views;

public partial class SheetColumnPage : UserControl
{
    public SheetColumnPage()
    {
        InitializeComponent();
    }

    private SheetColumnViewModel? ViewModel => DataContext as SheetColumnViewModel;

    private void SheetRadioButton_Checked(object sender, RoutedEventArgs e)
    {
        if (sender is RadioButton rb && rb.Tag is SheetInfo sheet)
        {
            // 跳过当前点击的 sheet，只取消其他 sheet 的选中状态，避免重复触发 Checked 导致无限递归
            foreach (var s in ViewModel!.Sheets)
            {
                if (s != sheet)
                    s.IsSelected = false;
            }

            sheet.IsSelected = true;
            ViewModel.SelectedSheet = sheet;
        }
    }

    private void Column_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        if (sender is not Border border || border.Tag is not ColumnInfo column)
            return;

        ViewModel?.ToggleColumn(column);
    }
}
