using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelFormatter.App.ViewModels;

namespace ExcelFormatter.App.Views;

public partial class WelcomePage : UserControl
{
    public WelcomePage()
    {
        InitializeComponent();
    }

    private WelcomeViewModel? ViewModel => DataContext as WelcomeViewModel;

    private void Border_DragEnter(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            e.Effects = DragDropEffects.Copy;
            if (sender is Border border)
                border.BorderBrush = new SolidColorBrush(Color.FromRgb(0x4A, 0x90, 0xD9));
        }
    }

    private void Border_DragLeave(object sender, DragEventArgs e)
    {
        if (sender is Border border)
            border.BorderBrush = new SolidColorBrush(Color.FromRgb(0xE2, 0xE8, 0xF0));
    }

    private async void Border_Drop(object sender, DragEventArgs e)
    {
        // 恢复边框颜色
        if (sender is Border border)
            border.BorderBrush = new SolidColorBrush(Color.FromRgb(0xE2, 0xE8, 0xF0));

        // 先收集文件路径，延迟处理避免 Drop 事件中切换页面导致崩溃
        string? droppedFile = null;
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            var files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files != null && files.Length > 0)
                droppedFile = files[0];
        }

        // 让 Drop 事件完全结束
        await Task.Yield();

        // 在事件结束后再处理文件
        if (droppedFile != null)
        {
            try
            {
                ViewModel?.HandleDragDrop(droppedFile);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"文件处理失败:\n{ex.Message}", "错误",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
