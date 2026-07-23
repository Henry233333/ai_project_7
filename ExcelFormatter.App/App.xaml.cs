using System.Windows;
using System.Windows.Threading;
using ExcelFormatter.App.Helpers;
using Microsoft.Extensions.DependencyInjection;

namespace ExcelFormatter.App;

public partial class App : Application
{
    public static IServiceProvider Services { get; private set; } = null!;

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

        // 全局异常捕获，防止闪退
        DispatcherUnhandledException += (s, args) =>
        {
            MessageBox.Show($"发生未处理异常:\n{args.Exception.Message}\n\n{args.Exception.StackTrace}",
                "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            args.Handled = true;
        };

        AppDomain.CurrentDomain.UnhandledException += (s, args) =>
        {
            if (args.ExceptionObject is Exception ex)
            {
                MessageBox.Show($"发生致命错误:\n{ex.Message}\n\n{ex.StackTrace}",
                    "致命错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        };

        TaskScheduler.UnobservedTaskException += (s, args) =>
        {
            MessageBox.Show($"后台任务异常:\n{args.Exception.Message}",
                "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            args.SetObserved();
        };

        var services = new ServiceCollection();
        services.AddAppServices();
        Services = services.BuildServiceProvider();
    }
}
