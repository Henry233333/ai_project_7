using ExcelFormatter.App.Services;
using ExcelFormatter.App.ViewModels;
using Microsoft.Extensions.DependencyInjection;

namespace ExcelFormatter.App.Helpers;

public static class ServiceExtensions
{
    public static IServiceCollection AddAppServices(this IServiceCollection services)
    {
        // Services
        services.AddSingleton<IExcelParseService, ExcelParseService>();
        services.AddSingleton<IFormatService, FormatService>();
        services.AddSingleton<IExportService, ExportService>();

        // ViewModels
        services.AddSingleton<MainViewModel>();
        services.AddSingleton<WelcomeViewModel>();
        services.AddSingleton<SheetColumnViewModel>();
        services.AddSingleton<FormatConfigViewModel>();
        services.AddSingleton<PreviewViewModel>();

        return services;
    }
}
