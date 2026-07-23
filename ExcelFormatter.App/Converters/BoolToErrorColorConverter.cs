using System.Globalization;
using System.Windows.Data;

namespace ExcelFormatter.App.Converters;

public class BoolToErrorColorConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
    {
        if (value is bool isError && isError)
            return "#FFF5F5"; // 浅红背景
        return "#FFFFFF";
    }

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        => throw new NotImplementedException();
}
