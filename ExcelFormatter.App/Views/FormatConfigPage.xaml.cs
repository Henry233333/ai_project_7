using System.Windows.Controls;
using System.Windows.Input;
using ExcelFormatter.App.ViewModels;

namespace ExcelFormatter.App.Views;

public partial class FormatConfigPage : UserControl
{
    public FormatConfigPage()
    {
        InitializeComponent();
    }

    private void Expander_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        if (sender is not Grid grid || grid.Tag is not FormatRuleViewModel ruleVm)
            return;

        ruleVm.IsExpanded = !ruleVm.IsExpanded;
    }
}
