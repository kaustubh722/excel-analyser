using System.IO;
using System.Windows;
using ExcelPerfDiag.App.ViewModels;

namespace ExcelPerfDiag.App;

public partial class MainWindow
{
    public MainWindow()
    {
        InitializeComponent();
    }

    private MainViewModel Vm => (MainViewModel)DataContext;

    private void OnDragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void OnDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is string[] files && files.Length > 0)
        {
            var f = files[0];
            if (File.Exists(f) && (f.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ||
                                   f.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)))
                Vm.SetFile(f);
        }
    }
}
