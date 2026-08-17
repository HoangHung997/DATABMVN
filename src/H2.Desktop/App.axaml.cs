using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;
using Avalonia.Threading;
using H2.Desktop.ViewModels;
using H2.Desktop.Views;

namespace H2.Desktop;

public partial class App : Application
{
    public override void Initialize()
    {
        AvaloniaXamlLoader.Load(this);
    }

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            var platformServices = DesktopPlatformServiceFactory.Create();
            MainViewModel viewModel = new(platformServices);
            desktop.Exit += (_, _) => platformServices.OfficeBridge?.Dispose();

            var mainWindow = new MainWindow
            {
                DataContext = viewModel,
            };
            mainWindow.Opened += (_, _) => Dispatcher.UIThread.Post(
                () => viewModel.LoadStartupFiles(
                    Program.StartupArguments.Length > 0
                        ? Program.StartupArguments
                        : desktop.Args ?? []),
                DispatcherPriority.Background);
            desktop.MainWindow = mainWindow;
        }

        base.OnFrameworkInitializationCompleted();
    }
}
