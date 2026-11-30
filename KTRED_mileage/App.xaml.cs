using System.Configuration;
using System.Data;
using System.Windows;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Options;
using MongoDB.Driver;
using System.IO;
using DotNetEnv;

namespace KTRED_mileage
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : Application
    {

        public App()
        {
            AppDomain.CurrentDomain.UnhandledException += (sender, args) =>
            {
                MessageBox.Show($"Невідома помилка: {args.ExceptionObject}", "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
            };

            DispatcherUnhandledException += (sender, args) =>
            {
                MessageBox.Show($"Помилка у потоці:  \n{args.Exception.StackTrace}\n {args.Exception.InnerException}", "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
                args.Handled = true;
            };
        }
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            ShutdownMode = ShutdownMode.OnExplicitShutdown;

            string envPath = Path.Combine(
                AppContext.BaseDirectory,
                ".env");

            if (!File.Exists(envPath))
            {
                var setupWindow = new SetupWindow();

                if (setupWindow.ShowDialog() != true)
                {
                    Shutdown();
                    return;
                }
            }

            Env.Load(envPath);

            var mainWindow = new MainWindow();

            MainWindow = mainWindow;

            ShutdownMode = ShutdownMode.OnMainWindowClose;

            mainWindow.Show();
        }

    }

}
