using System.Configuration;
using System.Data;
using System.Windows;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Options;
using MongoDB.Driver;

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
        //protected override void OnStartup(StartupEventArgs e)
        //{

//        {args.Exception.Message
//    }\n {args.Exception.Data
//}\n {args.Exception.Source} 
        //    base.OnStartup(e);

        //    var mainWindow = new MainWindow();
        //    mainWindow.Show();
        //}

    }

}
