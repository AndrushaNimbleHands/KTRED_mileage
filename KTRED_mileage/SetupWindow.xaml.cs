using System;
using System.IO;
using System.Windows;
using MongoDB.Driver;
using MongoDB.Bson;

namespace KTRED_mileage
{
    public partial class SetupWindow : Window
    {
        public SetupWindow()
        {
            InitializeComponent();
        }

        private async void SaveButton_Click(
            object sender,
            RoutedEventArgs e)
        {
            string connectionString =
                ConnectionStringBox.Password.Trim();

            if (string.IsNullOrWhiteSpace(connectionString))
            {
                MessageBox.Show(
                    "Введіть рядок підключення.");
                return;
            }

            SaveButton.IsEnabled = false;
            SaveButton.Content = "Перевірка підключення...";

            try
            {
                var settings =
                    MongoClientSettings.FromConnectionString(
                        connectionString);

                settings.ServerSelectionTimeout =
                    TimeSpan.FromSeconds(10);

                var client = new MongoClient(settings);
                var mongoUrl = new MongoUrl(connectionString);
                string dbName = mongoUrl.DatabaseName ?? "KTRED";
                var database = client.GetDatabase(dbName);

                await database.RunCommandAsync<BsonDocument>(
                    new BsonDocument("ping", 1));

                string envPath = Path.Combine(
                    AppContext.BaseDirectory,
                    ".env");

                string content = string.Join(
                    Environment.NewLine,
                    $"MONGODB_CONNECTION_STRING={connectionString}",
                    $"MONGODB_DATABASE={dbName}",
                    "GITHUB_OWNER=AndrushaNimbleHands",
                    "GITHUB_REPOSITORY=KTRED_mileage");

                await File.WriteAllTextAsync(
                    envPath,
                    content);

                DialogResult = true;
            }
            catch
            {
                MessageBox.Show(
                    "Не вдалося налаштувати підключення. " +
                    "Перевірте введені дані та доступ до бази.",
                    "Помилка",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                SaveButton.IsEnabled = true;
                SaveButton.Content = "Зберегти та продовжити";
            }
        }
    }
}