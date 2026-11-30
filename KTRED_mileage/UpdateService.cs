using System;
using System.Net.Http;
using System.Reflection;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;

namespace KTRED_mileage
{
    public static class UpdateService
    {
        private static string Owner =>
            Environment.GetEnvironmentVariable("GITHUB_OWNER")
            ?? throw new InvalidOperationException("GITHUB_OWNER is missing.");

        private static string Repository =>
            Environment.GetEnvironmentVariable("GITHUB_REPOSITORY")
            ?? throw new InvalidOperationException("GITHUB_REPOSITORY is missing.");

        private static readonly HttpClient _httpClient = new HttpClient();

        static UpdateService()
        {
            _httpClient.DefaultRequestHeaders.UserAgent
                .ParseAdd("KTRED_mileage");

            _httpClient.Timeout = TimeSpan.FromSeconds(30);
        }

        public static async Task CheckForUpdatesAsync()
        {
            Version currentVersion = Assembly
                .GetExecutingAssembly()
                .GetName()
                .Version!;

            string url =
                $"https://api.github.com/repos/{Owner}/{Repository}/releases/latest";

            string response = await _httpClient.GetStringAsync(url);

            using var document = JsonDocument.Parse(response);

            string tag = document.RootElement
                .GetProperty("tag_name")
                .GetString()!;

            Version latestVersion = Version.Parse(tag.TrimStart('v', 'V'));

            currentVersion = new Version(
                currentVersion.Major,
                currentVersion.Minor,
                currentVersion.Build);

            if (latestVersion <= currentVersion)
            {
                MessageBox.Show(
                    $"Встановлено актуальну версію програми: {currentVersion}.",
                    "Перевірка оновлень",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);

                return;
            }

            MessageBox.Show(
                $"Доступна нова версія програми!\n\n" +
                $"Поточна версія: {currentVersion}\n" +
                $"Нова версія: {latestVersion}",
                "Оновлення програми",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
    }
}