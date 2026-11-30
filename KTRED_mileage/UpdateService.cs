using System;
using System.Net.Http;
using System.Reflection;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;
using System.IO;
using System.Linq;
using System.Diagnostics;
using System.IO.Compression;
using System.Text;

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
        private const string UpdateArchiveName = "KTRED_mileage.zip";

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

            var result = MessageBox.Show(
                        $"Доступна нова версія програми!\n\n" +
                        $"Поточна версія: {currentVersion}\n" +
                        $"Нова версія: {latestVersion}\n\n" +
                        $"Встановити оновлення?",
                        "Оновлення програми",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Information);

            if (result != MessageBoxResult.Yes)
                return;

            var asset = document.RootElement
                .GetProperty("assets")
                .EnumerateArray()
                .FirstOrDefault(a =>
                    a.GetProperty("name").GetString() == UpdateArchiveName);

            if (asset.ValueKind == JsonValueKind.Undefined)
            {
                throw new InvalidOperationException(
                    "Архів оновлення відсутній у релізі.");
            }

            string downloadUrl = asset
                .GetProperty("browser_download_url")
                .GetString()!;

            await DownloadUpdateAsync(downloadUrl);
        }

        private static async Task DownloadUpdateAsync(string downloadUrl)
        {
            string tempDirectory = Path.Combine(
                Path.GetTempPath(),
                "KTRED_mileage_Update",
                Guid.NewGuid().ToString("N"));

            Directory.CreateDirectory(tempDirectory);

            string archivePath = Path.Combine(
                tempDirectory,
                UpdateArchiveName);

            using var response = await _httpClient.GetAsync(
                downloadUrl,
                HttpCompletionOption.ResponseHeadersRead);

            response.EnsureSuccessStatusCode();

            using var stream = await response.Content.ReadAsStreamAsync();

            using (var fileStream = File.Create(archivePath))
            {
                await stream.CopyToAsync(fileStream);
            }

            string extractDirectory = Path.Combine(tempDirectory, "Extracted");

            Directory.CreateDirectory(extractDirectory);

            await Task.Run(() =>
            {
                ZipFile.ExtractToDirectory(
                    archivePath,
                    extractDirectory);
            });

            InstallUpdate(extractDirectory, tempDirectory);
        }
        private static void InstallUpdate( string extractDirectory, string tempDirectory)
        {
            string targetDirectory = AppContext.BaseDirectory;

            string executableName = Path.GetFileName(
                Environment.ProcessPath!);

            string sourceScriptPath = Path.Combine(
                targetDirectory,
                "Scripts",
                "Update.ps1");

            if (!File.Exists(sourceScriptPath))
            {
                throw new FileNotFoundException(
                    $"Файл скрипта оновлення не знайдено.\n\n" +
                    $"Очікуваний шлях:\n{sourceScriptPath}",
                    sourceScriptPath);
            }

            string scriptPath = Path.Combine(
                tempDirectory,
                "Update.ps1");

            File.Copy(sourceScriptPath, scriptPath, true);

            var startInfo = new ProcessStartInfo
            {
                FileName = "powershell.exe",
                UseShellExecute = false,
                CreateNoWindow = true,
                WorkingDirectory = tempDirectory
            };

            startInfo.ArgumentList.Add("-NoProfile");
            startInfo.ArgumentList.Add("-ExecutionPolicy");
            startInfo.ArgumentList.Add("Bypass");
            startInfo.ArgumentList.Add("-File");
            startInfo.ArgumentList.Add(scriptPath);

            startInfo.ArgumentList.Add("-ProcessId");
            startInfo.ArgumentList.Add(
                Environment.ProcessId.ToString());

            startInfo.ArgumentList.Add("-SourceDirectory");
            startInfo.ArgumentList.Add(extractDirectory);

            startInfo.ArgumentList.Add("-TargetDirectory");
            startInfo.ArgumentList.Add(targetDirectory);

            startInfo.ArgumentList.Add("-ExecutableName");
            startInfo.ArgumentList.Add(executableName);

            using var updateProcess = Process.Start(startInfo)
                ?? throw new InvalidOperationException(
                    "Не вдалося запустити скрипт оновлення.");

            Application.Current.Shutdown();
        }
    }
}